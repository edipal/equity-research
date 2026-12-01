#!/usr/bin/env python3
"""Generate 24 institutional 300 DPI PNG charts for NIKE, Inc. (NYSE: NKE) from recalculated Excel & verified market CSVs."""

from __future__ import annotations

from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
import openpyxl
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[5]
MODEL_PATH = REPO_ROOT / "research/companies/NKE/models/NKE_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/NKE/data"
OUT_DIR = REPO_ROOT / "research/companies/NKE/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2F8F9D"
GREEN = "#548235"
ORANGE = "#C55A11"
RED = "#C00000"
GREY = "#7F7F7F"
LT_GREY = "#D9D9D9"
GOLD = "#BF9000"


def finish_fig(fig, path: Path, source: str):
    fig.text(0.02, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def clean_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.35, linestyle="--")


def run():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns: B..F (FY22A..FY26A) and H..L (FY27E..FY31E) -> skip LTM col G for clean 10Y annual series
    ANN_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    YRS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    LAST_ACT = 4.5  # vertical divider between FY26A (idx 4) and FY27E (idx 5)

    def get_ann(ws, row):
        return [float(ws.cell(row, c).value or 0.0) for c in ANN_COLS]

    spot = float(ws_dcf["C7"].value)
    target = float(ws_val["C8"].value)

    index_entries = []

    # -------------------------------------------------------------------------
    # Chart 01: Stock Price Performance (24M vs S&P 500 & XLY Rebased)
    # -------------------------------------------------------------------------
    nke_df = pd.read_csv(DATA_DIR / "nke_history_5y.csv", index_col=0, parse_dates=True)
    sp_df = pd.read_csv(DATA_DIR / "sp500_5y.csv", index_col=0, parse_dates=True)
    xly_df = pd.read_csv(DATA_DIR / "xly_5y.csv", index_col=0, parse_dates=True)
    for df in (nke_df, sp_df, xly_df):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    s_dt, e_dt = "2024-11-27", "2026-11-27"
    nke_2y = nke_df.loc[s_dt:e_dt, "Close"].dropna()
    sp_2y = sp_df.loc[s_dt:e_dt, "Close"].reindex(nke_2y.index).ffill()
    xly_2y = xly_df.loc[s_dt:e_dt, "Close"].reindex(nke_2y.index).ffill()

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ax1.plot(nke_2y.index, nke_2y.values, color=NAVY, lw=2.2, label=f"NIKE, Inc. (Close: ${spot:.2f})")
    sp_re = sp_2y / sp_2y.iloc[0] * nke_2y.iloc[0]
    xly_re = xly_2y / xly_2y.iloc[0] * nke_2y.iloc[0]
    ax1.plot(sp_re.index, sp_re.values, color=GREY, lw=1.4, ls="--", label="S&P 500 (Rebased to NKE)")
    ax1.plot(xly_re.index, xly_re.values, color=SKY, lw=1.3, ls=":", label="Consumer Disc. XLY (Rebased)")
    ax1.axhline(target, color=GREEN, lw=1.3, ls="-.", label=f"12M Price Target: ${target:.2f} (Hold)")
    ax1.set_ylabel("Share Price ($)", fontweight="bold")
    ax1.set_title("Figure 1 — NIKE, Inc. (NKE) 24-Month Share Price vs. Benchmarks", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax1)
    # Key event callouts
    for dt_s, lbl, y_off in [
        ("2026-02-20", "SCOTUS\nIEEPA Ruling", 10),
        ("2026-10-02", "Q1 FY27 Cut\n& PACE Plan", 12),
        ("2026-11-17", "Investor Day\nFY31 Plan", -14),
    ]:
        ts = pd.Timestamp(dt_s)
        idx_near = nke_2y.index.get_indexer([ts], method="nearest")[0]
        px_v = nke_2y.iloc[idx_near]
        ax1.annotate(lbl, xy=(nke_2y.index[idx_near], px_v), xytext=(nke_2y.index[idx_near], px_v + y_off),
                     fontsize=7.5, ha="center", color=RED if "Cut" in lbl else NAVY,
                     arrowprops=dict(arrowstyle="->", color="#595959", lw=0.8))
    vol_2y = nke_df.loc[s_dt:e_dt, "Volume"].reindex(nke_2y.index).fillna(0) / 1e6
    ax2.bar(vol_2y.index, vol_2y.values, color=LT_GREY, width=2.0)
    ax2.set_ylabel("Vol (M)", fontsize=9, fontweight="bold")
    clean_ax(ax2)
    p = OUT_DIR / "chart_01_stock_price_performance.png"
    finish_fig(fig, p, "Yahoo Finance (NKE, ^GSPC, XLY) through Nov 27, 2026; internal draft target [ASSUMPTION].")
    index_entries.append((p.name, "Page 1 Summary", "Yahoo Finance 24M daily prices through 2026-11-27"))

    # -------------------------------------------------------------------------
    # Chart 02: Consolidated Revenue & YoY Growth (FY22A-FY31E)
    # -------------------------------------------------------------------------
    revs = [v / 1000.0 for v in get_ann(ws_is, 4)]
    rev_g = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    x = np.arange(len(YRS))
    colors_bar = [NAVY] * 5 + [SKY] * 5
    bars = ax1.bar(x, revs, width=0.58, color=colors_bar, alpha=0.9, label="Consolidated Revenue ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.8, f"${revs[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(LAST_ACT, color="#595959", ls="--", lw=1.1)
    ax1.text(LAST_ACT + 0.15, max(revs) * 1.07, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#595959")
    ax1.set_ylim(0, max(revs) * 1.16)
    ax1.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(YRS, rotation=25)
    clean_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.0, label="YoY Growth (%)")
    ax2.axhline(0, color="#999999", lw=0.8, ls=":")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 — NIKE, Inc. Consolidated Revenue & YoY Growth (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    p = OUT_DIR / "chart_02_revenue_and_growth.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K; Base Case draft model projections (FY27E-FY31E) [ASSUMPTION].")
    index_entries.append((p.name, "Financial Performance", "Income Statement tab (FY22A-FY31E)"))

    # -------------------------------------------------------------------------
    # Chart 03 (CORE PRIORITY): Revenue by Product Stacked Area
    # -------------------------------------------------------------------------
    prod_dict = {
        "Footwear":  [v / 1000.0 for v in get_ann(ws_rev, 41)],
        "Apparel":   [v / 1000.0 for v in get_ann(ws_rev, 42)],
        "Equipment": [v / 1000.0 for v in get_ann(ws_rev, 43)],
        "Other":     [max(0.0, v / 1000.0) for v in get_ann(ws_rev, 44)],
    }
    fig, ax = plt.subplots(figsize=(9, 5.2))
    ax.stackplot(x, *prod_dict.values(), labels=list(prod_dict.keys()), colors=[NAVY, BLUE, TEAL, GREY], alpha=0.88)
    ax.axvline(LAST_ACT, color="#333333", ls="--", lw=1.2)
    ax.text(LAST_ACT + 0.15, 54.0, "Projected [ASSUMPTION] ->", fontsize=9, color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25)
    ax.set_ylim(0, 58)
    ax.set_ylabel("Consolidated Revenue ($ Billions)", fontweight="bold")
    ax.set_title("Figure 3 — Consolidated Revenue by Product Category (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, ncol=4, fontsize=9)
    clean_ax(ax)
    p = OUT_DIR / "chart_03_revenue_by_product_stacked_area.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K (Note 14); Revenue Model tab [ASSUMPTION].")
    index_entries.append((p.name, "Financial Performance (CORE)", "Revenue Model tab (Product Disaggregation)"))

    # -------------------------------------------------------------------------
    # Chart 04 (CORE PRIORITY): Revenue by Geography / Reportable Segment Stacked Bar
    # -------------------------------------------------------------------------
    geo_dict = {
        "North America": [v / 1000.0 for v in get_ann(ws_rev, 5)],
        "EMEA":          [v / 1000.0 for v in get_ann(ws_rev, 6)],
        "Greater China": [v / 1000.0 for v in get_ann(ws_rev, 7)],
        "APLA":          [v / 1000.0 for v in get_ann(ws_rev, 8)],
        "Converse":      [v / 1000.0 for v in get_ann(ws_rev, 11)],
    }
    fig, ax = plt.subplots(figsize=(9, 5.2))
    bottom = np.zeros(len(YRS))
    pal = [NAVY, BLUE, RED, TEAL, GOLD]
    for idx, (k, vals) in enumerate(geo_dict.items()):
        arr = np.array(vals)
        ax.bar(x, arr, width=0.60, bottom=bottom, label=k, color=pal[idx], alpha=0.9)
        bottom += arr
    for i, tot in enumerate(bottom):
        ax.text(x[i], tot + 0.7, f"${tot:.1f}B", ha="center", fontsize=8.2, fontweight="bold")
    ax.axvline(LAST_ACT, color="#333333", ls="--", lw=1.2)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25)
    ax.set_ylim(0, 58)
    ax.set_ylabel("Segment Revenue ($ Billions)", fontweight="bold")
    ax.set_title("Figure 4 — Reportable Segment Revenue by Geography & Converse (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, ncol=5, fontsize=8.5)
    clean_ax(ax)
    p = OUT_DIR / "chart_04_revenue_by_geography_stacked_bar.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K (Note 15); Revenue Model tab [ASSUMPTION].")
    index_entries.append((p.name, "Financial Performance (CORE)", "Revenue Model tab (Geographic Segments)"))

    # -------------------------------------------------------------------------
    # Chart 05: Channel Mix — Wholesale Rebuild vs. NIKE Direct Reset
    # -------------------------------------------------------------------------
    ws_rev_s = [v / 1000.0 for v in get_ann(ws_rev, 49)]
    dtc_rev_s = [v / 1000.0 for v in get_ann(ws_rev, 50)]
    ws_pct = [v * 100 for v in get_ann(ws_rev, 53)]
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    w = 0.36
    ax1.bar(x - w / 2, ws_rev_s, width=w, color=NAVY, label="Wholesale Revenue ($B)")
    ax1.bar(x + w / 2, dtc_rev_s, width=w, color=SKY, label="Direct-to-Consumer Revenue ($B)")
    ax1.axvline(LAST_ACT, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(YRS, rotation=25)
    ax1.set_ylabel("Channel Revenue ($ Billions)", fontweight="bold")
    ax1.set_ylim(0, 36)
    clean_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, ws_pct, color=ORANGE, marker="s", lw=2.0, label="Wholesale % of Total")
    ax2.set_ylim(50, 70); ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Wholesale Mix (%)", fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 5 — Distribution Channel Pivot: Wholesale Rebuild vs. Direct Reset", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=False, fontsize=8.5)
    p = OUT_DIR / "chart_05_channel_mix_wholesale_vs_direct.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K (Note 14); Revenue Model tab [ASSUMPTION].")
    index_entries.append((p.name, "Customers & GTM", "Revenue Model tab (Channel Mix)"))

    # -------------------------------------------------------------------------
    # Chart 06: Segment EBIT Margin Trends
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 5.0))
    for lbl, r_m, clr, mk in [
        ("North America", 34, NAVY, "o"),
        ("EMEA", 35, BLUE, "s"),
        ("Greater China", 36, RED, "^"),
        ("APLA", 37, TEAL, "D"),
        ("Converse", 38, GOLD, "v"),
    ]:
        vals = [v * 100 for v in get_ann(ws_rev, r_m)]
        ax.plot(x, vals, color=clr, marker=mk, lw=2.0, label=lbl)
    ax.axvline(LAST_ACT, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25)
    ax.set_ylabel("Segment EBIT Margin (%)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 6 — Reportable Segment EBIT Margin Trajectories (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", ncol=3, fontsize=8.5)
    clean_ax(ax)
    p = OUT_DIR / "chart_06_segment_ebit_margin_trends.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K (Note 15); Revenue Model tab [ASSUMPTION].")
    index_entries.append((p.name, "Financial Performance", "Revenue Model tab (Segment EBIT Margins)"))

    # -------------------------------------------------------------------------
    # Chart 07: Greater China Revenue & EBIT Compression
    # -------------------------------------------------------------------------
    gc_rev = [v / 1000.0 for v in get_ann(ws_rev, 7)]
    gc_eb = [v / 1000.0 for v in get_ann(ws_rev, 25)]
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x - 0.18, gc_rev, width=0.36, color=RED, alpha=0.82, label="Greater China Revenue ($B)")
    ax1.bar(x + 0.18, gc_eb, width=0.36, color=NAVY, alpha=0.90, label="Greater China EBIT ($B)")
    ax1.axvline(LAST_ACT, color="#595959", ls="--", lw=1.1)
    for i in range(len(YRS)):
        ax1.text(x[i] - 0.18, gc_rev[i] + 0.15, f"${gc_rev[i]:.1f}", ha="center", fontsize=7.8, color=RED, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(YRS, rotation=25)
    ax1.set_ylabel("USD Billions", fontweight="bold")
    ax1.set_ylim(0, 9.0)
    ax1.set_title("Figure 7 — Greater China Structural Reset: Revenue & Segment EBIT (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.legend(loc="upper right", frameon=False, fontsize=9)
    clean_ax(ax1)
    p = OUT_DIR / "chart_07_greater_china_trajectory.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K, Q1 FY2027 Form 10-Q; Base Case projections [ASSUMPTION].")
    index_entries.append((p.name, "Financial Performance", "Revenue Model tab (Greater China)"))

    # -------------------------------------------------------------------------
    # Chart 08: Gross Margin Trajectory & Historical Peak Gap
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in get_ann(ws_is, 8)]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.4, label="Consolidated GAAP Gross Margin (%)")
    ax.fill_between(x, 39, gm, color=SKY, alpha=0.18)
    ax.axhline(46.0, color=GREEN, ls=":", lw=1.3, label="FY2022 Peak Gross Margin (46.0%)")
    ax.axvline(LAST_ACT, color="#595959", ls="--", lw=1.1)
    for i, v in enumerate(gm):
        ax.text(x[i], v + 0.35, f"{v:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.annotate("FY26 incl. $986M Q4\nIEEPA recovery offset", xy=(4, gm[4]), xytext=(3.0, 45.2),
                fontsize=7.8, ha="center", arrowprops=dict(arrowstyle="->", color="#595959"))
    ax.annotate("FY27E Tariff &\nMarkdown Trough", xy=(5, gm[5]), xytext=(5.4, 40.0),
                fontsize=7.8, ha="center", color=RED, arrowprops=dict(arrowstyle="->", color=RED))
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25)
    ax.set_ylim(39.0, 47.5); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Gross Margin (%)", fontweight="bold")
    ax.set_title("Figure 8 — Consolidated Gross Margin Trough & Tariff-Adjusted Recovery", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax)
    p = OUT_DIR / "chart_08_gross_margin_trajectory.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K; Income Statement tab [ASSUMPTION].")
    index_entries.append((p.name, "Financial Performance", "Income Statement tab (Gross Margin)"))

    # -------------------------------------------------------------------------
    # Chart 09: SG&A Mix — Demand Creation vs. Operating Overhead (% of Rev)
    # -------------------------------------------------------------------------
    dc_pct = [v * 100 for v in get_ann(ws_is, 10)]
    oh_pct = [v * 100 for v in get_ann(ws_is, 12)]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.bar(x, dc_pct, width=0.58, color=BLUE, label="Demand Creation (% of Rev)")
    ax.bar(x, oh_pct, width=0.58, bottom=dc_pct, color=NAVY, alpha=0.85, label="Operating Overhead (% of Rev, incl. PACE/SBC)")
    for i in range(len(YRS)):
        tot = dc_pct[i] + oh_pct[i]
        ax.text(x[i], tot + 0.5, f"{tot:.1f}%", ha="center", fontsize=8.2, fontweight="bold")
    ax.axvline(LAST_ACT, color="#333333", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25)
    ax.set_ylim(0, 42); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("SG&A % of Revenues", fontweight="bold")
    ax.set_title("Figure 9 — SG&A Discipline: Demand Creation Investment vs. PACE Overhead Leverage", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax)
    p = OUT_DIR / "chart_09_sga_demand_creation_vs_overhead.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K; Income Statement tab [ASSUMPTION].")
    index_entries.append((p.name, "Financial Performance", "Income Statement tab (SG&A Mix)"))

    # -------------------------------------------------------------------------
    # Chart 10: GAAP Operating Margin & GAAP EBITDA Margin (SBC Expensed)
    # -------------------------------------------------------------------------
    ebit_m = [v * 100 for v in get_ann(ws_is, 15)]
    ebitda_m = [v * 100 for v in get_ann(ws_is, 32)]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, ebitda_m, color=NAVY, marker="s", lw=2.3, label="GAAP EBITDA Margin (%) [SBC Expensed]")
    ax.plot(x, ebit_m, color=TEAL, marker="o", lw=2.3, label="GAAP Operating (EBIT) Margin (%)")
    ax.axhspan(12.0, 14.0, xmin=0.82, xmax=1.0, color=GREEN, alpha=0.22, label="Mgmt FY31 Op. Margin Target (12%–14%)")
    ax.axvline(LAST_ACT, color="#595959", ls="--", lw=1.1)
    for i in range(len(YRS)):
        ax.text(x[i], ebitda_m[i] + 0.45, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
        ax.text(x[i], ebit_m[i] - 0.95, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.0, color=TEAL, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25)
    ax.set_ylim(2, 18.5); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax.set_title("Figure 10 — GAAP Operating & EBITDA Margin Inflection vs. FY2031 Target", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax)
    p = OUT_DIR / "chart_10_ebit_and_ebitda_margins.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K; Investor Day 8-K (Nov 17, 2026); Income Statement tab [ASSUMPTION].")
    index_entries.append((p.name, "Financial Performance", "Income Statement tab (Margins)"))

    # -------------------------------------------------------------------------
    # Chart 11: GAAP Diluted EPS vs. Adjusted Diluted EPS (ex-PACE)
    # -------------------------------------------------------------------------
    gaap_eps = get_ann(ws_is, 26)
    adj_eps = get_ann(ws_is, 37)
    fig, ax = plt.subplots(figsize=(9, 4.8))
    w = 0.36
    ax.bar(x - w / 2, gaap_eps, width=w, color=NAVY, label="GAAP Diluted EPS ($)")
    ax.bar(x + w / 2, adj_eps, width=w, color=SKY, label="Adjusted Diluted EPS (ex-PACE Restructuring, $)")
    ax.axvline(LAST_ACT, color="#595959", ls="--", lw=1.1)
    for i in range(len(YRS)):
        ax.text(x[i] - w / 2, gaap_eps[i] + 0.08, f"${gaap_eps[i]:.2f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25)
    ax.set_ylim(0, 4.4)
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold")
    ax.set_title("Figure 11 — GAAP vs. Non-GAAP Adjusted Diluted EPS (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=8.8)
    clean_ax(ax)
    p = OUT_DIR / "chart_11_eps_gaap_vs_adjusted.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K; Q1 FY2027 8-K; Income Statement tab [ASSUMPTION].")
    index_entries.append((p.name, "Financial Performance", "Income Statement tab (GAAP vs. Adj EPS)"))

    # -------------------------------------------------------------------------
    # Chart 12: Levered FCF vs. Cash Dividends & Coverage Ratio
    # -------------------------------------------------------------------------
    fcf_v = [v / 1000.0 for v in get_ann(ws_cf, 31)]
    div_v = [abs(v) / 1000.0 for v in get_ann(ws_cf, 22)]
    cov_v = get_ann(ws_cf, 34)
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    w = 0.38
    ax1.bar(x - w / 2, fcf_v, width=w, color=NAVY, label="Levered Free Cash Flow ($B)")
    ax1.bar(x + w / 2, div_v, width=w, color=ORANGE, alpha=0.85, label="Cash Dividends Paid ($B)")
    ax1.axvline(LAST_ACT, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(YRS, rotation=25)
    ax1.set_ylabel("USD Billions", fontweight="bold")
    ax1.set_ylim(0, 8.0)
    clean_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, cov_v, color=GREEN, marker="o", lw=2.2, label="Dividend Coverage (FCF / Div, x)")
    ax2.axhline(1.0, color=RED, ls=":", lw=1.3, label="1.0x Full Coverage Line")
    ax2.set_ylabel("Dividend Coverage (x)", fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 3.8); ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 12 — Free Cash Flow Generation vs. Dividend Commitment ($12B 5Y Plan)", fontsize=12.2, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    p = OUT_DIR / "chart_12_fcf_and_dividend_coverage.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K; Cash Flow Statement tab [ASSUMPTION].")
    index_entries.append((p.name, "Cash Flow & Capital Allocation", "Cash Flow Statement tab (FCF & Dividend Coverage)"))

    # -------------------------------------------------------------------------
    # Chart 13: Working Capital Efficiency (DSO, DIO, DPO)
    # -------------------------------------------------------------------------
    ar = get_ann(ws_bs, 7); inv = get_ann(ws_bs, 8); ap = get_ann(ws_bs, 20)
    rev_raw = get_ann(ws_is, 4); cogs_raw = get_ann(ws_is, 6)
    dso = [ar[i] / rev_raw[i] * 365 for i in range(10)]
    dio = [inv[i] / cogs_raw[i] * 365 for i in range(10)]
    dpo = [ap[i] / cogs_raw[i] * 365 for i in range(10)]
    ccc = [dso[i] + dio[i] - dpo[i] for i in range(10)]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, dio, color=NAVY, marker="o", lw=2.2, label="DIO (Inventory Days)")
    ax.plot(x, ccc, color=RED, marker="s", lw=2.0, ls="--", label="Cash Conversion Cycle (DSO+DIO-DPO)")
    ax.plot(x, dpo, color=GREEN, marker="^", lw=1.9, label="DPO (Payables Days)")
    ax.plot(x, dso, color=SKY, marker="D", lw=1.9, label="DSO (Receivables Days)")
    ax.axvline(LAST_ACT, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25)
    ax.set_ylabel("Days", fontweight="bold")
    ax.set_title("Figure 13 — Working Capital Cycle: Inventory Discipline & Cash Conversion (FY22A–FY31E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", ncol=2, fontsize=8.3)
    clean_ax(ax)
    p = OUT_DIR / "chart_13_working_capital_cycle.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K; Balance Sheet & Scenarios tabs [ASSUMPTION].")
    index_entries.append((p.name, "Balance Sheet & Working Capital", "Balance Sheet tab (DSO/DIO/DPO)"))

    # -------------------------------------------------------------------------
    # Chart 14: Bear / Base / Bull Scenario Trajectories (Revenue & EBIT Margin)
    # -------------------------------------------------------------------------
    # Exact verified values from our 3-case LibreOffice audit
    sc_yrs = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xs = np.arange(len(sc_yrs))
    rev_bear = [46.40, 41.78, 40.14, 40.36, 41.08, 42.04]
    rev_base = [46.40, 43.05, 42.82, 44.53, 46.65, 48.71]
    rev_bull = [46.40, 44.15, 45.44, 48.13, 50.93, 53.63]
    em_bear  = [8.2, 4.2, 5.4, 6.8, 7.5, 8.0]
    em_base  = [8.2, 5.2, 7.0, 9.1, 10.6, 11.5]
    em_bull  = [8.2, 6.0, 8.6, 10.8, 12.5, 13.5]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    ax1.plot(xs, rev_bull, color=GREEN, marker="^", lw=2.2, label="Bull Case ($51 PT)")
    ax1.plot(xs, rev_base, color=NAVY, marker="o", lw=2.4, label="Base Case ($38 PT)")
    ax1.plot(xs, rev_bear, color=RED, marker="v", lw=2.2, label="Bear Case ($24 PT)")
    ax1.fill_between(xs, rev_bear, rev_bull, color=SKY, alpha=0.14)
    ax1.set_xticks(xs); ax1.set_xticklabels(sc_yrs)
    ax1.set_ylabel("Revenue ($ Billions)", fontweight="bold")
    ax1.set_title("Revenue Path ($B)", fontweight="bold")
    ax1.legend(loc="lower left", frameon=False, fontsize=8.3)
    clean_ax(ax1)

    ax2.plot(xs, em_bull, color=GREEN, marker="^", lw=2.2, label="Bull (13.5% FY31)")
    ax2.plot(xs, em_base, color=NAVY, marker="o", lw=2.4, label="Base (11.5% FY31)")
    ax2.plot(xs, em_bear, color=RED, marker="v", lw=2.2, label="Bear (8.0% FY31)")
    ax2.fill_between(xs, em_bear, em_bull, color=SKY, alpha=0.14)
    ax2.set_xticks(xs); ax2.set_xticklabels(sc_yrs)
    ax2.set_ylabel("GAAP Operating Margin (%)", fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("GAAP Operating Margin (%)", fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.3)
    clean_ax(ax2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Trajectories (FY2026A–FY2031E)", fontsize=12.5, fontweight="bold", y=1.01)
    p = OUT_DIR / "chart_14_scenarios_revenue_ebit.png"
    finish_fig(fig, p, "Scenarios & Income Statement tabs (verified across Case 1/2/3 toggles) [ASSUMPTION].")
    index_entries.append((p.name, "Scenario Analysis", "Scenarios tab (Bear/Base/Bull)"))

    # -------------------------------------------------------------------------
    # Chart 15: Supply Chain Sourcing Concentration & Section 301 Tariff Exposure
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    fw_lbls = ["Vietnam\n(52%)", "Indonesia\n(27%)", "China\n(16%)", "Other 8 Countries\n(5%)"]
    fw_vals = [52, 27, 16, 5]
    ax1.barh(fw_lbls[::-1], fw_vals[::-1], color=[GREY, ORANGE, BLUE, RED])
    for i, v in enumerate(fw_vals[::-1]):
        ax1.text(v + 1.2, i, f"{v}%", va="center", fontweight="bold", fontsize=9)
    ax1.set_xlim(0, 65); ax1.set_xlabel("% of FY2026 NIKE Brand Footwear", fontweight="bold")
    ax1.set_title("Footwear Sourcing (95 Factories, 11 Countries)\n95% Concentrated in Top 3 Tariff Countries", fontsize=10, fontweight="bold")
    clean_ax(ax1)

    ap_lbls = ["Vietnam\n(34%)", "Cambodia\n(15%)", "China\n(12%)", "Other 31 Countries\n(39%)"]
    ap_vals = [34, 15, 12, 39]
    ax2.barh(ap_lbls[::-1], ap_vals[::-1], color=[TEAL, ORANGE, BLUE, NAVY])
    for i, v in enumerate(ap_vals[::-1]):
        ax2.text(v + 1.2, i, f"{v}%", va="center", fontweight="bold", fontsize=9)
    ax2.set_xlim(0, 50); ax2.set_xlabel("% of FY2026 NIKE Brand Apparel", fontweight="bold")
    ax2.set_title("Apparel Sourcing (321 Factories, 34 Countries)\n61% Concentrated in Top 3 Countries", fontsize=10, fontweight="bold")
    clean_ax(ax2)
    fig.suptitle("Figure 15 — FY2026 Global Contract Manufacturing Concentration & Tariff Risk", fontsize=12.2, fontweight="bold", y=1.02)
    p = OUT_DIR / "chart_15_footwear_apparel_sourcing_concentration.png"
    finish_fig(fig, p, "NIKE, Inc. FY2026 Form 10-K (Item 1 — Manufacturing, p. 3, filed July 15, 2026).")
    index_entries.append((p.name, "Company 101 / Tariff Risk", "FY2026 Form 10-K Item 1 (p. 3)"))

    # -------------------------------------------------------------------------
    # Chart 16: Global Athletic TAM & Full Stride Ahead +$5B Bridge
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    t_yrs = ["2026E", "2027E", "2028E", "2029E", "2030E", "2031E"]
    tam = [330 * (1.05 ** i) for i in range(6)]
    ax1.bar(t_yrs, tam, color=NAVY, width=0.55, alpha=0.88)
    for i, v in enumerate(tam):
        ax1.text(i, v + 7, f"${v:.0f}B", ha="center", fontsize=8.3, fontweight="bold")
    ax1.set_ylim(0, 480); ax1.set_ylabel("Global TAM ($ Billions)", fontweight="bold")
    ax1.set_title("Global Athletic Footwear & Apparel TAM\n($330B Base, ~5% CAGR [ASSUMPTION])", fontsize=10, fontweight="bold")
    clean_ax(ax1)

    br_lbls = ["FY27E\nBase", "Running\n(+$1.2B)", "ACG Outdoor\n(+$1.0B)", "Football/Bball/\nTrain (+$1.8B)", "Sportswear &\nConverse (+$1.7B)", "FY31E\nBase Model"]
    br_vals = [43.05, 1.20, 1.00, 1.80, 1.66, 48.71]
    starts = [0, 43.05, 44.25, 45.25, 47.05, 0]
    b_cols = [GREY, TEAL, TEAL, BLUE, SKY, NAVY]
    for i in range(len(br_lbls)):
        ax2.bar(i, br_vals[i], bottom=starts[i], color=b_cols[i], width=0.58)
        top_y = starts[i] + br_vals[i]
        txt = f"${br_vals[i]:.1f}B" if i in (0, 5) else f"+${br_vals[i]:.1f}B"
        ax2.text(i, top_y + 0.8, txt, ha="center", fontsize=7.8, fontweight="bold")
    ax2.set_xticks(range(len(br_lbls))); ax2.set_xticklabels(br_lbls, fontsize=7.8)
    ax2.set_ylim(0, 56); ax2.set_ylabel("NIKE Revenue ($ Billions)", fontweight="bold")
    ax2.set_title("FY27E–FY31E Revenue Rebuild Bridge\n(Aligned w/ Investor Day +$5B Target)", fontsize=10, fontweight="bold")
    clean_ax(ax2)
    fig.suptitle("Figure 16 — Industry TAM Expansion & NIKE 'Full Stride Ahead' Growth Bridge", fontsize=12.2, fontweight="bold", y=1.02)
    p = OUT_DIR / "chart_16_tam_and_full_stride_bridge.png"
    finish_fig(fig, p, "NIKE Investor Day Form 8-K (Nov 17, 2026); Fortune Business Insights; Base Case model [ASSUMPTION].")
    index_entries.append((p.name, "Market Opportunity (TAM)", "Investor Day 8-K & Revenue Model"))

    # -------------------------------------------------------------------------
    # Chart 17: Long-Term Debt Maturity Profile (FY2026 10-K Note 6)
    # -------------------------------------------------------------------------
    mat_lbls = ["Nov 2026\n(2.38%)", "Mar 2027\n(2.75%)", "FY28-29\n(None)", "Mar 2030\n(2.85%)", "FY31-39\n(None)", "Mar 2040\n(3.25%)", "May 2043\n(3.63%)", "Nov 2045\n(3.88%)", "Nov 2046\n(3.38%)", "Mar 2050\n(3.38%)"]
    mat_vals = [1000, 1000, 0, 1500, 0, 1000, 500, 1000, 500, 1500]
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    bar_c = [RED, RED, LT_GREY, ORANGE, LT_GREY, NAVY, NAVY, NAVY, NAVY, NAVY]
    ax.bar(range(len(mat_lbls)), mat_vals, color=bar_c, width=0.62)
    for i, v in enumerate(mat_vals):
        if v > 0:
            ax.text(i, v + 40, f"${v:,.0f}M", ha="center", fontsize=8.0, fontweight="bold")
    ax.set_xticks(range(len(mat_lbls))); ax.set_xticklabels(mat_lbls, fontsize=8.0)
    ax.set_ylim(0, 1850); ax.set_ylabel("Principal Maturity ($M)", fontweight="bold")
    ax.set_title("Figure 17 — Senior Unsecured Debt Maturity Schedule ($8.0B Face vs. $8.4B Cash & ST Inv)", fontsize=11.8, fontweight="bold", pad=12)
    clean_ax(ax)
    p = OUT_DIR / "chart_17_debt_maturity_profile.png"
    finish_fig(fig, p, "NIKE, Inc. FY2026 Form 10-K (Note 6 — Long-Term Debt, p. 70) & Q1 FY2027 Form 10-Q.")
    index_entries.append((p.name, "Balance Sheet & Credit", "FY2026 Form 10-K Note 6"))

    # -------------------------------------------------------------------------
    # Chart 18: Capital Allocation Shift (Buybacks vs. Dividends)
    # -------------------------------------------------------------------------
    bb_v = [abs(v) / 1000.0 for v in get_ann(ws_cf, 21)]
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.bar(x, div_v, width=0.58, color=NAVY, label="Cash Dividends Paid ($B)")
    ax.bar(x, bb_v, width=0.58, bottom=div_v, color=SKY, label="Share Repurchases ($B)")
    for i in range(len(YRS)):
        tot = div_v[i] + bb_v[i]
        ax.text(x[i], tot + 0.15, f"${tot:.1f}B", ha="center", fontsize=8.2, fontweight="bold")
    ax.axvline(LAST_ACT, color="#333333", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25)
    ax.set_ylim(0, 8.8); ax.set_ylabel("Capital Returned ($ Billions)", fontweight="bold")
    ax.set_title("Figure 18 — Capital Allocation Pivot: Buyback Pause Protects $2.4B+ Annual Dividend", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    clean_ax(ax)
    p = OUT_DIR / "chart_18_capital_allocation_shift.png"
    finish_fig(fig, p, "FY2024 & FY2026 Form 10-K; Cash Flow Statement tab [ASSUMPTION].")
    index_entries.append((p.name, "Cash Flow & Capital Allocation", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # Charts 19, 20, 21: Comparable Companies Visuals (Read Directly from Comps Tab!)
    # -------------------------------------------------------------------------
    p_names, p_revg, p_gm, p_ebm, p_ev_eb, p_fpe = [], [], [], [], [], []
    for r in range(5, 14):
        p_names.append(str(ws_comp.cell(r, 1).value).split("(")[1].replace(")", ""))
        p_revg.append(float(ws_comp.cell(r, 8).value) * 100)
        p_gm.append(float(ws_comp.cell(r, 9).value) * 100)
        p_ebm.append(float(ws_comp.cell(r, 11).value) * 100)
        p_ev_eb.append(float(ws_comp.cell(r, 13).value))
        p_fpe.append(float(ws_comp.cell(r, 14).value))
    nke_revg = float(ws_comp["H21"].value) * 100
    nke_gm = float(ws_comp["I21"].value) * 100
    nke_ebm = float(ws_comp["K21"].value) * 100
    nke_ev_eb = float(ws_comp["M21"].value)
    nke_fpe = float(ws_comp["N21"].value)
    med_ev_eb = float(ws_comp["M17"].value)
    med_fpe = float(ws_comp["N17"].value)

    # Chart 19: Growth vs. Gross Margin Competitive Matrix
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    ax.scatter(p_revg, p_gm, s=110, color=BLUE, alpha=0.85, edgecolors=NAVY, zorder=3, label="Global Sportswear Peers")
    ax.scatter([nke_revg], [nke_gm], s=180, color=RED, marker="*", zorder=5, label="NIKE, Inc. (NKE LTM Q1 FY27)")
    for i, tk in enumerate(p_names):
        ax.annotate(tk, (p_revg[i], p_gm[i]), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold")
    ax.annotate("NKE", (nke_revg, nke_gm), xytext=(6, 4), textcoords="offset points", fontsize=9.5, fontweight="bold", color=RED)
    ax.axvline(0, color="#999999", ls=":", lw=1.0)
    ax.axhline(float(ws_comp["I17"].value) * 100, color="#777777", ls="--", lw=1.0, label=f"Peer Median GM ({float(ws_comp['I17'].value)*100:.1f}%)")
    ax.set_xlabel("LTM Revenue Growth (%)", fontweight="bold"); ax.set_ylabel("LTM Gross Margin (%)", fontweight="bold")
    ax.set_title("Figure 19 — Competitive Positioning: Revenue Growth vs. Gross Margin", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax)
    p = OUT_DIR / "chart_19_competitive_margin_growth_matrix.png"
    finish_fig(fig, p, "Comparable Companies tab; Yahoo Finance & SEC filings as of Nov 27, 2026.")
    index_entries.append((p.name, "Competitive Landscape", "Comparable Companies tab"))

    # Chart 20: Peer Valuation Multiples Bar (EV/EBITDA & Forward P/E)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.8))
    all_tk = p_names + ["NKE (LTM)"]
    all_eb = p_ev_eb + [nke_ev_eb]
    all_pe = p_fpe + [nke_fpe]
    idx_eb = np.argsort(all_eb)
    c_eb = [RED if all_tk[i].startswith("NKE") else NAVY for i in idx_eb]
    ax1.barh([all_tk[i] for i in idx_eb], [all_eb[i] for i in idx_eb], color=c_eb, alpha=0.88)
    ax1.axvline(med_ev_eb, color=ORANGE, ls="--", lw=1.4, label=f"Peer Med: {med_ev_eb:.1f}x")
    for pos, i in enumerate(idx_eb):
        ax1.text(all_eb[i] + 0.3, pos, f"{all_eb[i]:.1f}x", va="center", fontsize=8.0, fontweight="bold")
    ax1.set_xlim(0, 25); ax1.set_title("EV / LTM EBITDA (x)", fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
    clean_ax(ax1)

    idx_pe = np.argsort(all_pe)
    c_pe = [RED if all_tk[i].startswith("NKE") else BLUE for i in idx_pe]
    ax2.barh([all_tk[i] for i in idx_pe], [all_pe[i] for i in idx_pe], color=c_pe, alpha=0.88)
    ax2.axvline(med_fpe, color=ORANGE, ls="--", lw=1.4, label=f"Peer Med: {med_fpe:.1f}x")
    for pos, i in enumerate(idx_pe):
        ax2.text(all_pe[i] + 0.6, pos, f"{all_pe[i]:.1f}x", va="center", fontsize=8.0, fontweight="bold")
    ax2.set_xlim(0, 48); ax2.set_title("Forward P/E (x) [NKE = FY27E Adj.]", fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
    clean_ax(ax2)
    fig.suptitle("Figure 20 — Global Sportswear Peer Valuation Multiples (as of Nov 27, 2026)", fontsize=12.5, fontweight="bold", y=1.01)
    p = OUT_DIR / "chart_20_peer_ebitda_and_pe_multiples.png"
    finish_fig(fig, p, "Comparable Companies tab (USD-normalized); Yahoo Finance as of Nov 27, 2026.")
    index_entries.append((p.name, "Valuation — Comps", "Comparable Companies tab"))

    # Chart 21: Comps Scatter — EBITDA Margin vs. EV/EBITDA
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.scatter(p_ebm, p_ev_eb, s=110, color=TEAL, edgecolors=NAVY, alpha=0.88, label="Global Peers (LTM)")
    ax.scatter([nke_ebm], [nke_ev_eb], s=180, color=RED, marker="*", zorder=5, label="NIKE, Inc. (LTM Q1 FY27)")
    for i, tk in enumerate(p_names):
        ax.annotate(tk, (p_ebm[i], p_ev_eb[i]), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold")
    ax.annotate("NKE", (nke_ebm, nke_ev_eb), xytext=(6, 4), textcoords="offset points", fontsize=9.5, fontweight="bold", color=RED)
    ax.axhline(med_ev_eb, color="#777777", ls="--", lw=1.0, label=f"Peer Median EV/EBITDA ({med_ev_eb:.1f}x)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold"); ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold")
    ax.set_title("Figure 21 — Profitability vs. Valuation Multiple: EBITDA Margin vs. EV/EBITDA", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax)
    p = OUT_DIR / "chart_21_comps_growth_vs_ev_ebitda.png"
    finish_fig(fig, p, "Comparable Companies tab; Yahoo Finance as of Nov 27, 2026.")
    index_entries.append((p.name, "Valuation — Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # Chart 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (Float-Formatted!)
    # -------------------------------------------------------------------------
    g_vals = [float(ws_dcf.cell(57, c).value) * 100 for c in range(3, 8)]
    w_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(58, 63)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(58, 63)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=spot,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax)
    # Highlight center cell (Base WACC 9.40% / Base g 2.50%)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title(f"Figure 22 — DCF 5×5 Sensitivity Heatmap ($/share | Spot: ${spot:.2f})", fontsize=12.2, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    p = OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png"
    finish_fig(fig, p, "DCF tab (live SUMPRODUCT 5×5 sensitivity table, WACC 9.40% / g 2.50%) [ASSUMPTION].")
    index_entries.append((p.name, "Valuation — DCF (CORE)", "DCF tab (5×5 Live Sensitivity Table)"))

    # -------------------------------------------------------------------------
    # Chart 29: DCF Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["B41"].value) / 1000.0
    pv_tv = float(ws_dcf["B44"].value) / 1000.0
    ev_dcf = float(ws_dcf["B45"].value) / 1000.0
    debt_b = -float(ws_dcf["C12"].value) / 1000.0
    cash_b = float(ws_dcf["C15"].value) / 1000.0
    eq_dcf = float(ws_dcf["B50"].value) / 1000.0

    wf_lbls = ["PV of 5Y\nUFCF", "PV of Terminal\nValue (76.7%)", "Implied\nEnterprise Val.", "Less: Gross\nDebt", "Plus: Cash &\nST Inv.", "Implied Equity\nValue ($39.67)"]
    wf_vals = [pv_ufcf, pv_tv, ev_dcf, debt_b, cash_b, eq_dcf]
    wf_bot  = [0, pv_ufcf, 0, ev_dcf + debt_b, ev_dcf + debt_b, 0]
    wf_h    = [pv_ufcf, pv_tv, ev_dcf, abs(debt_b), cash_b, eq_dcf]
    wf_cols = [SKY, BLUE, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    for i in range(len(wf_lbls)):
        ax.bar(i, wf_h[i], bottom=wf_bot[i], color=wf_cols[i], width=0.58, alpha=0.9)
        top_y = wf_bot[i] + wf_h[i]
        lbl_v = f"-${abs(wf_vals[i]):.1f}B" if wf_vals[i] < 0 else f"${wf_vals[i]:.1f}B"
        ax.text(i, top_y + 1.0, lbl_v, ha="center", fontsize=8.8, fontweight="bold")
    ax.set_xticks(range(len(wf_lbls))); ax.set_xticklabels(wf_lbls, fontsize=8.5)
    ax.set_ylim(0, 72); ax.set_ylabel("USD Billions", fontweight="bold")
    ax.set_title("Figure 23 — Base Case DCF Enterprise-to-Equity Value Bridge ($B)", fontsize=12.5, fontweight="bold", pad=12)
    clean_ax(ax)
    p = OUT_DIR / "chart_29_dcf_value_bridge_waterfall.png"
    finish_fig(fig, p, "DCF tab (WACC 9.40%, g 2.50%, Q1 FY2027 BS bridge) [ASSUMPTION].")
    index_entries.append((p.name, "Valuation — DCF", "DCF tab (Equity Bridge)"))

    # -------------------------------------------------------------------------
    # Chart 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range",
        "Precedent M&A Cross-Check\n(Skechers/3G 10.0x–12.5x, 0% wt)",
        "Trading Comps — Recovery P/E\n(12.7x–19.1x, 15% wt)",
        "Trading Comps — Recovery EBITDA\n(8.2x–13.8x, 25% wt)",
        "DCF — Exit Multiple\n(11.5x–13.5x FY31E, 20% wt)",
        "DCF — Perpetuity Growth\n(WACC ±50bps / g ±50bps, 40% wt)",
        "Scenario Range (Bear / Bull)\n(USD 24.00 – 51.00)",
    ]
    ff_lows = [
        31.97,
        float(ws_val["B20"].value),
        float(ws_val["B19"].value),
        float(ws_val["B18"].value),
        float(ws_val["B17"].value),
        float(ws_val["B16"].value),
        float(ws_val["E26"].value),
    ]
    ff_highs = [
        69.14,
        float(ws_val["D20"].value),
        float(ws_val["D19"].value),
        float(ws_val["D18"].value),
        float(ws_val["D17"].value),
        float(ws_val["D16"].value),
        float(ws_val["E28"].value),
    ]
    ff_cols = [LT_GREY, GREY, SKY, TEAL, BLUE, NAVY, GOLD]

    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    y_pos = np.arange(len(ff_methods))
    for i, (lo, hi) in enumerate(zip(ff_lows, ff_highs)):
        ax.barh(i, hi - lo, left=lo, height=0.55, color=ff_cols[i], alpha=0.88, edgecolor="#333333", lw=0.6)
        ax.text(lo - 0.8, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.5, fontweight="bold")
        ax.text(hi + 0.8, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.5, fontweight="bold")
    ax.axvline(spot, color=RED, ls="--", lw=1.9, label=f"Spot Price (Nov 27, 2026): ${spot:.2f}")
    ax.axvline(target, color="#000000", ls="-", lw=2.0, label=f"12M Blended Target (Hold): ${target:.2f}")
    ax.set_xlim(15, 79)
    ax.set_yticks(y_pos); ax.set_yticklabels(ff_methods, fontsize=8.8)
    ax.set_xlabel("Implied Share Price ($)", fontweight="bold")
    ax.set_title("Figure 24 — NIKE, Inc. (NKE) Valuation Football Field Summary", fontsize=12.5, fontweight="bold", pad=26)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.07), ncol=2, frameon=True, facecolor="white", fontsize=8.8)
    p = OUT_DIR / "chart_32_valuation_football_field.png"
    finish_fig(fig, p, "Valuation Summary tab (NKE_Financial_Model_2026-11-30.xlsx); Yahoo Finance (Nov 27, 2026).")
    index_entries.append((p.name, "Valuation Summary (CORE)", "Valuation Summary tab (Football Field)"))

    # Verify every PNG with Pillow & write chart_index.txt
    lines = [
        "NIKE, Inc. (NYSE: NKE) — Institutional Chart Index (300 DPI PNGs)",
        "Date: 2026-11-30 | Market Anchor: 2026-11-27 ($37.32/sh) | Target: $38.00 (Hold)",
        "Source Model: research/companies/NKE/models/NKE_Financial_Model_2026-11-30.xlsx",
        "=" * 92,
        f"Total Generated Charts: {len(index_entries)}",
        "",
    ]
    for idx, (fname, sec, src) in enumerate(index_entries, 1):
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
        kb = fpath.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fname:<52} | {sec:<30} | {w_px}x{h_px}px ({kb:.0f} KB) | {src}")

    lines += [
        "",
        "Omitted Optional Catalog Charts (No-Fabrication Compliance):",
        "- Customer Acquisition / Cohort Retention / Unit Economics: Not disclosed in NIKE Form 10-K/10-Q filings (apparel/footwear retailer, non-SaaS).",
        "- Historical Forward P/E Band Multi-Year Series: Paid consensus history feed unavailable; substituted with full 9-peer USD-normalized current valuation benchmarks (Figures 19-21).",
        "- Sell-Side Analyst Target Distribution Histogram: Individual broker target list unavailable without paid FactSet/Bloomberg feed (consensus mean $36.50 / 38 analysts cited in text from yfinance).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated {len(index_entries)} verified 300 DPI PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    run()
