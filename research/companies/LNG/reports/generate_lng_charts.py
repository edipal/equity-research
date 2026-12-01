#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator — Cheniere Energy, Inc. (NYSE: LNG)
Generates 20 publication-grade 300 DPI PNG charts + chart_index.txt
reading directly from the LibreOffice-recalculated LNG_Financial_Model_2026-11-30.xlsx
and verified market CSVs in research/companies/LNG/data/.
"""

from __future__ import annotations

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

ROOT = Path("research/companies/LNG")
MODEL_PATH = ROOT / "models/LNG_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2A9D8F"
GREEN = "#4F8A4B"
ORANGE = "#D97724"
RED = "#C00000"
GREY = "#7F7F7F"
LT_GREY = "#D9D9D9"
DARK = "#262626"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def save_fig(fig, filename: str, source: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def style_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Helper to extract FY annual columns (exclude LTM col 6 for smooth annual timelines: cols 2,3,4,5,7,8,9,10,11)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_labels = [ws_is.cell(4, c).value for c in ann_cols]  # FY2022A..FY2025A, FY2026E..FY2030E
    # Note: index 3 is FY2025A (last full actual year), index 4 is FY2026E (first projected year)
    def row_vals(ws, r, cols=ann_cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    cur_px = float(ws_val["C6"].value)
    tgt_px = float(ws_val["C7"].value)
    dcf_perp_px = float(ws_dcf["C56"].value)
    dcf_mult_px = float(ws_dcf["D56"].value)
    sotp_px = float(ws_val["C37"].value)

    chart_log: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: 2-Year Stock Price Performance (LNG vs S&P 500 & XLE)
    # -------------------------------------------------------------------------
    lng_df = pd.read_csv(DATA_DIR / "lng_price_history.csv", index_col=0, parse_dates=True)
    spx_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", index_col=0, parse_dates=True)
    xle_df = pd.read_csv(DATA_DIR / "xle_price_history.csv", index_col=0, parse_dates=True)
    for d in (lng_df, spx_df, xle_df):
        d.index = pd.to_datetime(d.index, utc=True).tz_convert("America/New_York").tz_localize(None)
    cutoff = lng_df.index[-1] - pd.Timedelta(days=730)
    lng_2y = lng_df[lng_df.index >= cutoff]["Close"]
    spx_2y = spx_df[spx_df.index >= cutoff]["Close"]
    xle_2y = xle_df[xle_df.index >= cutoff]["Close"]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [2.2, 1]}, sharex=True)
    ax1.plot(lng_2y.index, lng_2y.values, color=NAVY, lw=2.2, label=f"Cheniere Energy (LNG): ${cur_px:.2f}")
    ax1.axhline(tgt_px, color=GREEN, ls="--", lw=1.4, label=f"12M Price Target: ${tgt_px:.2f} (+{(tgt_px/cur_px-1)*100:.1f}%)")
    ax1.axhspan(186.20, 330.73, color=PALE_BLUE, alpha=0.18, label="52W Range ($186.20–$330.73)")
    ax1.set_ylabel("Share Price ($)", fontsize=10, fontweight="bold")
    ax1.set_title("Figure 1 — Cheniere Energy (NYSE: LNG) 2-Year Price & Relative Performance", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    style_axes(ax1)

    ax2.plot(lng_2y.index, (lng_2y / lng_2y.iloc[0] - 1) * 100, color=NAVY, lw=1.8, label="LNG (%)")
    ax2.plot(spx_2y.index, (spx_2y / spx_2y.iloc[0] - 1) * 100, color=GREY, lw=1.4, ls="--", label="S&P 500 (%)")
    ax2.plot(xle_2y.index, (xle_2y / xle_2y.iloc[0] - 1) * 100, color=ORANGE, lw=1.4, ls="-.", label="Energy Select (XLE %)")
    ax2.axhline(0, color="#999999", lw=0.8)
    ax2.set_ylabel("2Y Return (%)", fontsize=10, fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.legend(loc="upper left", ncol=3, frameon=False, fontsize=8.5)
    style_axes(ax2)
    f1 = save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily market data through 2026-11-27; Analyst Model [ASSUMPTION] for 12M Target.")
    chart_log.append((f1.name, "Page 1 / Executive Summary", "2-Year Stock Price & Relative Performance vs. S&P 500 and XLE", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Total Revenue ($M) & YoY Growth (%)
    # -------------------------------------------------------------------------
    revs = row_vals(ws_is, 5)
    rev_g = [None] + [(revs[i] / revs[i-1] - 1) * 100 for i in range(1, len(revs))]
    x = np.arange(len(ann_labels))
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    colors = [NAVY if i < 4 else LT_BLUE for i in range(len(ann_labels))]
    bars = ax1.bar(x, [r/1000 for r in revs], width=0.58, color=colors, alpha=0.92, label="Consolidated Revenue ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.5, f"${revs[i]/1000:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax1.text(3.65, max(revs)/1000 * 1.05, "Projected ->", fontsize=9, color="#595959", fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontsize=9)
    ax1.set_ylabel("Total Consolidated Revenue ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs)/1000 * 1.18)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.0, label="YoY Growth (%)")
    ax2.axhline(0, color="#999999", lw=0.7, ls=":")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 — Consolidated GAAP Revenue & YoY Growth (FY2022A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    f2 = save_fig(fig, "chart_02_revenue_and_growth.png", "FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, Analyst Base Case Model [ASSUMPTION].")
    chart_log.append((f2.name, "Financial Analysis", "Consolidated Revenue & YoY Growth Trajectory", "SEC 10-K/10-Q & Model"))

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Contract Stream (Stacked Area)
    # -------------------------------------------------------------------------
    lt_rev = row_vals(ws_rev, 17)
    st_rev = row_vals(ws_rev, 18)
    tp_oth_rev = [ws_rev.cell(19, c).value + ws_rev.cell(21, c).value + ws_rev.cell(23, c).value + ws_rev.cell(24, c).value for c in ann_cols]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(
        x,
        [v/1000 for v in lt_rev],
        [v/1000 for v in st_rev],
        [v/1000 for v in tp_oth_rev],
        labels=["Long-Term Third-Party SPAs", "Short-Term / CMI Integrated Marketing", "Third-Party LNG, Regas & Sublease"],
        colors=[NAVY, LT_BLUE, TEAL],
        alpha=0.88,
    )
    ax.axvline(3.5, color="#404040", ls="--", lw=1.2)
    ax.text(3.65, 32.5, "Projected ->", fontsize=9.5, color="#404040", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9)
    ax.set_ylabel("Core Operating Revenue ex-Derivative MtM ($B)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 3 — Core Revenue by Contract Stream (Stacked Area, FY2022A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    f3 = save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2023–FY2025 10-K Item 7, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION]. Excludes non-cash derivative MtM.")
    chart_log.append((f3.name, "Core Priority / Revenue Model", "Core Revenue by Contract Stream (Stacked Area)", "10-K/10-Q & Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography (Stacked Bar, FY2023A-FY2030E)
    # -------------------------------------------------------------------------
    geo_cols = [3, 4, 5, 7, 8, 9, 10, 11]
    geo_labels = [ws_is.cell(4, c).value for c in geo_cols]
    xg = np.arange(len(geo_labels))
    us_g = np.array(row_vals(ws_rev, 30, geo_cols)) / 1000
    sg_g = np.array(row_vals(ws_rev, 31, geo_cols)) / 1000
    uk_g = np.array(row_vals(ws_rev, 32, geo_cols)) / 1000
    oth_g = np.array(row_vals(ws_rev, 33, geo_cols)) / 1000
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    w = 0.60
    ax.bar(xg, oth_g, w, label="Other Countries (Europe / Asia / Americas)", color=NAVY)
    ax.bar(xg, us_g, w, bottom=oth_g, label="United States (Portfolio FOB Counterparties)", color=BLUE)
    ax.bar(xg, sg_g, w, bottom=oth_g+us_g, label="Singapore (Asian Trading Hub)", color=TEAL)
    ax.bar(xg, uk_g, w, bottom=oth_g+us_g+sg_g, label="United Kingdom (European Trading Hub)", color=ORANGE)
    ax.axvline(2.5, color="#404040", ls="--", lw=1.1)
    ax.text(2.65, (oth_g+us_g+sg_g+uk_g).max() * 1.03, "Projected ->", fontsize=9, color="#404040", fontweight="bold")
    ax.set_xticks(xg)
    ax.set_xticklabels(geo_labels, fontsize=9)
    ax.set_ylabel("ASC 606 External Customer Revenues ($B)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, (oth_g+us_g+sg_g+uk_g).max() * 1.15)
    ax.set_title("Figure 4 — Revenue by Counterparty Geography (10-K Note 20, FY2023A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    f4 = save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2025 Form 10-K Note 20 (FY2023A–FY2025A exact); FY2026E–FY2030E projected [ASSUMPTION].")
    chart_log.append((f4.name, "Core Priority / Revenue Model", "Revenue by Geography (Stacked Bar)", "FY2025 10-K Note 20 & Model"))

    # -------------------------------------------------------------------------
    # CHART 05: Liquefaction Capacity Buildout Roadmap (mtpa)
    # -------------------------------------------------------------------------
    stages = ["SPL T1–6\n(Operating)", "CCL T1–3\n(Operating)", "CCL Stage 3\n(Done Aug '26)", "Total Operating\n(Q3 2026)", "CCL Midscale\nT8 & T9 (2H '28)", "SPL Exp Ph 1\n(FID '27E / '30E)", "Long-Term\nPermitting Pipe."]
    vals_mtpa = [30.5, 15.5, 10.0, 56.0, 5.0, 6.0, 38.0]
    bottoms = [0, 30.5, 46.0, 0, 56.0, 61.0, 67.0]
    bar_cols = [NAVY, BLUE, TEAL, DARK, ORANGE, LT_BLUE, LT_GREY]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xs = np.arange(len(stages))
    for i in range(len(stages)):
        ax.bar(xs[i], vals_mtpa[i], bottom=bottoms[i], width=0.58, color=bar_cols[i], edgecolor="#333333", lw=0.6)
        top = bottoms[i] + vals_mtpa[i]
        lbl = f"{vals_mtpa[i]:.1f} mtpa" if i == 3 else f"+{vals_mtpa[i]:.1f}" if i > 3 else f"{vals_mtpa[i]:.1f}"
        ax.text(xs[i], top + 1.5, lbl, ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_xticks(xs)
    ax.set_xticklabels(stages, fontsize=8.5)
    ax.set_ylabel("Liquefaction Capacity (mtpa)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 118)
    ax.set_title("Figure 5 — Cheniere Liquefaction Capacity Buildout & Permitting Runway (mtpa)", fontsize=12, fontweight="bold", pad=12)
    style_axes(ax)
    f5 = save_fig(fig, "chart_05_liquefaction_capacity_roadmap.png", "Q3 2026 Earnings Release (8-K, 2026-10-29). ~56 mtpa operating, ~5 mtpa under construction, >40 mtpa in permitting.")
    chart_log.append((f5.name, "Company Overview / Growth", "Liquefaction Capacity Buildout & Permitting Runway", "Q3 2026 8-K"))

    # -------------------------------------------------------------------------
    # CHART 06: LNG Volumes Recognized (TBtu) & Exported Cargoes
    # -------------------------------------------------------------------------
    lt_v = np.array(row_vals(ws_rev, 7))
    st_v = np.array(row_vals(ws_rev, 8))
    tp_v = np.array(row_vals(ws_rev, 9))
    cargoes = row_vals(ws_rev, 11)
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x, lt_v, 0.58, label="Long-Term SPA Volumes (TBtu)", color=NAVY)
    ax1.bar(x, st_v, 0.58, bottom=lt_v, label="Short-Term / CMI Volumes (TBtu)", color=LT_BLUE)
    ax1.bar(x, tp_v, 0.58, bottom=lt_v+st_v, label="Third-Party Procured (TBtu)", color=LT_GREY)
    ax1.axvline(3.5, color="#404040", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontsize=9)
    ax1.set_ylabel("LNG Volumes Recognized (TBtu)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 4000)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, cargoes, color=ORANGE, marker="s", lw=2.0, label="Exported Cargoes (RHS)")
    for i, cv in enumerate(cargoes):
        ax2.text(x[i], cv + 22, f"{int(cv)}", ha="center", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("LNG Cargoes Exported", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(450, 1050)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 6 — LNG Volumes Recognized (TBtu) & Exported Cargoes (FY2022A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    f6 = save_fig(fig, "chart_06_lng_volumes_and_cargoes.png", "FY2023–FY2025 10-Ks, Q3 2026 8-K, Revenue Model tab [ASSUMPTION].")
    chart_log.append((f6.name, "Revenue Model / KPIs", "LNG Volumes Recognized (TBtu) & Exported Cargoes", "10-K/10-Q & Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 07: Realized LT SPA vs. ST/CMI LNG Pricing ($/MMBtu)
    # -------------------------------------------------------------------------
    lt_p = row_vals(ws_rev, 12)
    st_p = row_vals(ws_rev, 13)
    bl_p = row_vals(ws_rev, 14)
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, st_p, color=ORANGE, marker="^", lw=2.2, label="Short-Term / CMI Realized Price ($/MMBtu)")
    ax.plot(x, bl_p, color=BLUE, marker="o", lw=2.0, ls="--", label="Blended Realized LNG Price ($/MMBtu)")
    ax.plot(x, lt_p, color=NAVY, marker="s", lw=2.2, label="Long-Term SPA Realized Price ($/MMBtu)")
    ax.fill_between(x, lt_p, st_p, color=ORANGE, alpha=0.10, label="CMI Open-Market Spread Premium")
    ax.axvline(3.5, color="#404040", ls="--", lw=1.1)
    ax.text(3.65, max(st_p)*0.92, "2027–28 Supply Wave\nSpot Normalization ->", fontsize=8.5, color="#404040", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9)
    ax.set_ylabel("Realized LNG Price ($/MMBtu)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 7 — Realized Long-Term SPA vs. CMI Spot LNG Pricing ($/MMBtu)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    f7 = save_fig(fig, "chart_07_realized_lng_pricing_spread.png", "Implied realized prices from 10-K/10-Q LNG revenue & TBtu disclosures; FY26E–FY30E [ASSUMPTION].")
    chart_log.append((f7.name, "Pricing & Contract Mix", "Realized LT SPA vs. CMI Spot Pricing ($/MMBtu)", "10-K/10-Q & Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 08: GAAP EBITDA vs. Non-GAAP Consolidated Adjusted EBITDA
    # -------------------------------------------------------------------------
    gaap_eb = [v/1000 for v in row_vals(ws_is, 37)]
    adj_eb = [v/1000 for v in row_vals(ws_is, 40)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    w = 0.36
    ax.bar(x - w/2, gaap_eb, w, color=LT_GREY, edgecolor=GREY, label="GAAP EBITDA (incl. Non-Cash IPM MtM)")
    b2 = ax.bar(x + w/2, adj_eb, w, color=NAVY, label="Consolidated Adjusted EBITDA (Non-GAAP)")
    for i, b in enumerate(b2):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.25, f"${adj_eb[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color="#404040", ls="--", lw=1.1)
    ax.annotate("June 2026 NPNS Election\nEliminates IPM MtM Swings", xy=(5, gaap_eb[5]), xytext=(5.2, 13.5),
                arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.3), fontsize=8.5, fontweight="bold", color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9)
    ax.set_ylabel("EBITDA ($B)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 18.8)
    ax.set_title("Figure 8 — GAAP EBITDA vs. Consolidated Adjusted EBITDA (FY2022A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    f8 = save_fig(fig, "chart_08_gaap_vs_adjusted_ebitda.png", "FY2023–FY2025 10-Ks, Q4 22–25 & Q3 26 8-Ks, Income Statement tab [ASSUMPTION].")
    chart_log.append((f8.name, "Profitability / Accounting", "GAAP EBITDA vs. Consolidated Adjusted EBITDA & NPNS Convergence", "10-K/8-K & Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 09: Margin Trajectory (Adj EBITDA Margin & Normalized EBIT Margin)
    # -------------------------------------------------------------------------
    adj_m = [v*100 for v in row_vals(ws_is, 41)]
    core_rev = [ws_is.cell(5, c).value - ws_rev.cell(20, c).value for c in ann_cols]
    norm_ebit = row_vals(ws_is, 42)
    norm_m = [norm_ebit[i]/core_rev[i]*100 for i in range(len(ann_cols))]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, adj_m, color=NAVY, marker="o", lw=2.4, label="Consolidated Adjusted EBITDA Margin (% Core Rev)")
    ax.plot(x, norm_m, color=TEAL, marker="s", lw=2.2, ls="--", label="Normalized Operating Margin (ex-MtM, SBC Expensed)")
    for i in range(len(x)):
        ax.text(x[i], adj_m[i] + 1.0, f"{adj_m[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax.text(x[i], norm_m[i] - 2.3, f"{norm_m[i]:.1f}%", ha="center", fontsize=8.0, color=TEAL)
    ax.axvline(3.5, color="#404040", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9)
    ax.set_ylabel("Margin (% of Core Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(20, 50)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 9 — Adjusted EBITDA Margin & Normalized Operating Margin (FY2022A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    f9 = save_fig(fig, "chart_09_ebitda_and_operating_margins.png", "Income Statement tab (ex-non-cash derivative MtM; SBC remains expensed in Normalized EBIT) [ASSUMPTION].")
    chart_log.append((f9.name, "Financial Analysis", "Adjusted EBITDA & Normalized Operating Margin Trajectory", "Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 10: Net Income to Cheniere & GAAP Diluted EPS
    # -------------------------------------------------------------------------
    ni_lng = [v/1000 for v in row_vals(ws_is, 28)]
    eps_d = row_vals(ws_is, 33)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    bars = ax1.bar(x, ni_lng, 0.55, color=[NAVY if i < 4 else BLUE for i in range(len(x))], alpha=0.88, label="Net Income Attributable to Cheniere ($B)")
    ax1.axvline(3.5, color="#404040", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontsize=9)
    ax1.set_ylabel("GAAP Net Income to Cheniere ($B)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 11.5)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, eps_d, color=ORANGE, marker="D", lw=2.2, label="GAAP Diluted EPS ($/sh, RHS)")
    for i, ev in enumerate(eps_d):
        ax2.text(x[i], ev + 1.4, f"${ev:.2f}", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("GAAP Diluted EPS ($/share)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 48)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 10 — GAAP Net Income Attributable to Cheniere & Diluted EPS (FY2022A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    f10 = save_fig(fig, "chart_10_net_income_and_diluted_eps.png", "FY2023–FY2025 10-Ks, Q3 2026 10-Q, Income Statement tab [ASSUMPTION]. FY23A/FY25A lifted by IPM gains; FY26E depressed by 1H26 MtM.")
    chart_log.append((f10.name, "Financial Analysis", "GAAP Net Income Attributable to Cheniere & Diluted EPS", "Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 11: CFO, Maintenance vs Growth CapEx & Consolidated FCF Harvest
    # -------------------------------------------------------------------------
    cfo = np.array(row_vals(ws_cf, 13)) / 1000
    m_cap = np.abs(np.array(row_vals(ws_cf, 16))) / 1000
    g_cap = np.abs(np.array(row_vals(ws_cf, 17))) / 1000
    fcf = np.array(row_vals(ws_cf, 35)) / 1000
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    w = 0.34
    ax.bar(x - w/2, cfo, w, color=NAVY, label="Cash Flow from Operations (CFO)")
    ax.bar(x + w/2, m_cap, w, color=GREY, label="Maintenance CapEx")
    ax.bar(x + w/2, g_cap, w, bottom=m_cap, color=ORANGE, label="Growth / Expansion CapEx")
    ax.plot(x, fcf, color=GREEN, marker="o", lw=2.4, label="Consolidated Free Cash Flow (CFO - CapEx)")
    for i, fv in enumerate(fcf):
        ax.text(x[i], fv + 0.35, f"${fv:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
    ax.axvline(3.5, color="#404040", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9)
    ax.set_ylabel("USD Billions ($B)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 12.0)
    ax.set_title("Figure 11 — Operating Cash Flow, CapEx Breakdown & FCF Harvest (FY2022A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    f11 = save_fig(fig, "chart_11_cfo_capex_and_fcf_harvest.png", "FY2023–FY2025 10-Ks, Q3 2026 10-Q, Cash Flow Statement tab [ASSUMPTION].")
    chart_log.append((f11.name, "Cash Flow & CapEx", "Operating Cash Flow, Maintenance vs. Growth CapEx & FCF Harvest", "Cash Flow Statement"))

    # -------------------------------------------------------------------------
    # CHART 12: Capital Allocation (Buybacks, Dividends, NCI Dist.) & Share Count
    # -------------------------------------------------------------------------
    buyb = np.abs(np.array(row_vals(ws_cf, 25))) / 1000
    divs = np.abs(np.array(row_vals(ws_cf, 26))) / 1000
    nci_d = np.abs(np.array(row_vals(ws_cf, 24))) / 1000
    dil_sh = row_vals(ws_is, 32)
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x, buyb, 0.56, color=NAVY, label="Common Share Repurchases ($B)")
    ax1.bar(x, divs, 0.56, bottom=buyb, color=TEAL, label="Common Stock Dividends ($B)")
    ax1.bar(x, nci_d, 0.56, bottom=buyb+divs, color=LT_GREY, label="Distributions to CQP NCI ($B)")
    ax1.axvline(3.5, color="#404040", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontsize=9)
    ax1.set_ylabel("Capital Returned ($B)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 5.2)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=RED, marker="o", lw=2.2, label="Avg Diluted Shares (M, RHS)")
    for i, sv in enumerate(dil_sh):
        ax2.text(x[i], sv + 4.0, f"{sv:.0f}M", ha="center", fontsize=8.5, fontweight="bold", color=RED)
    ax2.set_ylabel("Weighted Avg Diluted Shares (M)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(150, 280)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 12 — Shareholder Capital Return & Share Count Shrinkage (FY2022A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8.2)
    f12 = save_fig(fig, "chart_12_capital_allocation_shareholder_returns.png", "FY2023–FY2025 10-Ks, Q3 2026 10-Q ($10B 2026–2030 buyback auth.), Cash Flow Statement [ASSUMPTION].")
    chart_log.append((f12.name, "Capital Allocation", "Share Repurchases, Dividends, NCI Distributions & Share Shrinkage", "Cash Flow & Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 13: Debt Maturity Ladder (Q3 2026 + Nov 2026 Notes) & Net Leverage
    # -------------------------------------------------------------------------
    # Exact principal maturities from Q3 2026 10-Q Note 10 + Nov 2026 $1.2B due 2037
    mat_yrs = ["2027", "2028", "2029", "2030", "2031", "2032", "2033", "2034", "2035", "2036", "2037+", "2056"]
    mat_vals = [1.20, 2.85, 2.63, 2.00, 1.50, 1.20, 1.40, 2.70, 1.00, 2.00, 5.36, 1.50]  # Incl. SPL 2037 ($1.62B), CCH 2039 ($2.54B), CEI Nov '26 2037 ($1.20B), 2056 ($1.50B)
    net_lev = row_vals(ws_bs, 49)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5), gridspec_kw={"width_ratios": [1.35, 1]})
    xm = np.arange(len(mat_yrs))
    ax1.bar(xm, mat_vals, 0.62, color=NAVY, alpha=0.9)
    for i, mv in enumerate(mat_vals):
        ax1.text(xm[i], mv + 0.12, f"${mv:.1f}B", ha="center", fontsize=7.5, fontweight="bold")
    ax1.set_xticks(xm)
    ax1.set_xticklabels(mat_yrs, rotation=35, ha="right", fontsize=8)
    ax1.set_ylabel("Principal Maturing ($B)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 6.4)
    ax1.set_title("Debt Maturity Ladder (Pro Forma Nov 2026)", fontsize=10.5, fontweight="bold")
    style_axes(ax1)

    ax2.plot(x, net_lev, color=TEAL, marker="o", lw=2.2, label="Net Debt / Adj. EBITDA (x)")
    ax2.axhline(3.0, color=RED, ls="--", lw=1.1, label="IG Comfort Ceiling (3.0x)")
    for i, lv in enumerate(net_lev):
        if i % 2 == 0 or i == len(net_lev)-1:
            ax2.text(x[i], lv + 0.12, f"{lv:.2f}x", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax2.set_xticks(x)
    ax2.set_xticklabels([l.replace("FY20", "'") for l in ann_labels], fontsize=8)
    ax2.set_ylabel("Consolidated Net Leverage (x)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(1.2, 3.8)
    ax2.set_title("Net Debt / Consolidated Adj. EBITDA", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper right", frameon=False, fontsize=8)
    style_axes(ax2)
    fig.suptitle("Figure 13 — Investment-Grade Debt Maturity Profile & Deleveraging Trajectory", fontsize=12, fontweight="bold", y=1.01)
    f13 = save_fig(fig, "chart_13_debt_maturity_and_leverage.png", "Q3 2026 10-Q Note 10, Nov 2026 8-K ($1.2B 5.800% due 2037), Balance Sheet tab [ASSUMPTION].")
    chart_log.append((f13.name, "Balance Sheet & Credit", "Debt Maturity Ladder & Net Leverage Trajectory", "Q3 2026 10-Q & Balance Sheet"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (EBITDA & 5Y FCF)
    # -------------------------------------------------------------------------
    # Exact verified outputs from Case 1, Case 2, Case 3 audit runs
    s_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xs5 = np.arange(5)
    eb_bear = [8.450, 7.019, 6.735, 7.340, 7.703]
    eb_base = [8.985, 8.296, 8.266, 9.077, 9.712]
    eb_bull = [9.385, 9.401, 9.706, 10.753, 11.823]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6), gridspec_kw={"width_ratios": [1.3, 1]})
    ax1.plot(xs5, eb_bull, color=GREEN, marker="^", lw=2.2, label="Bull Case ($448.18)")
    ax1.plot(xs5, eb_base, color=NAVY, marker="o", lw=2.5, label="Base Case ($320.60 -> PT $321)")
    ax1.plot(xs5, eb_bear, color=RED, marker="v", lw=2.2, label="Bear Case ($186.50)")
    ax1.fill_between(xs5, eb_bear, eb_bull, color=PALE_BLUE, alpha=0.25)
    ax1.set_xticks(xs5)
    ax1.set_xticklabels(s_yrs, fontsize=9)
    ax1.set_ylabel("Consolidated Adj. EBITDA ($B)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(5.5, 13.0)
    ax1.set_title("Consolidated Adjusted EBITDA Trajectory", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)
    style_axes(ax1)

    cum_fcf = [16.19, 23.42, 28.87]
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    b_sc = ax2.bar(np.arange(3), cum_fcf, 0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    for i, b in enumerate(b_sc):
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 0.6, f"${cum_fcf[i]:.1f}B", ha="center", fontsize=9.5, fontweight="bold")
    ax2.set_xticks(np.arange(3))
    ax2.set_xticklabels(sc_names, fontsize=8.5)
    ax2.set_ylabel("5-Year Cumulative Consol. FCF ($B)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 34)
    ax2.set_title("FY26E–FY30E Cumulative FCF", fontsize=10.5, fontweight="bold")
    style_axes(ax2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Comparison (FY2026E–FY2030E)", fontsize=12, fontweight="bold", y=1.01)
    f14 = save_fig(fig, "chart_14_scenario_ebitda_and_fcf_comparison.png", "Scenarios & Valuation Summary tabs (Cases 1, 2, and 3 audited runs) [ASSUMPTION].")
    chart_log.append((f14.name, "Scenario Analysis", "Bear / Base / Bull Adjusted EBITDA & Cumulative FCF", "Scenarios Tab"))

    # -------------------------------------------------------------------------
    # CHART 15: Global LNG Demand Growth (TAM) & Cheniere Capacity Share
    # -------------------------------------------------------------------------
    tam_yrs = ["2020", "2022", "2024", "2026E", "2028E", "2030E", "2035E", "2040E"]
    global_lng = [360, 397, 407, 425, 485, 540, 610, 660]  # Shell LNG Outlook / IEA consensus trajectory
    lng_cap = [36.0, 45.0, 46.5, 56.0, 58.5, 63.0, 75.0, 85.0]  # Cheniere operating/phased brownfield trajectory [ASSUMPTION]
    xt = np.arange(len(tam_yrs))
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.bar(xt, global_lng, 0.56, color=PALE_BLUE, edgecolor=BLUE, label="Global LNG Demand (mtpa, Shell/IEA Consensus)")
    ax1.bar(xt, lng_cap, 0.56, color=NAVY, label="Cheniere Liquefaction Capacity (mtpa)")
    for i in range(len(xt)):
        ax1.text(xt[i], global_lng[i] + 12, f"{global_lng[i]}", ha="center", fontsize=8.5, color=BLUE, fontweight="bold")
        ax1.text(xt[i], lng_cap[i]/2, f"{lng_cap[i]:.0f}", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
    ax1.set_xticks(xt)
    ax1.set_xticklabels(tam_yrs, fontsize=9)
    ax1.set_ylabel("LNG Capacity / Demand (mtpa)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 760)
    ax1.set_title("Figure 15 — Global LNG Market Growth (TAM) & Cheniere Supply Footprint (2020–2040E)", fontsize=12, fontweight="bold", pad=12)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax1)
    f15 = save_fig(fig, "chart_15_global_lng_market_supply_demand.png", "Shell LNG Outlook / IGU industry benchmarks; Cheniere capacity per 10-K/Q3 26 8-K & analyst phasing [ASSUMPTION].")
    chart_log.append((f15.name, "Industry & TAM", "Global LNG Demand Trajectory & Cheniere Capacity Share", "Shell LNG Outlook & Q3 26 8-K"))

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth g)
    # -------------------------------------------------------------------------
    wacc_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(62, 67)]
    g_vals = [float(ws_dcf.cell(61, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(62, 67)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
        annot_kws={"size": 10, "weight": "bold"}, ax=ax
    )
    # Highlight center cell (Base WACC 7.91% / Base g 2.50%)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.8))
    ax.set_xlabel("Perpetual Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 16 — Live 5×5 DCF Sensitivity Heatmap ($/share; Center = $329.91 Base DCF)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    f28 = save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF tab 5×5 live SUMPRODUCT matrix (EOY t=5.0, Market-Value CQP NCI $14.9B; Current Price $305.04 center color).")
    chart_log.append((f28.name, "Core Priority / DCF Valuation", "5×5 DCF Sensitivity Heatmap (WACC × Terminal Growth g)", "DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C40"].value) / 1000
    pv_tv = float(ws_dcf["C46"].value) / 1000
    ev_dcf = float(ws_dcf["C47"].value) / 1000
    debt_b = -float(ws_dcf["C12"].value) / 1000
    nci_b = -float(ws_dcf["C14"].value) / 1000
    cash_b = float(ws_dcf["C15"].value) / 1000
    eq_dcf = float(ws_dcf["C54"].value) / 1000

    wf_labels = ["PV of Explicit\n5Y UFCFs", "PV of Terminal\nValue (81.5%)", "Implied Consol.\nEnterprise Value", "Less: Consol.\nGross Debt", "Less: CQP Mkt\nNCI (51.4%)", "Plus: Unrest.\nCash", "Implied LNG\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_dcf, debt_b, nci_b, cash_b, eq_dcf]
    wf_bots = [0, pv_ufcf, 0, ev_dcf + debt_b, ev_dcf + debt_b + nci_b, ev_dcf + debt_b + nci_b, 0]
    wf_heights = [pv_ufcf, pv_tv, ev_dcf, abs(debt_b), abs(nci_b), cash_b, eq_dcf]
    wf_cols = [BLUE, LT_BLUE, NAVY, RED, ORANGE, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.5, 4.9))
    xw = np.arange(len(wf_labels))
    for i in range(len(wf_labels)):
        ax.bar(xw[i], wf_heights[i], bottom=wf_bots[i], width=0.58, color=wf_cols[i], edgecolor="#333333", lw=0.6)
        top = wf_bots[i] + wf_heights[i]
        sign = "-" if wf_vals[i] < 0 else ("+" if i == 5 else "")
        lbl = f"{sign}${abs(wf_vals[i]):.1f}B"
        if i == 6:
            lbl += f"\n(${dcf_perp_px:.2f}/sh)"
        ax.text(xw[i], top + 1.8, lbl, ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_labels, fontsize=8.2)
    ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 122)
    ax.set_title("Figure 17 — Consolidated DCF Enterprise-to-Equity Value Bridge ($B)", fontsize=12, fontweight="bold", pad=12)
    style_axes(ax)
    f29 = save_fig(fig, "chart_29_dcf_enterprise_to_equity_bridge.png", "DCF tab Base Case (WACC 7.91%, g 2.50%, EOY t=5.0, Market-Value CQP NCI $14.9B, 204.8M diluted shares).")
    chart_log.append((f29.name, "DCF Valuation", "DCF Enterprise-to-Equity Value Waterfall Bridge", "DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 30: CQP NCI Treatment Impact & Proportionate SOTP Cross-Check
    # -------------------------------------------------------------------------
    sotp_parts = ["CQP 48.6% LP\n($59.90/unit)", "CQP 2% GP\n& IDRs (12x)", "100% CCL\n(12.0x Norm.)", "CMI Mktg.\n(8.0x Norm.)", "Less: Non-CQP\nNet Debt", "SOTP Implied\nValue / Share"]
    sotp_sh = [float(ws_val.cell(r, 4).value) for r in [30, 31, 32, 33, 35, 37]]
    sotp_bots = [0, sotp_sh[0], sotp_sh[0]+sotp_sh[1], sum(sotp_sh[:3]), sum(sotp_sh[:4])+sotp_sh[4], 0]
    sotp_h = [abs(v) for v in sotp_sh]
    sotp_cols = [BLUE, LT_BLUE, NAVY, TEAL, RED, GREEN]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7), gridspec_kw={"width_ratios": [1.5, 1]})
    xsotp = np.arange(len(sotp_parts))
    for i in range(len(sotp_parts)):
        ax1.bar(xsotp[i], sotp_h[i], bottom=sotp_bots[i], width=0.58, color=sotp_cols[i], edgecolor="#333333", lw=0.6)
        top = sotp_bots[i] + sotp_h[i]
        sign = "-" if sotp_sh[i] < 0 else ""
        ax1.text(xsotp[i], top + 6, f"{sign}${abs(sotp_sh[i]):.0f}", ha="center", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(xsotp)
    ax1.set_xticklabels(sotp_parts, fontsize=7.8)
    ax1.set_ylabel("Implied Value per LNG Share ($)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 415)
    ax1.set_title("Proportionate SOTP Bridge ($325.04/sh)", fontsize=10.5, fontweight="bold")
    style_axes(ax1)

    nci_labels = ["GAAP Book NCI\n(Q3 2026 BS)", "Market-Value NCI\n(51.4% CQP Units)"]
    nci_vals = [5.415, 14.903]
    b_n = ax2.bar(np.arange(2), nci_vals, 0.50, color=[LT_GREY, ORANGE], edgecolor="#333333", lw=0.6)
    for i, b in enumerate(b_n):
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 0.4, f"${nci_vals[i]:.2f}B\n(${nci_vals[i]*1000/204.804:.1f}/sh)", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(np.arange(2))
    ax2.set_xticklabels(nci_labels, fontsize=8.5)
    ax2.set_ylabel("CQP NCI Deduction ($B)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 18.5)
    ax2.set_title("+$9.49B (+$46.3/sh) NCI Gap", fontsize=10.5, fontweight="bold")
    style_axes(ax2)
    fig.suptitle("Figure 18 — CQP Non-Controlling Interest Rigor & Proportionate SOTP Cross-Check", fontsize=12, fontweight="bold", y=1.01)
    f30 = save_fig(fig, "chart_30_cqp_nci_and_sotp_bridge.png", "Valuation Summary tab, Q3 2026 10-Q ($5.42B Book NCI), NYSE: CQP $59.90 close 2026-11-27.")
    chart_log.append((f30.name, "NCI & SOTP Structural Analysis", "CQP Market vs. Book NCI & Proportionate SOTP Per-Share Build", "Valuation Summary Tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Trading Multiples Benchmark (EV / LTM EBITDA & Margins)
    # -------------------------------------------------------------------------
    p_names, p_mult, p_marg = [], [], []
    for r in range(6, 14):
        nm = ws_c.cell(r, 1).value.split("(")[-1].replace(")", "")
        p_names.append(nm)
        p_mult.append(float(ws_c.cell(r, 14).value))
        p_marg.append(float(ws_c.cell(r, 12).value) * 100)
    # Add Subject LNG
    p_names.append("LNG (Subj.)")
    p_mult.append(float(ws_c.cell(21, 14).value))
    p_marg.append(float(ws_c.cell(21, 12).value) * 100)
    med_mult = float(ws_c.cell(17, 14).value)

    order = np.argsort(p_mult)
    p_names = [p_names[i] for i in order]
    p_mult = [p_mult[i] for i in order]
    p_marg = [p_marg[i] for i in order]
    bar_c = [ORANGE if n == "LNG (Subj.)" else (TEAL if n in ("CQP", "VG") else NAVY) for n in p_names]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    xp = np.arange(len(p_names))
    bars = ax.bar(xp, p_mult, 0.58, color=bar_c, alpha=0.92)
    ax.axhline(med_mult, color=RED, ls="--", lw=1.6, label=f"8-Peer Median EV/EBITDA: {med_mult:.1f}x")
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.25, f"{p_mult[i]:.1f}x\n({p_marg[i]:.0f}% mgn)", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax.set_xticks(xp)
    ax.set_xticklabels(p_names, fontsize=9, fontweight="bold")
    ax.set_ylabel("Enterprise Value / LTM EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 18.0)
    ax.set_title("Figure 19 — US LNG & Gas Midstream Peer EV / LTM EBITDA Comparison (2026-11-27)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    style_axes(ax)
    f31 = save_fig(fig, "chart_31_peer_comps_ev_ebitda_benchmark.png", "Comparable Companies tab; SEC 10-K/10-Q LTM EBITDA & Yahoo Finance prices as of 2026-11-27. Orange=Subject LNG; Teal=Pure-Play US LNG peers.")
    chart_log.append((f31.name, "Comparable Companies", "Peer EV / LTM EBITDA & Margin Benchmark", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range",
        "Bear / Base / Bull Blended",
        "Proportionate SOTP (Cross-Check)",
        "DCF Exit Multiple (11.5x, Cross-Check)",
        "Trading Comps (FY27E EBITDA, 40%)",
        "DCF Perpetuity Growth (EOY, 60%)",
    ]
    ff_lows = [186.20, 186.50, float(ws_val["B24"].value), float(ws_val["B23"].value), float(ws_val["B22"].value), float(ws_val["B21"].value)]
    ff_bases = [cur_px, 320.60, float(ws_val["C24"].value), float(ws_val["C23"].value), float(ws_val["C22"].value), float(ws_val["C21"].value)]
    ff_highs = [330.73, 448.18, float(ws_val["D24"].value), float(ws_val["D23"].value), float(ws_val["D22"].value), float(ws_val["D21"].value)]
    ff_cols = [LT_GREY, PALE_BLUE, TEAL, GREY, BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    y_pos = np.arange(len(ff_methods))
    for i in range(len(ff_methods)):
        ax.barh(i, ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_cols[i], edgecolor="#333333", lw=0.6, alpha=0.90)
        ax.plot(ff_bases[i], i, marker="D", color="white", markeredgecolor="black", ms=6.5, zorder=5)
        ax.text(ff_lows[i] - 5, i, f"${ff_lows[i]:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(ff_highs[i] + 5, i, f"${ff_highs[i]:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(cur_px, color=RED, ls="--", lw=1.9, label=f"Current Price (2026-11-27): ${cur_px:.2f}")
    ax.axvline(tgt_px, color=GREEN, ls="-", lw=2.1, label=f"12M Price Target (HOLD): ${tgt_px:.2f} (+{(tgt_px/cur_px-1)*100:.1f}%)")
    ax.set_xlim(140, 495)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_methods, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Implied Equity Value per Share ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 — Cheniere Energy (NYSE: LNG) Valuation Football Field ($/share)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    f32 = save_fig(fig, "chart_32_valuation_football_field.png", "Valuation Summary tab; DCF (60%) + Comps (40%) = $320.60 -> $321.00 PT. Diamonds denote Base Case midpoint.")
    chart_log.append((f32.name, "Core Priority / Valuation Summary", "Valuation Football Field ($/share)", "Valuation Summary Tab"))

    # Verify every PNG opens cleanly & log chart_index.txt
    idx_lines = [
        "CHENIERE ENERGY, INC. (NYSE: LNG) — CHART INDEX (300 DPI PNG)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 96,
        f"Total Charts Generated: {len(chart_log)}",
        "",
    ]
    for num, (fname, sec, title, src) in enumerate(chart_log, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024
        idx_lines.append(f"{num:02d}. {fname} | {w_px}x{h_px}px ({kb:.0f} KB) | Section: {sec} | {title} | Source: {src}")

    idx_lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- SaaS / Consumer Unit Economics (ARR, Cohort Retention, CAC/LTV, R&D Intensity, S&M Efficiency): Not applicable to LNG liquefaction infrastructure.",
        "- Precedent M&A Transactions Valuation Bar: Omitted as primary valuation lens because no comparable $100B+ pure-play U.S. LNG export corporate buyout exists and M&A is not an active thesis catalyst.",
        "- Wall Street Consensus Target Distribution: Omitted because live third-party sell-side consensus distribution feed is not connected; valuation is strictly primary-filing and model-driven.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(chart_log)} 300 DPI charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
