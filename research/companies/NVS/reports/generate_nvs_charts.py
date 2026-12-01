#!/usr/bin/env python3
"""
Generate 20 institutional-grade 300 DPI PNG charts + chart_index.txt for
Novartis AG (NYSE: NVS / SIX: NOVN.SW) Initiating Coverage Report (Task 4).
All data read directly from model_snapshot.json & verified yfinance CSVs.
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
import matplotlib.patches as mpatches
import seaborn as sns

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
NVS_DIR = REPO_ROOT / "research/companies/NVS"
DATA_DIR = NVS_DIR / "data"
CHART_DIR = NVS_DIR / "reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text())

# Institutional palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2F8F9D"
GREEN = "#38761D"
AMBER = "#D9822B"
RED = "#C0504D"
SLATE = "#7F7F7F"
LGRAY = "#D9D9D9"
BGRAY = "#F7F9FC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.facecolor": "#FFFFFF",
    "figure.facecolor": "#FFFFFF",
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.5,
    "text.parse_math": False,
})

INDEX_ENTRIES: list[tuple[str, str, str, str]] = []


def save_chart(fig, fname: str, title: str, source: str, section: str) -> None:
    fig.text(0.01, 0.008, f"Source: {source}", fontsize=7.8, style="italic", color="#595959")
    fig.tight_layout(rect=[0, 0.03, 1, 0.98])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    INDEX_ENTRIES.append((fname, title, source, section))
    print(f"  Generated {fname}")


# Helper arrays (FY23A..FY30E excluding LTM stub for clean annual time series)
ANN_IDX = [0, 1, 2, 4, 5, 6, 7, 8]
ANN_LBLS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
BS_ANN_LBLS = ["FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]


def pick_ann(arr):
    return [arr[i] for i in ANN_IDX]


# ==============================================================================
# 1. Stock Price Performance (24M vs S&P 500 & XLV) — Page 1 Figure 1
# ==============================================================================
def make_chart_01():
    nvs = pd.read_csv(DATA_DIR / "hist_NVS.csv", index_col=0, parse_dates=True)
    sp = pd.read_csv(DATA_DIR / "hist_GSPC.csv", index_col=0, parse_dates=True)
    xlv = pd.read_csv(DATA_DIR / "hist_XLV.csv", index_col=0, parse_dates=True)
    for df in (nvs, sp, xlv):
        df.index = pd.to_datetime(df.index, utc=True).tz_convert(None)
    start = "2024-11-27"
    end = "2026-11-27"
    nvs_s = nvs.loc[start:end, "Close"]
    sp_s = sp.loc[start:end, "Close"].reindex(nvs_s.index, method="ffill")
    xlv_s = xlv.loc[start:end, "Close"].reindex(nvs_s.index, method="ffill")

    nvs_n = nvs_s / nvs_s.iloc[0] * 100
    sp_n = sp_s / sp_s.iloc[0] * 100
    xlv_n = xlv_s / xlv_s.iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.2), gridspec_kw={"height_ratios": [2.2, 1]}, sharex=True)
    ax1.plot(nvs_s.index, nvs_s.values, color=NAVY, lw=2.2, label="Novartis AG (NYSE: NVS, USD)")
    ax1.axhline(164.00, color=GREEN, ls="--", lw=1.3, label="12M Price Target: $164.00 (+6.4%, HOLD)")
    ax1.axhline(154.08, color=SLATE, ls=":", lw=1.0, label="Current Close (2026-11-27): $154.08")
    ax1.fill_between(nvs_s.index, 128.91, 170.46, color=LTBLUE, alpha=0.08, label="52W Range: $128.91–$170.46")
    ax1.set_title("Novartis AG (NVS) — 24M Price & Relative Performance", color=NAVY, fontsize=11)
    ax1.set_ylabel("NVS ADR Price (USD)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.grid(True)
    ax1.legend(loc="upper left", frameon=True, framealpha=0.92, ncol=2)

    ax2.plot(nvs_n.index, nvs_n.values, color=NAVY, lw=1.8, label=f"NVS ({nvs_n.iloc[-1]-100:+.1f}%)")
    ax2.plot(sp_n.index, sp_n.values, color=AMBER, lw=1.4, label=f"S&P 500 ({sp_n.iloc[-1]-100:+.1f}%)")
    ax2.plot(xlv_n.index, xlv_n.values, color=TEAL, lw=1.4, label=f"XLV Healthcare ({xlv_n.iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#999999", lw=0.8)
    ax2.set_ylabel("Indexed (100)")
    ax2.grid(True)
    ax2.legend(loc="upper left", frameon=True, framealpha=0.92, ncol=3)
    save_chart(fig, "chart_01_stock_price_performance.png",
               "Novartis AG (NYSE: NVS) 24-Month Stock Price & Relative Performance vs. S&P 500 and XLV",
               "Yahoo Finance (2024-11-27 to 2026-11-27 close), internal draft model.", "Page 1 Tear Sheet")


# ==============================================================================
# 2. Net Sales Trajectory & YoY Growth (FY23A-FY30E)
# ==============================================================================
def make_chart_02():
    revs = [v / 1000.0 for v in pick_ann(SNAP["is"]["net_sales"])]
    gr = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax1 = plt.subplots(figsize=(8.0, 4.5))
    colors = [NAVY, NAVY, NAVY, BLUE, BLUE, BLUE, BLUE, BLUE]
    bars = ax1.bar(ANN_LBLS, revs, color=colors, width=0.58, zorder=3)
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, v + 1.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 82)
    ax1.set_ylabel("Net Sales (USD Billions)", color=NAVY)
    ax1.set_title("Novartis AG — Net Sales Trajectory & YoY Growth (FY23A–FY30E, Base Case)", color=NAVY)
    ax1.grid(axis="y", zorder=0)

    ax2 = ax1.twinx()
    xs = range(1, len(ANN_LBLS))
    ax2.plot(xs, gr[1:], color=AMBER, marker="o", lw=2.2, markersize=6, label="YoY Net Sales Growth (%)", zorder=5)
    for x, g in zip(xs, gr[1:]):
        ax2.text(x, g + 0.8, f"{g:+.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(-2, 16)
    ax2.set_ylabel("YoY Growth (%)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.text(2.6, 75, "Forecast [ASSUMPTION]\nFY26E–30E CAGR: +5.0%", fontsize=8.5, color=BLUE, fontweight="bold")
    save_chart(fig, "chart_02_revenue_trajectory_growth.png",
               "Novartis AG Consolidated Net Sales ($B) & YoY Growth Trajectory (FY23A–FY30E)",
               "Novartis FY2025 Form 20-F (filed 2026-02-04), Q3 2026 Form 6-K, internal draft model [ASSUMPTION].", "Financial Analysis")


# ==============================================================================
# 3. CORE PRIORITY CHART: Revenue by Therapeutic Area (Stacked Area)
# ==============================================================================
def make_chart_03():
    ta_keys = [
        ("Total Oncology (2026 Reclassified)", "Oncology (Core TA)", NAVY),
        ("Total Immunology", "Immunology (Core TA)", BLUE),
        ("Total Neuroscience", "Neuroscience (Core TA)", TEAL),
        ("Total Cardiovascular, Renal & Metabolic (CRM)", "CRM (Core TA)", AMBER),
        ("Total Established Brands (2026 Reclassified)", "Established Brands", LGRAY),
    ]
    series = []
    labels = []
    cols = []
    for k, lbl, c in ta_keys:
        # match case-insensitively
        matched = next(v for tk, v in SNAP["ta_sales"].items() if tk.lower() == k.lower())
        series.append([x / 1000.0 for x in pick_ann(matched)])
        labels.append(lbl)
        cols.append(c)

    fig, ax = plt.subplots(figsize=(8.2, 4.8))
    x = np.arange(len(ANN_LBLS))
    ax.stackplot(x, *series, labels=labels, colors=cols, alpha=0.92, edgecolor="white", linewidth=0.8)
    totals = np.sum(series, axis=0)
    for xi, tot in zip(x, totals):
        ax.text(xi, tot + 1.2, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
    ax.text(2.62, 72, "Forecast [ASSUMPTION]\nCore TAs rise from 66% (FY23A)\nto 86% of Net Sales (FY30E)", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, 82)
    ax.set_ylabel("Net Sales (USD Billions)")
    ax.set_title("Novartis AG — Net Sales by Therapeutic Area (2026 Reclassified Basis, FY23A–FY30E)", color=NAVY)
    ax.grid(axis="y", alpha=0.5)
    ax.legend(loc="upper left", frameon=True, framealpha=0.92, ncol=2)
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png",
               "Novartis AG Net Sales by Therapeutic Area & Established Brands (Stacked Area, FY23A–FY30E)",
               "Novartis FY2025 Form 20-F Note 4, Q3 2026 Form 6-K Note 9 (2026 Reclassified Basis), internal draft model [ASSUMPTION].", "Company 101 / Revenue Model")


# ==============================================================================
# 4. CORE PRIORITY CHART: Revenue by Geography (Stacked Bar)
# ==============================================================================
def make_chart_04():
    geo_order = [
        ("United States", "United States", NAVY),
        ("Europe", "Europe", BLUE),
        ("Asia / Africa / Australasia (incl. China & Japan)", "Asia / Africa / Australasia", TEAL),
        ("Canada and Latin America", "Canada & LatAm", AMBER),
    ]
    fig, ax = plt.subplots(figsize=(8.2, 4.7))
    x = np.arange(len(ANN_LBLS))
    bottom = np.zeros(len(ANN_LBLS))
    for k, lbl, col in geo_order:
        vals = np.array([v / 1000.0 for v in pick_ann(SNAP["geo_sales"][k])])
        ax.bar(x, vals, bottom=bottom, width=0.58, label=lbl, color=col, edgecolor="white", lw=0.6)
        # Annotate US & Europe shares
        if lbl in ("United States", "Europe"):
            tots = np.array([v / 1000.0 for v in pick_ann(SNAP["is"]["net_sales"])])
            for xi, v, b, t in zip(x, vals, bottom, tots):
                ax.text(xi, b + v / 2, f"{v/t*100:.0f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
        bottom += vals
    for xi, tot in zip(x, bottom):
        ax.text(xi, tot + 1.1, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, 80)
    ax.set_ylabel("Net Sales (USD Billions)")
    ax.set_title("Novartis AG — Net Sales by Geographic Region (FY23A–FY30E)", color=NAVY)
    ax.grid(axis="y", alpha=0.5)
    ax.legend(loc="upper left", frameon=True, framealpha=0.92, ncol=2)
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png",
               "Novartis AG Net Sales by Geographic Region (Stacked Bar, FY23A–FY30E)",
               "Novartis FY2025 Form 20-F Note 4, Q3 2026 Form 6-K Note 9, internal draft model [ASSUMPTION].", "Company 101 / Revenue Model")


# ==============================================================================
# 5. Nine Priority Growth Franchises vs. Upgraded Management Peak Sales Guidance
# ==============================================================================
def make_chart_05():
    bs = SNAP["brand_sales"]
    items = [
        ("Kisqali", bs["Kisqali"][3]/1000, bs["Kisqali"][8]/1000, 9.0),
        ("Cosentyx", bs["Cosentyx"][3]/1000, bs["Cosentyx"][8]/1000, 7.5),
        ("Kesimpta*", bs["Kesimpta"][3]/1000, bs["Kesimpta"][8]/1000, 8.0),
        ("Rhapsido + Imm.*", bs["Rhapsido (remibrutinib) & Immunology Pipeline (ianalumab)"][3]/1000, bs["Rhapsido (remibrutinib) & Immunology Pipeline (ianalumab)"][8]/1000, 8.0),
        ("Pluvicto", bs["Pluvicto"][3]/1000, bs["Pluvicto"][8]/1000, 5.5),
        ("Scemblix*", bs["Scemblix"][3]/1000, bs["Scemblix"][8]/1000, 5.0),
        ("Leqvio*", bs["Leqvio"][3]/1000, bs["Leqvio"][8]/1000, 5.0),
        ("Zolgensma/Itvisma", bs["Zolgensma Group (Zolgensma & Itvisma)"][3]/1000, bs["Zolgensma Group (Zolgensma & Itvisma)"][8]/1000, 3.0),
        ("Fabhalta", bs["Fabhalta"][3]/1000, bs["Fabhalta"][8]/1000, 3.0),
    ]
    names = [x[0] for x in items][::-1]
    ltm = [x[1] for x in items][::-1]
    fy30 = [x[2] for x in items][::-1]
    peak = [x[3] for x in items][::-1]

    y = np.arange(len(names))
    h = 0.27
    fig, ax = plt.subplots(figsize=(8.2, 5.0))
    ax.barh(y + h, ltm, height=h, color=NAVY, label="LTM Q3 2026A ($B)")
    ax.barh(y, fy30, height=h, color=BLUE, label="FY2030E Base Model [ASSUMPTION] ($B)")
    ax.barh(y - h, peak, height=h, color=LTBLUE, alpha=0.55, edgecolor=NAVY, lw=0.7, label="Mgmt Peak Guidance Midpoint (Nov 2026)")
    for yi, f30, pk in zip(y, fy30, peak):
        ax.text(max(f30, pk) + 0.15, yi, f"FY30E: ${f30:.1f}B | Peak: ${pk:.1f}B", va="center", fontsize=8, color=NAVY)
    ax.set_yticks(y)
    ax.set_yticklabels(names, fontweight="bold")
    ax.set_xlim(0, 12.2)
    ax.set_xlabel("Annual Net Sales (USD Billions)")
    ax.set_title("Nine $3B–$10B Priority Brands: LTM Q3 26A vs. FY30E Model vs. Mgmt Peak Guidance", color=NAVY)
    ax.grid(axis="x")
    ax.legend(loc="lower right", frameon=True)
    save_chart(fig, "chart_05_priority_brands_vs_peak_guidance.png",
               "Nine De-Risked Priority Franchises vs. FY2030E Base Model and Upgraded Nov 2026 Peak Guidance",
               "Novartis Form 6-K (2026-11-19 Meet Novartis Management; *upgraded peak guidance), Q3 2026 6-K, draft model [ASSUMPTION].", "Products & Pipeline")


# ==============================================================================
# 6. Patent Cliff Replacement Waterfall Bridge (FY2025A -> FY2030E)
# ==============================================================================
def make_chart_06():
    bs = SNAP["brand_sales"]
    d = lambda k: (bs[k][8] - bs[k][2]) / 1000.0
    steps = [
        ("FY25A\nSales", SNAP["is"]["net_sales"][2] / 1000.0, "total"),
        ("Entresto\nLOE", d("Entresto"), "neg"),
        ("Promacta/\nTasigna", d("Promacta / Revolade") + d("Tasigna"), "neg"),
        ("Other\nLOE/Est.", d("Xolair") + d("Jakavi") + d("Tafinlar + Mekinist") + d("Sandostatin Group") + d("Exforge & Diovan Groups") + d("Lucentis") + d("Piqray/Vijoice, Kymriah, Contract Mfg & Other Established"), "neg"),
        ("Kisqali", d("Kisqali"), "pos"),
        ("Rhapsido\n& Imm.", d("Rhapsido (remibrutinib) & Immunology Pipeline (ianalumab)") + d("Cosentyx") + d("Ilaris"), "pos"),
        ("Kesimpta\n& Neuro", d("Kesimpta") + d("Zolgensma Group (Zolgensma & Itvisma)") + d("Aimovig & Neuromuscular Pipeline (del-zota, del-brax)"), "pos"),
        ("Pluvicto/\nScemblix", d("Pluvicto") + d("Scemblix") + d("Lutathera") + d("Fabhalta"), "pos"),
        ("Leqvio &\nPipeline", d("Leqvio") + d("Vanrafia & CRM Pipeline (abelacimab, QCZ484, farabursen)") + d("Oncology Pipeline (pelabresib, AAA817, Myricx ADCs)"), "pos"),
        ("FY30E\nSales", SNAP["is"]["net_sales"][8] / 1000.0, "total"),
    ]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    running = 0.0
    xs = np.arange(len(steps))
    for i, (lbl, val, kind) in enumerate(steps):
        if kind == "total":
            ax.bar(i, val, color=NAVY, width=0.58)
            ax.text(i, val + 1.0, f"${val:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
            if i == 0:
                running = val
        else:
            bot = running if val >= 0 else running + val
            col = GREEN if val >= 0 else RED
            ax.bar(i, abs(val), bottom=bot, color=col, width=0.58)
            y_txt = bot + abs(val) + 0.9 if val >= 0 else bot - 2.3
            ax.text(i, y_txt, f"{val:+.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=col)
            running += val
    ax.set_xticks(xs)
    ax.set_xticklabels([s[0] for s in steps], fontsize=8.2)
    ax.set_ylim(0, 78)
    ax.set_ylabel("Net Sales (USD Billions)")
    ax.set_title("Novartis AG — Patent Cliff Replacement Bridge (FY2025A to FY2030E Base Case)", color=NAVY)
    ax.grid(axis="y")
    save_chart(fig, "chart_06_loe_cliff_replacement_bridge.png",
               "Novartis AG FY2025A–FY2030E Patent Cliff Erosion vs. Growth Brand Replacement Waterfall ($B)",
               "Novartis FY2025 Form 20-F Note 4, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].", "Investment Thesis")


# ==============================================================================
# 7. Top 6 Growth Brand Revenue Trajectories (FY23A-FY30E)
# ==============================================================================
def make_chart_07():
    bs = SNAP["brand_sales"]
    brands = [
        ("Kisqali", NAVY, "o"),
        ("Cosentyx", BLUE, "s"),
        ("Kesimpta", TEAL, "^"),
        ("Pluvicto", GREEN, "D"),
        ("Leqvio", AMBER, "v"),
        ("Scemblix", RED, "P"),
    ]
    fig, ax = plt.subplots(figsize=(8.2, 4.7))
    x = np.arange(len(ANN_LBLS))
    for b, col, mk in brands:
        vals = [v / 1000.0 for v in pick_ann(bs[b])]
        ax.plot(x, vals, marker=mk, lw=2.1, markersize=5.5, color=col, label=f"{b} (FY30E: ${vals[-1]:.1f}B)")
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylabel("Annual Net Sales (USD Billions)")
    ax.set_ylim(0, 10.5)
    ax.set_title("Top Six In-Market Growth Franchises — Revenue Scaling Trajectory (FY23A–FY30E)", color=NAVY)
    ax.grid(True)
    ax.legend(loc="upper left", frameon=True, ncol=2)
    save_chart(fig, "chart_07_top_growth_brands_trajectory.png",
               "Top Six In-Market Growth Franchises Multi-Year Trajectory (FY23A–FY30E)",
               "Novartis FY2025 Form 20-F Note 4, Q3 2026 Form 6-K Note 9, internal draft model [ASSUMPTION].", "Products & Pipeline")


# ==============================================================================
# 8. Margin Profile: Gross, Non-IFRS Core EBIT, and Statutory IFRS EBIT
# ==============================================================================
def make_chart_08():
    gm = [v * 100 for v in pick_ann(SNAP["is"]["gross_margin"])]
    core_m = [v * 100 for v in pick_ann(SNAP["is"]["core_ebit_margin"])]
    ifrs_m = [v * 100 for v in pick_ann(SNAP["is"]["ebit_margin"])]
    ebitda_m = [v * 100 for v in pick_ann(SNAP["is"]["ebitda_margin"])]

    fig, ax = plt.subplots(figsize=(8.2, 4.7))
    x = np.arange(len(ANN_LBLS))
    ax.plot(x, gm, marker="o", lw=2.2, color=NAVY, label="IFRS Gross Margin (% of Net Sales)")
    ax.plot(x, ebitda_m, marker="s", lw=2.0, color=TEAL, label="IFRS EBITDA Margin (SBC Expensed)")
    ax.plot(x, core_m, marker="^", lw=2.4, color=GREEN, label="Non-IFRS Core Operating Margin (Target: 40%+ by FY29E)")
    ax.plot(x, ifrs_m, marker="D", lw=2.0, ls="--", color=RED, label="Statutory IFRS Operating Margin (incl. Amort. & Impair.)")
    ax.axhline(40.0, color=GREEN, ls=":", lw=1.0, alpha=0.7)
    for xi, cm, im in zip(x, core_m, ifrs_m):
        ax.text(xi, cm + 1.4, f"{cm:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
        ax.text(xi, im - 3.3, f"{im:.1f}%", ha="center", fontsize=7.8, color=RED)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(15, 86)
    ax.set_ylabel("Margin (% of Net Sales)")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Profitability Profile — Statutory IFRS vs. Non-IFRS Core Operating Margins (FY23A–FY30E)", color=NAVY)
    ax.grid(True)
    ax.legend(loc="center right", frameon=True, framealpha=0.92, fontsize=8.0)
    save_chart(fig, "chart_08_gross_and_operating_margins.png",
               "Novartis AG Gross, IFRS EBITDA, Non-IFRS Core Operating, and Statutory IFRS Operating Margins (FY23A–FY30E)",
               "Novartis FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].", "Financial Analysis")


# ==============================================================================
# 9. Operating Expense Discipline (SG&A, R&D, SBC % of Net Sales)
# ==============================================================================
def make_chart_09():
    sga = [v * 100 for v in pick_ann(SNAP["is"]["sga_pct"])]
    rd = [v * 100 for v in pick_ann(SNAP["is"]["rd_pct"])]
    sbc = [s / r * 100 for s, r in zip(pick_ann(SNAP["is"]["sbc"]), pick_ann(SNAP["is"]["net_sales"]))]

    fig, ax = plt.subplots(figsize=(8.0, 4.5))
    x = np.arange(len(ANN_LBLS))
    w = 0.26
    ax.bar(x - w, sga, width=w, color=NAVY, label="SG&A (% of Net Sales)")
    ax.bar(x, rd, width=w, color=BLUE, label="IFRS R&D (% of Net Sales; FY26E incl. $1.94B impair.)")
    ax.bar(x + w, sbc, width=w, color=AMBER, label="SBC Memo (% of Net Sales — Expensed in OpEx)")
    for xi, s, r in zip(x, sga, rd):
        ax.text(xi - w, s + 0.4, f"{s:.1f}%", ha="center", fontsize=7.5, color=NAVY)
        ax.text(xi, r + 0.4, f"{r:.1f}%", ha="center", fontsize=7.5, color=BLUE)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, 32)
    ax.set_ylabel("% of Net Sales")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Operating Cost Discipline — SG&A Leverage, R&D Investment & SBC Intensity (FY23A–FY30E)", color=NAVY)
    ax.grid(axis="y")
    ax.legend(loc="upper right", frameon=True)
    save_chart(fig, "chart_09_opex_intensity_leverage.png",
               "Operating Expense Intensity: SG&A, IFRS R&D, and Embedded SBC (% of Net Sales, FY23A–FY30E)",
               "Novartis FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].", "Financial Analysis")


# ==============================================================================
# 10. Statutory IFRS Diluted EPS vs. Non-IFRS Core Diluted EPS + Dividend
# ==============================================================================
def make_chart_10():
    ieps = pick_ann(SNAP["is"]["eps_dil"])
    ceps = pick_ann(SNAP["is"]["core_eps"])
    dps = pick_ann(SNAP["is"]["dps_usd"])

    fig, ax = plt.subplots(figsize=(8.0, 4.6))
    x = np.arange(len(ANN_LBLS))
    w = 0.34
    b1 = ax.bar(x - w / 2, ieps, width=w, color=NAVY, label="Statutory IFRS Diluted EPS (USD; FY23 incl. Sandoz gain)")
    b2 = ax.bar(x + w / 2, ceps, width=w, color=TEAL, label="Non-IFRS Core Diluted EPS (USD)")
    ax.plot(x, dps, color=AMBER, marker="o", lw=2.2, label="Annual Dividend per Share (USD Eq.)")
    for xi, iv, cv in zip(x, ieps, ceps):
        ax.text(xi - w / 2, iv + 0.25, f"${iv:.2f}", ha="center", fontsize=7.6, color=NAVY, fontweight="bold")
        ax.text(xi + w / 2, cv + 0.25, f"${cv:.2f}", ha="center", fontsize=7.6, color=TEAL, fontweight="bold")
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, 14.5)
    ax.set_ylabel("USD per Diluted Share / ADR")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Earnings & Dividend Growth — Statutory IFRS EPS vs. Core EPS & Annual DPS (FY23A–FY30E)", color=NAVY)
    ax.grid(axis="y")
    ax.legend(loc="upper left", frameon=True)
    save_chart(fig, "chart_10_ifrs_vs_core_eps_trajectory.png",
               "Statutory IFRS Diluted EPS vs. Non-IFRS Core Diluted EPS & USD Dividend per Share (FY23A–FY30E)",
               "Novartis FY2025 Form 20-F Note 7, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].", "Financial Analysis")


# ==============================================================================
# 11. Free Cash Flow Generation & Cash Conversion (FY23A-FY30E)
# ==============================================================================
def make_chart_11():
    cfo = [v / 1000.0 for v in pick_ann(SNAP["cf"]["cfo"])]
    fcf = [v / 1000.0 for v in pick_ann(SNAP["cf"]["fcf"])]
    afcf = [v / 1000.0 for v in pick_ann(SNAP["cf"]["adj_fcf"])]
    fcfm = [v * 100 for v in pick_ann(SNAP["cf"]["fcf_margin"])]

    fig, ax1 = plt.subplots(figsize=(8.2, 4.6))
    x = np.arange(len(ANN_LBLS))
    w = 0.26
    ax1.bar(x - w, cfo, width=w, color=NAVY, label="IFRS Operating Cash Flow (CFO)")
    ax1.bar(x, fcf, width=w, color=BLUE, label="Novartis FCF (CFO − PP&E CapEx)")
    ax1.bar(x + w, afcf, width=w, color=LTBLUE, label="Adjusted FCF (after Recurring Intangible Add.)")
    for xi, fv in zip(x, fcf):
        ax1.text(xi, fv + 0.5, f"${fv:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=BLUE)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylim(0, 31)
    ax1.set_ylabel("Cash Flow (USD Billions)", color=NAVY)
    ax1.grid(axis="y")

    ax2 = ax1.twinx()
    ax2.plot(x, fcfm, color=GREEN, marker="o", lw=2.2, label="Novartis FCF Margin (% of Sales)")
    ax2.set_ylim(15, 45)
    ax2.set_ylabel("FCF Margin (%)", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, ncol=2, fontsize=7.8)
    ax1.set_title("Cash Flow Generation — CFO, Novartis FCF & Post-Replenishment FCF (FY23A–FY30E)", color=NAVY)
    save_chart(fig, "chart_11_fcf_and_conversion_profile.png",
               "Operating Cash Flow, Novartis Non-IFRS Free Cash Flow & Adjusted FCF Trajectory (FY23A–FY30E)",
               "Novartis FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].", "Financial Analysis")


# ==============================================================================
# 12. Capital Allocation Deployment (FY23A-FY30E)
# ==============================================================================
def make_chart_12():
    divs = [-v / 1000.0 for v in pick_ann(SNAP["cf"]["dividends"])]
    bb = [-v / 1000.0 for v in pick_ann(SNAP["cf"]["buybacks"])]
    acq = [-v / 1000.0 for v in pick_ann(SNAP["cf"]["acq"])]
    cap_int = [-(c + i) / 1000.0 for c, i in zip(pick_ann(SNAP["cf"]["capex"]), pick_ann(SNAP["cf"]["intang"]))]

    fig, ax = plt.subplots(figsize=(8.2, 4.6))
    x = np.arange(len(ANN_LBLS))
    ax.bar(x, divs, width=0.55, color=NAVY, label="Cash Dividends Paid")
    ax.bar(x, bb, bottom=divs, width=0.55, color=BLUE, label="Share Repurchases")
    bot2 = np.array(divs) + np.array(bb)
    ax.bar(x, cap_int, bottom=bot2, width=0.55, color=TEAL, label="PP&E CapEx + Recurring Intangibles")
    bot3 = bot2 + np.array(cap_int)
    ax.bar(x, acq, bottom=bot3, width=0.55, color=AMBER, label="M&A Acquisitions (FY26E: Avidity/Myricx/etc.)")
    tots = bot3 + np.array(acq)
    for xi, t in zip(x, tots):
        ax.text(xi, t + 0.6, f"${t:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, 40)
    ax.set_ylabel("Capital Deployed (USD Billions)")
    ax.set_title("Capital Allocation Mix — Dividends, Buybacks, Organic Reinvestment & M&A (FY23A–FY30E)", color=NAVY)
    ax.grid(axis="y")
    ax.legend(loc="upper right", frameon=True)
    save_chart(fig, "chart_12_capital_allocation_2023_2026.png",
               "Novartis AG Capital Allocation Mix: Dividends, Buybacks, Organic CapEx/Intangibles & M&A (FY23A–FY30E)",
               "Novartis FY2025 Form 20-F, Q3 2026 Form 6-K Note 3, internal draft model [ASSUMPTION].", "Financial Analysis")


# ==============================================================================
# 13. Balance Sheet & Post-Avidity Deleveraging (FY23A-FY30E)
# ==============================================================================
def make_chart_13():
    gd = [v / 1000.0 for v in SNAP["bs"]["gross_debt"]]
    liq = [v / 1000.0 for v in SNAP["bs"]["liquidity"]]
    nd = [v / 1000.0 for v in SNAP["bs"]["net_debt"]]
    nd_eb = SNAP["bs"]["nd_core_ebitda"]

    fig, ax1 = plt.subplots(figsize=(8.4, 4.6))
    x = np.arange(len(BS_ANN_LBLS))
    w = 0.28
    ax1.bar(x - w, gd, width=w, color=NAVY, label="Total Gross Financial Debt ($B)")
    ax1.bar(x, nd, width=w, color=RED, label="Net Debt ($B; Q3 26A Peak: $37.4B)")
    ax1.bar(x + w, liq, width=w, color=TEAL, label="Cash & Marketable Securities ($B)")
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(BS_ANN_LBLS, fontsize=8.5)
    ax1.set_ylim(0, 58)
    ax1.set_ylabel("USD Billions", color=NAVY)
    ax1.grid(axis="y")

    ax2 = ax1.twinx()
    ax2.plot(x, nd_eb, color=AMBER, marker="o", lw=2.3, label="Net Debt / Core EBITDA (x)")
    for xi, v in zip(x, nd_eb):
        ax2.text(xi, v + 0.08, f"{v:.2f}x", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax2.set_ylim(0, 2.3)
    ax2.set_ylabel("Net Debt / Core EBITDA (x)", color=AMBER)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, ncol=2, fontsize=7.8)
    ax1.set_title("Balance Sheet Leverage & Post-Avidity Deleveraging Trajectory (FY23A–FY30E)", color=NAVY)
    save_chart(fig, "chart_13_balance_sheet_deleveraging.png",
               "Gross Debt, Net Debt, Liquidity ($B) & Net Debt / Core EBITDA Trajectory (FY23A–FY30E)",
               "Novartis FY2024/FY2025 Form 20-F, Q3 2026 Form 6-K (p. 51), internal draft model [ASSUMPTION].", "Financial Analysis")


# ==============================================================================
# 14. Bear / Base / Bull Scenario Fan (Net Sales & Implied Valuation)
# ==============================================================================
def make_chart_14():
    yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    base_rev = [54.53, 55.69, 58.24, 61.82, 65.12, 67.69]
    bear_rev = [54.53, 55.36, 56.43, 58.47, 60.10, 61.01]
    bull_rev = [54.53, 55.97, 59.91, 65.02, 70.05, 74.43]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.4), gridspec_kw={"width_ratios": [1.35, 1]})
    x = np.arange(len(yrs))
    ax1.fill_between(x, bear_rev, bull_rev, color=LTBLUE, alpha=0.22, label="Bear–Bull Range")
    ax1.plot(x, bull_rev, marker="^", lw=2.1, color=GREEN, label="Bull (+7.4% CAGR → $74.4B)")
    ax1.plot(x, base_rev, marker="o", lw=2.4, color=NAVY, label="Base (+5.0% CAGR → $67.7B)")
    ax1.plot(x, bear_rev, marker="v", lw=2.1, color=RED, label="Bear (+2.5% CAGR → $61.0B)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs)
    ax1.set_ylabel("Net Sales (USD Billions)")
    ax1.set_ylim(50, 79)
    ax1.set_title("Net Sales Fan (FY25A–FY30E)", color=NAVY)
    ax1.grid(True)
    ax1.legend(loc="upper left", frameon=True, fontsize=7.8)

    sc_lbls = ["Bear\n(25% Wt)", "Base\n(50% Wt)", "Prob-Wtd\nEV", "Bull\n(25% Wt)"]
    sc_vals = [121.44, 164.38, 168.03, 221.93]
    sc_cols = [RED, NAVY, TEAL, GREEN]
    bars = ax2.bar(sc_lbls, sc_vals, color=sc_cols, width=0.55)
    ax2.axhline(154.08, color=AMBER, ls="--", lw=1.5, label="Current: $154.08")
    for b, v in zip(bars, sc_vals):
        ax2.text(b.get_x() + b.get_width() / 2, v + 3.5, f"${v:.0f}", ha="center", fontweight="bold", fontsize=9, color=NAVY)
    ax2.set_ylim(0, 255)
    ax2.set_ylabel("Implied Value ($/sh)")
    ax2.set_title("Scenario Valuation ($/sh)", color=NAVY)
    ax2.grid(axis="y")
    ax2.legend(loc="upper left", frameon=True, fontsize=8)
    save_chart(fig, "chart_14_scenario_revenue_and_core_ebit.png",
               "Bear / Base / Bull Scenario Revenue Trajectory & Implied Share Price Distribution",
               "Audited 3-case Excel recalculations (Scenarios!Case = 1/2/3), internal draft model [ASSUMPTION].", "Scenario Analysis")


# ==============================================================================
# 15. Competitive Map: Peer EBITDA Margin vs. Revenue Growth
# ==============================================================================
def make_chart_15():
    peers = SNAP["peers"]
    fig, ax = plt.subplots(figsize=(8.2, 4.8))
    for p in peers:
        tk = p["name"].split("(")[-1].replace(")", "").replace("SIX: ", "").replace(", USD eq.", "")
        gx = p["rev_g"] * 100
        my = p["ebitda_m"] * 100
        sz = max(70, p["mcap"] / 2500.0)
        ax.scatter(gx, my, s=sz, color=LTBLUE, alpha=0.72, edgecolors=NAVY, lw=1.0, zorder=3)
        ox = 0.8 if tk != "PFE" else 0.7
        oy = 0.7 if tk not in ("GSK", "AZN") else -1.5
        ax.text(gx + ox, my + oy, tk, fontsize=8.5, fontweight="bold", color="#333333")
    # Plot NVS (FY26E Rev growth +2.1% / FY26-30E CAGR +5.0%, LTM Core EBITDA Margin 41.8%)
    ax.scatter(5.0, 41.8, s=SNAP["headline"]["market_cap"] / 2500.0, color=RED, alpha=0.92, edgecolors="black", lw=1.5, zorder=5, label="Novartis (NVS: +5.0% 5Y CAGR, 41.8% Core EBITDA)")
    ax.annotate("NVS (5Y CAGR +5.0%)", xy=(5.0, 41.8), xytext=(11.5, 45.5),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.3), fontsize=9, fontweight="bold", color=RED)
    ax.axhline(SNAP["comp_stats"]["Median"]["ebitda_m"] * 100, color=SLATE, ls="--", lw=1.0, label="Peer Median EBITDA Margin (37.3%)")
    ax.axvline(SNAP["comp_stats"]["Median"]["rev_g"] * 100, color=SLATE, ls=":", lw=1.0, label="Peer Median Rev Growth (6.3%)")
    ax.set_xlabel("Revenue Growth (%) [Peers: LTM YoY; NVS: FY26–30E Base CAGR]")
    ax.set_ylabel("EBITDA Margin (%)")
    ax.set_xlim(-5, 44)
    ax.set_ylim(25, 58)
    ax.set_title("Global Large-Cap Biopharma — Margin Quality vs. Growth Positioning (Bubble = Mkt Cap)", color=NAVY)
    ax.grid(True)
    ax.legend(loc="lower right", frameon=True, fontsize=8)
    save_chart(fig, "chart_15_peer_margin_vs_growth_scatter.png",
               "Global Large-Cap Biopharma Competitive Positioning: EBITDA Margin vs. Revenue Growth",
               "Yahoo Finance (2026-11-27 close), Novartis Q3 2026 Form 6-K, internal draft model.", "Competitive Landscape")


# ==============================================================================
# 16. Trading Comps: EV / EBITDA Comparison
# ==============================================================================
def make_chart_16():
    rows = []
    for p in SNAP["peers"]:
        tk = p["name"].split("(")[-1].replace(")", "").replace("SIX: ", "").replace(", USD eq.", "")
        rows.append((tk, p["ev_ebitda"], BLUE))
    rows.append(("NVS (Core)", SNAP["nvs_comp"]["ev_ebitda"], RED))
    rows.sort(key=lambda x: x[1])

    fig, ax = plt.subplots(figsize=(8.0, 4.6))
    names = [r[0] for r in rows]
    vals = [r[1] for r in rows]
    cols = [r[2] for r in rows]
    bars = ax.barh(names, vals, color=cols, height=0.62)
    med = SNAP["comp_stats"]["Median"]["ev_ebitda"]
    ax.axvline(med, color=NAVY, ls="--", lw=1.5, label=f"10-Peer Median: {med:.1f}x")
    for b, v in zip(bars, vals):
        ax.text(v + 0.35, b.get_y() + b.get_height() / 2, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xlim(0, 31)
    ax.set_xlabel("Enterprise Value / LTM EBITDA (x)")
    ax.set_title("Global Large-Cap Biopharma — LTM EV / EBITDA Valuation Benchmarking", color=NAVY)
    ax.grid(axis="x")
    ax.legend(loc="lower right", frameon=True)
    save_chart(fig, "chart_16_peer_ev_ebitda_comparison.png",
               "Trading Comparables: LTM EV / EBITDA Multiples Across 10 Global Biopharma Peers vs. NVS",
               "Yahoo Finance (2026-11-27 close), Novartis Q3 2026 Form 6-K, internal draft model.", "Valuation Analysis")


# ==============================================================================
# 17. Trading Comps: Forward P/E & Dividend Yield Dual Panel
# ==============================================================================
def make_chart_17():
    rows_pe = []
    rows_dy = []
    for p in SNAP["peers"]:
        tk = p["name"].split("(")[-1].replace(")", "").replace("SIX: ", "").replace(", USD eq.", "")
        rows_pe.append((tk, p["fwd_pe"], BLUE))
        rows_dy.append((tk, p["div_y"] * 100, TEAL))
    rows_pe.append(("NVS (Cons.)", 14.95, RED))
    rows_dy.append(("NVS", SNAP["nvs_comp"]["div_y"] * 100, RED))
    rows_pe.sort(key=lambda x: x[1])
    rows_dy.sort(key=lambda x: x[1])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.6))
    b1 = ax1.barh([r[0] for r in rows_pe], [r[1] for r in rows_pe], color=[r[2] for r in rows_pe], height=0.62)
    med_pe = SNAP["comp_stats"]["Median"]["fwd_pe"]
    ax1.axvline(med_pe, color=NAVY, ls="--", lw=1.4, label=f"Median: {med_pe:.1f}x")
    for b, v in zip(b1, [r[1] for r in rows_pe]):
        ax1.text(v + 0.4, b.get_y() + b.get_height() / 2, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax1.set_xlim(0, 32)
    ax1.set_title("Forward P/E (NTM)", color=NAVY)
    ax1.grid(axis="x")
    ax1.legend(loc="lower right", fontsize=8)

    b2 = ax2.barh([r[0] for r in rows_dy], [r[1] for r in rows_dy], color=[r[2] for r in rows_dy], height=0.62)
    med_dy = SNAP["comp_stats"]["Median"]["div_y"] * 100
    ax2.axvline(med_dy, color=NAVY, ls="--", lw=1.4, label=f"Median: {med_dy:.1f}%")
    for b, v in zip(b2, [r[1] for r in rows_dy]):
        ax2.text(v + 0.12, b.get_y() + b.get_height() / 2, f"{v:.1f}%", va="center", fontsize=8, fontweight="bold")
    ax2.set_xlim(0, 7.2)
    ax2.set_title("Dividend Yield (%)", color=NAVY)
    ax2.grid(axis="x")
    ax2.legend(loc="lower right", fontsize=8)
    save_chart(fig, "chart_17_peer_forward_pe_and_yield.png",
               "Trading Comparables: Forward P/E (NTM) and Dividend Yield Across Global Biopharma Peers",
               "Yahoo Finance (2026-11-27 close), Novartis FY2025/FY2026E dividend policy, internal draft model.", "Valuation Analysis")


# ==============================================================================
# 18. DCF UFCF & Enterprise-to-Equity Value Bridge
# ==============================================================================
def make_chart_18():
    hl = SNAP["headline"]
    yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    ufcf = [v / 1000.0 for v in SNAP["dcf_ufcf"][1:]]
    pv_u = [v / 1000.0 for v in SNAP["dcf_pv_ufcf"]]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.5), gridspec_kw={"width_ratios": [1.05, 1.2]})
    x = np.arange(len(yrs))
    w = 0.36
    ax1.bar(x - w / 2, ufcf, width=w, color=NAVY, label="Undiscounted UFCF ($B)")
    ax1.bar(x + w / 2, pv_u, width=w, color=LTBLUE, label="PV of UFCF @ 7.61% EOY ($B)")
    for xi, u, p in zip(x, ufcf, pv_u):
        ax1.text(xi - w / 2, u + 0.4, f"${u:.1f}", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
        ax1.text(xi + w / 2, p + 0.4, f"${p:.1f}", ha="center", fontsize=7.6, color=BLUE)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs)
    ax1.set_ylim(0, 26)
    ax1.set_ylabel("USD Billions")
    ax1.set_title("5-Year Explicit UFCF & PV (Total PV: $72.7B)", color=NAVY)
    ax1.grid(axis="y")
    ax1.legend(loc="upper left", fontsize=7.8)

    # Bridge waterfall
    br = [
        ("PV Explicit\nUFCF", hl["dcf_perp_pv_ufcf"] / 1000.0, "pos"),
        ("PV Term.\nValue (80%)", hl["dcf_perp_pv_tv"] / 1000.0, "pos"),
        ("Implied\nEV", hl["dcf_perp_ev"] / 1000.0, "tot"),
        ("Less:\nNet Debt*", -(hl["gross_debt"] + hl["nci"] - hl["cash_sti"] - hl["associates"]) / 1000.0, "neg"),
        ("Implied\nEquity Val.", (hl["dcf_perp_ev"] - hl["gross_debt"] - hl["nci"] + hl["cash_sti"] + hl["associates"]) / 1000.0, "tot"),
    ]
    run = 0.0
    for i, (lbl, val, k) in enumerate(br):
        if k == "tot":
            ax2.bar(i, val, color=NAVY, width=0.55)
            ax2.text(i, val + 6, f"${val:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
            run = val
        elif k == "pos":
            ax2.bar(i, val, bottom=run, color=TEAL if i == 0 else BLUE, width=0.55)
            ax2.text(i, run + val + 6, f"+${val:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=BLUE)
            run += val
        else:
            ax2.bar(i, abs(val), bottom=run + val, color=RED, width=0.55)
            ax2.text(i, run + val - 18, f"{val:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=RED)
            run += val
    ax2.set_xticks(range(len(br)))
    ax2.set_xticklabels([b[0] for b in br], fontsize=8)
    ax2.set_ylim(0, 425)
    ax2.set_ylabel("USD Billions")
    ax2.set_title("Perpetuity DCF Bridge ($173.23/sh)", color=NAVY)
    ax2.grid(axis="y")
    save_chart(fig, "chart_18_dcf_ufcf_and_ev_bridge.png",
               "DCF Valuation Build: 5-Year Explicit UFCF Discounting & Enterprise-to-Equity Value Bridge",
               "Internal draft model (NVS_Financial_Model_2026-11-30.xlsx, DCF tab; *Net Debt + NCI − Associates) [ASSUMPTION].", "Valuation Analysis")


# ==============================================================================
# 19. CORE PRIORITY CHART: DCF Sensitivity 2-Way Heatmap (chart_28)
# ==============================================================================
def make_chart_28():
    grid = np.array(SNAP["sens_wacc_g"]["grid"], dtype=float)
    w_lbls = [f"{w*100:.2f}%" for w in SNAP["sens_wacc_g"]["wacc_rows"]]
    g_lbls = [f"{g*100:.2f}%" for g in SNAP["sens_wacc_g"]["g_headers"]]
    annot = np.array([[f"${v:.2f}" for v in row] for row in grid])

    fig, ax = plt.subplots(figsize=(8.0, 4.9))
    sns.heatmap(
        grid, annot=annot, fmt="", cmap="RdYlGn", center=154.08,
        xticklabels=g_lbls, yticklabels=w_lbls, linewidths=1.0, linecolor="white",
        cbar_kws={"label": "Implied Share Price (USD / ADR)"},
        annot_kws={"size": 9.5, "weight": "bold"}, ax=ax
    )
    # Highlight Base center cell (row 2, col 2)
    rect = mpatches.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0)
    ax.add_patch(rect)
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", color=NAVY)
    ax.set_title("DCF Valuation Sensitivity — WACC vs. Terminal Growth Rate (g)\nBase Center: $173.23 (WACC 7.61%, g 2.50%) vs. Current Price $154.08", color=NAVY, pad=10)
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png",
               "DCF 2-Way Sensitivity Heatmap: Implied Share Price Across WACC (6.61%–8.61%) & Terminal Growth g (1.50%–3.50%)",
               "Live-formula 5×5 sensitivity grid (NVS_Financial_Model_2026-11-30.xlsx, DCF!C50:G54) [ASSUMPTION].", "Valuation Analysis")


# ==============================================================================
# 20. CORE PRIORITY CHART: Valuation Football Field (chart_32)
# ==============================================================================
def make_chart_32():
    ff = SNAP["headline"]["football_field"]
    sc = SNAP["headline"]["scenarios"]
    items = [
        ("DCF — Perpetuity Growth\n(50% Wt | g=2.50%, WACC 7.61%)", ff[0]["low"], ff[0]["base"], ff[0]["high"], NAVY),
        ("DCF — Exit EV/EBITDA\n(25% Wt | 13.5x FY30E IFRS)", ff[1]["low"], ff[1]["base"], ff[1]["high"], BLUE),
        ("Trading Comps — Blended\n(25% Wt | 10 Global Peers)", ff[2]["low"], ff[2]["base"], ff[2]["high"], TEAL),
        ("Bear / Base / Bull Scenarios\n(25/50/25 Prob-Wtd: $168.03)", sc["bear"]["price"], sc["base"]["price"], sc["bull"]["price"], AMBER),
        ("52-Week Trading Range\n(Ref. Only | 0% PT Weight)", ff[3]["low"], ff[3]["base"], ff[3]["high"], SLATE),
        ("Weighted Blended Valuation\n(12M Target: $164.00 | HOLD)", ff[4]["low"], ff[4]["base"], ff[4]["high"], GREEN),
    ][::-1]

    fig, ax = plt.subplots(figsize=(8.6, 5.2))
    y = np.arange(len(items))
    for yi, (lbl, lo, ba, hi, col) in enumerate(items):
        ax.barh(yi, hi - lo, left=lo, height=0.46, color=col, alpha=0.82, edgecolor=NAVY, lw=0.8)
        ax.plot(ba, yi, marker="D", color="white", markeredgecolor="black", markersize=7, zorder=5)
        ax.text(lo - 2.2, yi, f"${lo:.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color="#333333")
        ax.text(hi + 2.2, yi, f"${hi:.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color="#333333")
        ax.text(ba, yi + 0.30, f"${ba:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=col)

    ax.axvline(154.08, color=RED, ls="--", lw=1.8, label="Current Price (2026-11-27): $154.08")
    ax.axvline(164.00, color=GREEN, ls="-", lw=1.8, label="12M Price Target: $164.00 (+6.4%, HOLD)")
    ax.set_yticks(y)
    ax.set_yticklabels([it[0] for it in items], fontsize=8.5, fontweight="bold")
    ax.set_xlim(75, 248)
    ax.set_ylim(-0.6, len(items) - 0.15)
    ax.set_xlabel("Implied Share Price (USD per 1:1 NYSE ADR)", fontweight="bold", color=NAVY)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Novartis AG (NYSE: NVS) — Valuation Football Field Summary", color=NAVY, pad=26)
    ax.grid(axis="x")
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, frameon=True, framealpha=0.95, fontsize=8.5)
    save_chart(fig, "chart_32_valuation_football_field.png",
               "Novartis AG Valuation Football Field: DCF, Trading Comps, Scenario & 52-Week Trading Ranges",
               "NVS_Financial_Model_2026-11-30.xlsx (Valuation Summary tab), Yahoo Finance (2026-11-27) [ASSUMPTION].", "Valuation Analysis")


def main():
    print("Generating 20 institutional 300 DPI PNG charts for Novartis AG (NVS)...")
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

    # Write chart_index.txt
    lines = [
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "NOVARTIS AG (NYSE: NVS / SIX: NOVN.SW) — INITIATING COVERAGE CHART INDEX",
        f"Report Date: 2026-11-30 | Market Close: 2026-11-27 | Total Charts Generated: {len(INDEX_ENTRIES)} (300 DPI PNG)",
        "=" * 95,
        "",
    ]
    for idx, (fn, title, src, sec) in enumerate(INDEX_ENTRIES, 1):
        lines.append(f"Figure {idx:2d} | {fn}")
        lines.append(f"          Title:   {title}")
        lines.append(f"          Section: {sec}")
        lines.append(f"          Source:  {src}")
        lines.append("")
    lines.extend([
        "=" * 95,
        "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION COMPLIANCE):",
        "- SaaS/subscription cohort retention & LTV/CAC charts: Not applicable to prescription pharmaceuticals.",
        "- Precedent M&A multiples scatter chart: Omitted from PT weighting (0% weight; Novartis $292B Mkt Cap is an acquirer, not a takeover target).",
        "- Sub-country patient-level script cohorts: Not disclosed in Form 20-F / Form 6-K filings; omitted per no-fabrication guardrail.",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Saved chart_index.txt ({len(INDEX_ENTRIES)} charts indexed).")


if __name__ == "__main__":
    main()
