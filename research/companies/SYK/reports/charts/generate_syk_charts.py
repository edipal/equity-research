#!/usr/bin/env python3
"""
Stryker Corporation (NYSE: SYK) — Task 4 Publication-Grade Chart Generator (300 DPI PNGs)
Reads reconciled cached values from SYK_Financial_Model_2026-11-28.xlsx (data_only=True),
2-year daily price history (syk_ohlcv_2y.csv / price_history_2y.csv), and primary SEC disclosures.
Generates 18 institutional-grade charts + chart_index.txt.
"""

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

OUT_DIR = Path("research/companies/SYK/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)
MODEL_PATH = Path("research/companies/SYK/models/SYK_Financial_Model_2026-11-28.xlsx")
PRICE_CSV = Path("research/companies/SYK/data/price_history_2y.csv")
OHLCV_CSV = Path("research/companies/SYK/data/syk_ohlcv_2y.csv")

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#BFBFBF"
TEAL = "#2F8F9D"
PURPLE = "#7030A0"


def save_fig(fig, filename):
    p = OUT_DIR / filename
    fig.savefig(p, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p


def add_source(fig, text):
    fig.text(0.01, -0.02, f"Source: {text}", fontsize=8, style="italic", color="#595959", ha="left")


def load_model():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    return {name: wb[name] for name in wb.sheetnames}


def row_vals(ws, row, cols):
    return [float(ws[f"{c}{row}"].value or 0.0) for c in cols]


def generate_all():
    sheets = load_model()
    rev_ws = sheets["Revenue Model"]
    is_ws = sheets["Income Statement"]
    cf_ws = sheets["Cash Flow Statement"]
    bs_ws = sheets["Balance Sheet"]
    dcf_ws = sheets["DCF"]
    wacc_ws = sheets["WACC"]
    comps_ws = sheets["Comparable Companies"]
    vs_ws = sheets["Valuation Summary"]

    # Annual columns (exclude LTM stub col E for clean continuous annual time series where needed)
    ann_cols = ["B", "C", "D", "F", "G", "H", "I", "J", "K"]
    ann_labels = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    all_cols = ["B", "C", "D", "E", "F", "G", "H", "I", "J", "K"]
    all_labels = ["FY23A", "FY24A", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    generated = []

    # ------------------------------------------------------------------
    # CHART 01: 2-Year Stock Price Performance vs. S&P 500 & IHI (MedTech ETF)
    # ------------------------------------------------------------------
    df_px = pd.read_csv(PRICE_CSV, index_col=0, parse_dates=True).dropna()
    norm = df_px / df_px.iloc[0] * 100.0
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.8, 5.2), gridspec_kw={"height_ratios": [3.2, 1.2]}, sharex=True)
    ax1.plot(df_px.index, df_px["SYK"], color=NAVY, lw=2.0, label=f"SYK Share Price (${df_px['SYK'].iloc[-1]:.2f})")
    ax1.axhline(361.0, color=GREEN, ls="--", lw=1.3, label="12M Price Target ($361.00)")
    ax1.fill_between(df_px.index, df_px["SYK"].min() * 0.96, df_px["SYK"], color=LTBLUE, alpha=0.12)
    ax1.set_ylabel("SYK Price ($)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 1 - Stryker (SYK) 2-Year Stock Price & Relative Performance vs. S&P 500 and MedTech ETF (IHI)",
                  fontweight="bold", fontsize=11.5, pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(norm.index, norm["SYK"], color=NAVY, lw=1.6, label=f"SYK ({norm['SYK'].iloc[-1]-100:+.1f}%)")
    ax2.plot(norm.index, norm["^GSPC"], color=ORANGE, lw=1.3, label=f"S&P 500 ({norm['^GSPC'].iloc[-1]-100:+.1f}%)")
    ax2.plot(norm.index, norm["IHI"], color=TEAL, lw=1.3, label=f"iShares MedTech IHI ({norm['IHI'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color=GREY, ls=":", lw=0.9)
    ax2.set_ylabel("Indexed (100)", fontweight="bold", fontsize=9)
    ax2.legend(loc="upper left", ncol=3, frameon=False, fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    add_source(fig, "Yahoo Finance daily closing prices (Nov 29, 2024 – Nov 27, 2026); internal draft target price.")
    generated.append(("chart_01_stock_price_performance.png", "Page 1 Summary",
                      "Yahoo Finance daily closing prices (2024-11-29 to 2026-11-27)"))
    save_fig(fig, "chart_01_stock_price_performance.png")

    # ------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth Trajectory (FY23A–FY31E)
    # ------------------------------------------------------------------
    revs = row_vals(is_ws, 6, ann_cols)
    grs = [None] + [v * 100 for v in row_vals(is_ws, 7, ann_cols[1:])]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ann_labels))
    bar_colors = [NAVY] * 3 + [LTBLUE] * 6
    bars = ax1.bar(x, revs, width=0.58, color=bar_colors, alpha=0.92, label="Net Sales ($M)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 450, f"${revs[i]/1000:.1f}B",
                 ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#222222")
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax1.text(2.6, max(revs) * 0.96, "Projected (Base Case) →", fontsize=8.5, color="#555555", style="italic")
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.set_ylabel("Consolidated Net Sales ($M)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x[1:], grs[1:], color=ORANGE, marker="o", lw=2.2, markersize=6, label="YoY Growth (%)")
    for i in range(1, len(x)):
        ax2.text(x[i], grs[i] + 0.55, f"{grs[i]:.1f}%", ha="center", va="bottom", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 16)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.grid(False)
    ax1.set_title("Figure 2 - Stryker Consolidated Net Sales & YoY Growth Trajectory (FY2023A–FY2031E)",
                  fontweight="bold", fontsize=12, pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_source(fig, "Stryker FY2025 Form 10-K (filed Feb 11, 2026), Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    generated.append(("chart_02_revenue_and_growth.png", "Financial Analysis",
                      "SYK FY2025 10-K, Q3 2026 10-Q, Income Statement tab"))
    save_fig(fig, "chart_02_revenue_and_growth.png")

    # ------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Product Franchise — Stacked Area (FY23A–FY31E)
    # ------------------------------------------------------------------
    prod_rows = [
        ("Medical", 9, NAVY),
        ("Instruments (incl. Neuro)", 7, BLUE),
        ("Endoscopy", 8, TEAL),
        ("Vascular (Neuro + Inari/AVS)", 10, GREEN),
        ("Trauma & Extremities", 14, ORANGE),
        ("Ortho Tech (Mako + Ortho Inst.)", 15, PURPLE),
        ("Knees & Hips", None, LTBLUE),
        ("Spinal Implants (Divested)", 18, LTGREY),
    ]
    series_vals = []
    series_lbls = []
    series_cols = []
    for lbl, r, col in prod_rows:
        if r is None:
            v = [a + b for a, b in zip(row_vals(rev_ws, 16, ann_cols), row_vals(rev_ws, 17, ann_cols))]
        else:
            v = row_vals(rev_ws, r, ann_cols)
        series_vals.append(v); series_lbls.append(lbl); series_cols.append(col)

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, *series_vals, labels=series_lbls, colors=series_cols, alpha=0.88)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.2)
    ax.text(2.65, max(revs) * 0.95, "Projected →", fontsize=9, fontweight="bold", color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Net Sales ($M)", fontweight="bold", fontsize=10)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 3 - Revenue by Product Franchise (Recast Q1 2026 Structure, FY2023A–FY2031E)",
                 fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.92, fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Stryker FY2025 10-K Note 14 (recast per Q3 2026 10-Q Note 1), Revenue Model tab [ASSUMPTION].")
    generated.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core Priority)",
                      "SYK FY2025 10-K, Q3 2026 10-Q, Revenue Model tab"))
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")

    # ------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography — Stacked Bar (FY23A–FY31E)
    # ------------------------------------------------------------------
    geo_map = [
        ("United States", row_vals(rev_ws, 28, ann_cols), NAVY),
        ("EMEA", row_vals(rev_ws, 29, ann_cols), BLUE),
        ("Asia Pacific", row_vals(rev_ws, 30, ann_cols), TEAL),
        ("Other Countries", row_vals(rev_ws, 31, ann_cols), ORANGE),
    ]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    bottom = np.zeros(len(ann_labels))
    for lbl, vals, col in geo_map:
        arr = np.array(vals)
        ax.bar(x, arr, width=0.58, bottom=bottom, label=lbl, color=col, alpha=0.92)
        bottom += arr
    for i in range(len(ann_labels)):
        us_pct = geo_map[0][1][i] / bottom[i] * 100
        ax.text(x[i], geo_map[0][1][i] * 0.5, f"{us_pct:.0f}%\nUS", ha="center", va="center",
                color="white", fontsize=8, fontweight="bold")
        ax.text(x[i], bottom[i] + 450, f"${bottom[i]/1000:.1f}B", ha="center", va="bottom",
                fontsize=8.5, fontweight="bold", color="#222222")
    ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
    ax.set_ylim(0, max(bottom) * 1.16)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Net Sales ($M)", fontweight="bold", fontsize=10)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 4 - Consolidated Net Sales by Geographic Region (FY2023A–FY2031E)",
                 fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", ncol=4, frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Stryker FY2025 10-K Note 14, Q3 2026 10-Q Note 10, Revenue Model tab [ASSUMPTION].")
    generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core Priority)",
                      "SYK FY2025 10-K Note 14, Revenue Model tab"))
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")

    # ------------------------------------------------------------------
    # CHART 05: Q3 2026 & 9M 2026 Franchise Organic Growth Divergence
    # ------------------------------------------------------------------
    franchises_9m = ["Ortho Tech", "Vascular", "Trauma & Ext.", "Endoscopy", "Instruments", "Medical", "Knees", "Hips"]
    gr_9m_26 = [10.4, 10.5, 8.9, 8.7, 8.0, 6.3, 4.8, 1.9]
    gr_q3_26 = [15.8, 8.0, 5.3, 13.9, 5.1, 9.7, 1.1, -1.0]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    y = np.arange(len(franchises_9m))
    ax.barh(y + 0.18, gr_9m_26, height=0.34, color=NAVY, label="9M 2026 Reported Growth (%)")
    ax.barh(y - 0.18, gr_q3_26, height=0.34, color=[RED if v < 0 else ORANGE for v in gr_q3_26], label="Q3 2026 Reported Growth (%)")
    ax.axvline(0, color="#333333", lw=1.0)
    for i, (v9, v3) in enumerate(zip(gr_9m_26, gr_q3_26)):
        ax.text(v9 + 0.25, i + 0.18, f"{v9:+.1f}%", va="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(v3 + (0.25 if v3 >= 0 else -0.25), i - 0.18, f"{v3:+.1f}%", va="center",
                ha="left" if v3 >= 0 else "right", fontsize=8.2, color=RED if v3 < 0 else ORANGE, fontweight="bold")
    ax.set_yticks(y); ax.set_yticklabels(franchises_9m, fontsize=9.5, fontweight="bold")
    ax.set_xlim(-3.5, 19.0)
    ax.set_xlabel("YoY Reported Net Sales Growth (%)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 5 - Q3 2026 & 9M 2026 Franchise Growth Divergence (MedSurg/Ortho Tech Strength vs. Joint Slowdown)",
                 fontweight="bold", fontsize=11, pad=10)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Stryker Q3 2026 Form 10-Q (filed Oct 30, 2026) & Q3 2026 Earnings Release (Excludes divested Spinal Implants).")
    generated.append(("chart_05_q3_2026_franchise_divergence.png", "Company Overview & Q3 Read",
                      "SYK Q3 2026 Form 10-Q Note 10"))
    save_fig(fig, "chart_05_q3_2026_franchise_divergence.png")

    # ------------------------------------------------------------------
    # CHART 06: Segment Revenue Mix Shift & Operating Margin Comparison (MedSurg vs. Orthopaedics)
    # ------------------------------------------------------------------
    ms_rev = row_vals(rev_ws, 11, ann_cols)
    or_rev = row_vals(rev_ws, 19, ann_cols)
    ms_pct = [m / (m + o) * 100 for m, o in zip(ms_rev, or_rev)]
    or_pct = [100 - p for p in ms_pct]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.bar(x, ms_pct, width=0.58, color=NAVY, label="MedSurg & Neurotechnology (%)")
    ax.bar(x, or_pct, width=0.58, bottom=ms_pct, color=LTBLUE, label="Orthopaedics (incl. Ortho Tech, %)")
    for i in range(len(ann_labels)):
        ax.text(x[i], ms_pct[i] / 2, f"{ms_pct[i]:.1f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        ax.text(x[i], ms_pct[i] + or_pct[i] / 2, f"{or_pct[i]:.1f}%", ha="center", va="center", color="#111111", fontsize=8.5, fontweight="bold")
    ax.axvline(2.5, color="#FFFFFF", ls="--", lw=1.2)
    ax.set_ylim(0, 108)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Share of Consolidated Revenue (%)", fontweight="bold", fontsize=10)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_title("Figure 6 - Segment Mix Evolution (Recast Q1 2026 Structure: MedSurg & Neurotech vs. Orthopaedics)",
                 fontweight="bold", fontsize=11.5, pad=10)
    ax.legend(loc="upper center", ncol=2, frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Stryker FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION].")
    generated.append(("chart_06_segment_mix_evolution.png", "Company 101 & Mix",
                      "SYK Revenue Model tab"))
    save_fig(fig, "chart_06_segment_mix_evolution.png")

    # ------------------------------------------------------------------
    # CHART 07: Strategic M&A Capital Deployment History (2013–2026)
    # ------------------------------------------------------------------
    deals = ["MAKO\n(2013)", "Sage +\nPhysio\n(2016)", "K2M\n(2018)", "Wright\nMedical\n(2020)",
             "Vocera\n(2022)", "FY24 Bolt-Ons\n(NICO/care.ai)", "Inari\nMedical\n(Feb 2025)", "AVS +\nCMR Option\n(2026)"]
    deal_vals = [1.65, 4.06, 1.40, 5.40, 3.10, 1.63, 4.81, 1.11]  # $B (AVS $705M total incl milestones + CMR $400M pref)
    deal_cols = [PURPLE, BLUE, LTGREY, NAVY, TEAL, LTBLUE, GREEN, ORANGE]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    xd = np.arange(len(deals))
    bars = ax.bar(xd, deal_vals, width=0.58, color=deal_cols, alpha=0.92)
    for b, v in zip(bars, deal_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 0.12, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xd); ax.set_xticklabels(deals, fontsize=8.5)
    ax.set_ylim(0, 6.4)
    ax.set_ylabel("Transaction Value / Commitment ($B)", fontweight="bold", fontsize=10)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
    ax.set_title("Figure 7 - Stryker Landmark Platform Acquisitions & Strategic Alliances (2013–2026)",
                 fontweight="bold", fontsize=12, pad=10)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Stryker SEC Form 10-K filings (2013–2025) & Q3 2026 Form 10-Q Notes 7 & 12 (AVS $705M incl. milestones; CMR $400M pref equity).")
    generated.append(("chart_07_strategic_ma_history.png", "Company History & M&A",
                      "SYK SEC 10-K & Q3 2026 10-Q Notes 7 & 12"))
    save_fig(fig, "chart_07_strategic_ma_history.png")

    # ------------------------------------------------------------------
    # CHART 08: Addressable Market Opportunity (TAM ~$125B & SYK Share)
    # ------------------------------------------------------------------
    tams = ["MedSurg Inst.\n& Endoscopy", "Joint\nReplacement", "Vascular\n(VTE/Neuro/IVL)",
            "Trauma &\nExtremities", "Acute Care\nMedical/EMS", "Soft-Tissue\nRobotics (CMR)", "Ortho Robotics\n& Power Tools"]
    tam_b = [28.0, 21.0, 20.0, 18.0, 17.0, 12.0, 9.0]
    syk_b = [7.8, 4.7, 2.1, 4.2, 4.2, 0.0, 2.9]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xt = np.arange(len(tams))
    ax.bar(xt, tam_b, width=0.58, color=LTBLUE, alpha=0.55, label="Estimated 2026E Global TAM ($B) [ASSUMPTION]")
    ax.bar(xt, syk_b, width=0.58, color=NAVY, alpha=0.95, label="Stryker LTM Revenue Run-Rate ($B)")
    for i, (t, s) in enumerate(zip(tam_b, syk_b)):
        share = (s / t * 100) if t > 0 else 0
        ax.text(i, t + 0.5, f"${t:.0f}B\n({share:.0f}% SYK)", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#222222")
    ax.set_xticks(xt); ax.set_xticklabels(tams, fontsize=8.5)
    ax.set_ylim(0, 34)
    ax.set_ylabel("Market Size / Revenue ($B)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 8 - Stryker Addressable Market Sizing (~$125B Total TAM) & Current Penetration Runway",
                 fontweight="bold", fontsize=11.5, pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Gabelli Funds MedTech Report (Apr 2025), Stryker Q3 2026 10-Q, internal TAM estimates [ASSUMPTION].")
    generated.append(("chart_08_tam_and_penetration.png", "Market Opportunity (TAM)",
                      "Task 1 TAM analysis & Q3 2026 10-Q"))
    save_fig(fig, "chart_08_tam_and_penetration.png")

    # ------------------------------------------------------------------
    # CHART 09: Gross Margin & Operating Margin Expansion (GAAP vs. Non-GAAP)
    # ------------------------------------------------------------------
    gm = [v * 100 for v in row_vals(is_ws, 10, ann_cols)]
    gaap_opm = [v * 100 for v in row_vals(is_ws, 17, ann_cols)]
    adj_opm = [v * 100 for v in row_vals(is_ws, 39, ann_cols)]
    adj_ebm = [v * 100 for v in row_vals(is_ws, 43, ann_cols)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.5))
    ax1.plot(x, gm, color=NAVY, marker="o", lw=2.2, label="GAAP Gross Margin (%)")
    for i, v in enumerate(gm):
        ax1.text(x[i], v + 0.35, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.0)
    ax1.set_ylim(60, 70)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, rotation=35, ha="right", fontsize=8.5)
    ax1.set_ylabel("Gross Margin (%)", fontweight="bold")
    ax1.set_title("GAAP Gross Margin Trajectory", fontweight="bold", fontsize=10.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(x, adj_ebm, color=TEAL, marker="s", lw=2.0, label="Adj. EBITDA Margin (%)")
    ax2.plot(x, adj_opm, color=BLUE, marker="o", lw=2.2, label="Non-GAAP Adj. Operating Margin (%)")
    ax2.plot(x, gaap_opm, color=ORANGE, marker="^", lw=2.0, ls="--", label="GAAP Operating Margin (%)")
    for i in [0, 2, 3, 5, 8]:
        ax2.text(x[i], adj_opm[i] + 0.6, f"{adj_opm[i]:.1f}%", ha="center", fontsize=7.8, color=BLUE, fontweight="bold")
        ax2.text(x[i], gaap_opm[i] - 1.5, f"{gaap_opm[i]:.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.axvline(2.5, color=GREY, ls="--", lw=1.0)
    ax2.set_ylim(13, 35)
    ax2.set_xticks(x); ax2.set_xticklabels(ann_labels, rotation=35, ha="right", fontsize=8.5)
    ax2.set_ylabel("Margin (% of Net Sales)", fontweight="bold")
    ax2.set_title("GAAP vs. Non-GAAP Margin Expansion", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 9 - Gross, Operating & EBITDA Margin Profile: GAAP vs. Non-GAAP Reconciliation (FY2023A–FY2031E)",
                 fontweight="bold", fontsize=11.5, y=1.02)
    add_source(fig, "Stryker FY2025 10-K, Q4 2025 & Q3 2026 Earnings Releases, Income Statement tab [ASSUMPTION].")
    generated.append(("chart_09_margins_gaap_vs_nongaap.png", "Financial Analysis",
                      "SYK Income Statement tab (GAAP & Non-GAAP separated)"))
    save_fig(fig, "chart_09_margins_gaap_vs_nongaap.png")

    # ------------------------------------------------------------------
    # CHART 10: GAAP vs. Adjusted Diluted EPS Compounding (FY23A–FY31E)
    # ------------------------------------------------------------------
    gaap_eps = row_vals(is_ws, 28, ann_cols)
    adj_eps = row_vals(is_ws, 41, ann_cols)
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    w = 0.36
    b1 = ax.bar(x - w/2, gaap_eps, width=w, color=LTBLUE, label="GAAP Diluted EPS ($/sh)")
    b2 = ax.bar(x + w/2, adj_eps, width=w, color=NAVY, label="Non-GAAP Adjusted Diluted EPS ($/sh)")
    for i in range(len(ann_labels)):
        ax.text(x[i] - w/2, gaap_eps[i] + 0.35, f"${gaap_eps[i]:.2f}", ha="center", va="bottom", fontsize=7.5, color="#333333")
        ax.text(x[i] + w/2, adj_eps[i] + 0.35, f"${adj_eps[i]:.2f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax.set_ylim(0, max(adj_eps) * 1.18)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold", fontsize=10)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_title("Figure 10 - GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2023A–FY2031E)",
                 fontweight="bold", fontsize=12, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Stryker FY2025 10-K, Q3 2026 Earnings Release (FY26E guidance $14.80-$14.90), Income Statement tab [ASSUMPTION].")
    generated.append(("chart_10_eps_gaap_vs_adjusted.png", "Financial Analysis",
                      "SYK Income Statement tab"))
    save_fig(fig, "chart_10_eps_gaap_vs_adjusted.png")

    # ------------------------------------------------------------------
    # CHART 11: Operating Expense Structure (RD&E vs. SG&A % of Sales)
    # ------------------------------------------------------------------
    rde_pct = [r / s * 100 for r, s in zip(row_vals(is_ws, 11, ann_cols), revs)]
    sga_pct = [g / s * 100 for g, s in zip(row_vals(is_ws, 12, ann_cols), revs)]
    amort_pct = [a / s * 100 for a, s in zip(row_vals(is_ws, 13, ann_cols), revs)]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.plot(x, sga_pct, color=NAVY, marker="o", lw=2.2, label="GAAP SG&A (% of Sales)")
    ax.plot(x, rde_pct, color=GREEN, marker="s", lw=2.0, label="RD&E (% of Sales)")
    ax.plot(x, amort_pct, color=ORANGE, marker="^", lw=1.8, ls="--", label="Intangible Amortization (% of Sales)")
    for i in [0, 2, 3, 5, 8]:
        ax.text(x[i], sga_pct[i] + 0.7, f"{sga_pct[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(x[i], rde_pct[i] + 0.7, f"{rde_pct[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
        ax.text(x[i], amort_pct[i] - 1.5, f"{amort_pct[i]:.1f}%", ha="center", fontsize=8, color=ORANGE)
    ax.axvline(2.5, color=GREY, ls="--", lw=1.0)
    ax.set_ylim(0, 41)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("% of Consolidated Net Sales", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_title("Figure 11 - Operating Expense Leverage: SG&A, RD&E & Intangible Amortization (% of Sales)",
                 fontweight="bold", fontsize=11.5, pad=10)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Stryker FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION].")
    generated.append(("chart_11_opex_leverage.png", "Financial Analysis",
                      "SYK Income Statement tab"))
    save_fig(fig, "chart_11_opex_leverage.png")

    # ------------------------------------------------------------------
    # CHART 12: Free Cash Flow Generation & FCF Margin (FY23A–FY31E)
    # ------------------------------------------------------------------
    cfo = row_vals(cf_ws, 21, ann_cols)
    capex = [-v for v in row_vals(cf_ws, 24, ann_cols)]
    fcf = row_vals(cf_ws, 31, ann_cols)
    fcf_m = [v * 100 for v in row_vals(cf_ws, 32, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    ax1.bar(x - 0.18, cfo, width=0.36, color=LTBLUE, label="Operating Cash Flow (CFO, $M)")
    ax1.bar(x + 0.18, fcf, width=0.36, color=NAVY, label="Levered Free Cash Flow ($M)")
    for i, v in enumerate(fcf):
        ax1.text(x[i] + 0.18, v + 180, f"${v/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax1.set_ylim(0, max(cfo) * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.set_ylabel("Cash Flow ($M)", fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=GREEN, marker="o", lw=2.2, label="FCF Margin (% Sales)")
    for i, v in enumerate(fcf_m):
        ax2.text(x[i], v + 0.7, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax2.set_ylim(10, 28)
    ax2.set_ylabel("Levered FCF Margin (%)", fontweight="bold", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.grid(False)
    ax1.set_title("Figure 12 - Operating Cash Flow, Levered Free Cash Flow & FCF Margin (FY2023A–FY2031E)",
                  fontweight="bold", fontsize=11.5, pad=10)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_source(fig, "Stryker FY2025 10-K, Q3 2026 10-Q, Cash Flow Statement tab [ASSUMPTION].")
    generated.append(("chart_12_free_cash_flow.png", "Financial Analysis",
                      "SYK Cash Flow Statement tab"))
    save_fig(fig, "chart_12_free_cash_flow.png")

    # ------------------------------------------------------------------
    # CHART 13: Deleveraging & Balance Sheet Trajectory (Gross Debt, Cash, Net Debt/EBITDA)
    # ------------------------------------------------------------------
    gdebt = row_vals(bs_ws, 47, ann_cols)
    cash = row_vals(bs_ws, 6, ann_cols)
    nd_eb = row_vals(bs_ws, 49, ann_cols)
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    ax1.bar(x - 0.18, gdebt, width=0.35, color=ORANGE, alpha=0.88, label="Total Gross Debt ($M)")
    ax1.bar(x + 0.18, cash, width=0.35, color=TEAL, alpha=0.88, label="Cash & Equivalents ($M)")
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax1.set_ylim(0, max(max(gdebt), max(cash)) * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.set_ylabel("Debt & Cash ($M)", fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x, nd_eb, color=NAVY, marker="D", lw=2.2, label="Net Debt / GAAP EBITDA (x)")
    ax2.axhline(0, color="#444444", ls=":", lw=0.9)
    for i, v in enumerate(nd_eb):
        ax2.text(x[i], v + 0.12, f"{v:.2f}x", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_ylim(-1.0, 2.8)
    ax2.set_ylabel("Net Leverage (x EBITDA)", fontweight="bold", color=NAVY)
    ax2.grid(False)
    ax1.set_title("Figure 13 - Post-Inari Balance Sheet Deleveraging & Cash Accumulation (FY2023A–FY2031E)",
                  fontweight="bold", fontsize=11.5, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_source(fig, "Stryker FY2025 10-K, Q3 2026 10-Q Note 8, Balance Sheet tab [ASSUMPTION].")
    generated.append(("chart_13_balance_sheet_deleveraging.png", "Balance Sheet & Liquidity",
                      "SYK Balance Sheet tab"))
    save_fig(fig, "chart_13_balance_sheet_deleveraging.png")

    # ------------------------------------------------------------------
    # CHART 14: Debt Maturity Schedule (Exact Q3 2026 10-Q Note 8)
    # ------------------------------------------------------------------
    mat_yrs = ["2027", "2028", "2029", "2030", "2031", "2032", "2034–36", "2043–50"]
    # Exact from Q3 2026 10-Q Table #49:
    # 2027: 499+850 = 1349 (+250 CP + 15 oth = 1614 -> show notes $1,349M + $265M CP/Other!)
    # 2028: 698+599+597+679 = 2573
    # 2029: 906+746 = 1652
    # 2030: 795+995+733 = 2523
    # 2031: 846
    # 2032: 901
    # 2034-36: 742+991+671 = 2404
    # 2043-50: 393+396+985+643 = 2417
    mat_vals = [1614, 2573, 1652, 2523, 846, 901, 2404, 2417]
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    xm = np.arange(len(mat_yrs))
    bars = ax.bar(xm, mat_vals, width=0.58, color=[ORANGE if i < 2 else NAVY for i in range(len(mat_yrs))], alpha=0.9)
    for b, v in zip(bars, mat_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 50, f"${v:,.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.set_xticks(xm); ax.set_xticklabels(mat_yrs, fontsize=9.5)
    ax.set_ylim(0, 3050)
    ax.set_ylabel("Principal Maturing ($M)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 14 - Senior Unsecured Notes & Short-Term Debt Maturity Profile (As of September 30, 2026)",
                 fontweight="bold", fontsize=11.5, pad=10)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Stryker Q3 2026 Form 10-Q Note 8 (Total Debt $14,930M; 2027 includes $265M commercial paper/other; weighted avg coupon 3.49%).")
    generated.append(("chart_14_debt_maturity_schedule.png", "Balance Sheet & Debt",
                      "SYK Q3 2026 Form 10-Q Note 8"))
    save_fig(fig, "chart_14_debt_maturity_schedule.png")

    # ------------------------------------------------------------------
    # CHART 15: Working Capital Efficiency (DSO, DIO, DPO)
    # ------------------------------------------------------------------
    dso = row_vals(bs_ws, 40, ann_cols)
    dio = row_vals(bs_ws, 41, ann_cols)
    dpo = row_vals(bs_ws, 42, ann_cols)
    ccc = [a + b - c for a, b, c in zip(dso, dio, dpo)]
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    ax.plot(x, dio, color=NAVY, marker="o", lw=2.0, label="DIO (Inventory Days)")
    ax.plot(x, ccc, color=ORANGE, marker="D", lw=2.2, label="Cash Conversion Cycle (Days)")
    ax.plot(x, dpo, color=GREEN, marker="s", lw=1.8, label="DPO (Payable Days)")
    ax.plot(x, dso, color=LTBLUE, marker="^", lw=1.8, label="DSO (Receivable Days)")
    for i in [0, 2, 5, 8]:
        ax.text(x[i], dio[i] + 5, f"{dio[i]:.0f}d", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(x[i], ccc[i] - 12, f"{ccc[i]:.0f}d", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
    ax.axvline(2.5, color=GREY, ls="--", lw=1.0)
    ax.set_ylim(30, 260)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Days", fontweight="bold")
    ax.set_title("Figure 15 - Working Capital Cycle: DIO, DSO, DPO & Cash Conversion Cycle (FY2023A–FY2031E)",
                 fontweight="bold", fontsize=11.5, pad=10)
    ax.legend(loc="center right", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Stryker FY2025 10-K, Q3 2026 10-Q, Balance Sheet tab [ASSUMPTION].")
    generated.append(("chart_15_working_capital_cycle.png", "Balance Sheet & Working Capital",
                      "SYK Balance Sheet tab"))
    save_fig(fig, "chart_15_working_capital_cycle.png")

    # ------------------------------------------------------------------
    # CHART 16: Bear / Base / Bull Scenario Revenue & Valuation Comparison
    # ------------------------------------------------------------------
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_rev31 = [34.03, 38.89, 42.48]
    sc_tgt = [278.26, 360.55, 431.33]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    xs = np.arange(3)
    b1 = ax1.bar(xs, sc_rev31, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    for b, v, cg in zip(b1, sc_rev31, ["5.0% CAGR", "7.7% CAGR", "9.5% CAGR"]):
        ax1.text(b.get_x() + b.get_width()/2, v + 0.8, f"${v:.1f}B\n({cg})", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(xs); ax1.set_xticklabels(sc_names, fontsize=9)
    ax1.set_ylim(0, 50)
    ax1.set_ylabel("FY2031E Net Sales ($B)", fontweight="bold")
    ax1.set_title("FY2031E Revenue by Scenario", fontweight="bold", fontsize=10.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(xs, sc_tgt, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    ax2.axhline(334.27, color="#333333", ls="--", lw=1.4, label="Current ($334.27)")
    for b, v in zip(b2, sc_tgt):
        ret = (v / 334.27 - 1) * 100
        ax2.text(b.get_x() + b.get_width()/2, v + 8, f"${v:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(xs); ax2.set_xticklabels(sc_names, fontsize=9)
    ax2.set_ylim(0, 510)
    ax2.set_ylabel("Blended 12M Target Price ($/sh)", fontweight="bold")
    ax2.set_title("Implied Target Price by Scenario", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 16 - Bear / Base / Bull Scenario Comparison (Probability-Weighted EV: $358.25/sh)",
                 fontweight="bold", fontsize=11.5, y=1.02)
    add_source(fig, "Stryker internal draft financial model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    generated.append(("chart_16_scenario_comparison.png", "Scenario Analysis",
                      "SYK Scenarios & Valuation Summary tabs"))
    save_fig(fig, "chart_16_scenario_comparison.png")

    # ------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth g — FLOAT FORMAT!)
    # ------------------------------------------------------------------
    wacc_ax = [float(dcf_ws.cell(r, 2).value) * 100 for r in range(72, 77)]
    tg_ax = [float(dcf_ws.cell(71, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(dcf_ws.cell(r, c).value) for c in range(3, 8)] for r in range(72, 77)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in tg_ax])
    fig, ax = plt.subplots(figsize=(8.0, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=334.27,
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
        annot_kws={"size": 9.5, "weight": "bold"}, ax=ax
    )
    # Highlight Base center cell (2, 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#000000", lw=2.5))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 17 (Core Chart 28) - DCF Sensitivity Heatmap: Implied Share Price ($/sh, Base = $352.84)",
                 fontweight="bold", fontsize=11.5, pad=12)
    plt.yticks(rotation=0)
    add_source(fig, "Internal draft DCF model (DCF tab live SUMPRODUCT sensitivity matrix; centered on WACC 8.35%, g 3.00%) [ASSUMPTION].")
    generated.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core Priority)",
                      "SYK DCF tab (5x5 live SUMPRODUCT sensitivity)"))
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")

    # ------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # ------------------------------------------------------------------
    pv_ufcf = float(dcf_ws["B49"].value) / 1000.0
    pv_tv = float(dcf_ws["B52"].value) / 1000.0
    ev_b = float(dcf_ws["B53"].value) / 1000.0
    gdebt_b = -float(dcf_ws["C13"].value) / 1000.0
    cash_b = float(dcf_ws["C16"].value) / 1000.0
    eq_b = float(dcf_ws["B60"].value) / 1000.0

    steps = ["PV of 5Y\nExplicit UFCF", "PV of\nTerminal Value", "Implied\nEnterprise Value",
             "Less: Gross\nDebt", "Plus: Cash &\nEquivalents", "Implied\nEquity Value"]
    vals_wf = [pv_ufcf, pv_tv, ev_b, gdebt_b, cash_b, eq_b]
    bottoms = [0, pv_ufcf, 0, ev_b + gdebt_b, ev_b + gdebt_b, 0]
    heights = [pv_ufcf, pv_tv, ev_b, abs(gdebt_b), cash_b, eq_b]
    wf_cols = [LTBLUE, BLUE, NAVY, RED, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xw = np.arange(len(steps))
    bars = ax.bar(xw, heights, bottom=bottoms, width=0.56, color=wf_cols, alpha=0.92, edgecolor="#333333", lw=0.6)
    for i, (h, bot, raw) in enumerate(zip(heights, bottoms, vals_wf)):
        top = bot + h
        lbl = f"${raw:,.1f}B" if raw >= 0 else f"-${abs(raw):,.1f}B"
        if i == 5:
            lbl += f"\n(${float(dcf_ws['B62'].value):.2f}/sh)"
        ax.text(i, top + 3.0, lbl, ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xw); ax.set_xticklabels(steps, fontsize=9)
    ax.set_ylim(0, ev_b * 1.18)
    ax.set_ylabel("Value ($ Billions)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_title("Figure 18 (Chart 29) - Base Case DCF Enterprise-to-Equity Value Bridge (Perpetuity Growth Method)",
                 fontweight="bold", fontsize=11.5, pad=10)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Internal draft DCF model (DCF tab; WACC 8.35%, g 3.00%, 384.59M TSM diluted shares) [ASSUMPTION].")
    generated.append(("chart_29_dcf_value_bridge.png", "Valuation Analysis",
                      "SYK DCF tab"))
    save_fig(fig, "chart_29_dcf_value_bridge.png")

    # ------------------------------------------------------------------
    # CHART 30: Peer Valuation Benchmarking (EV/LTM EBITDA & NTM P/E)
    # ------------------------------------------------------------------
    peer_rows = list(range(6, 14)) + [20]
    p_tks = [str(comps_ws.cell(r, 2).value) for r in peer_rows]
    p_ev_eb = [float(comps_ws.cell(r, 13).value) for r in peer_rows]
    p_pe = [float(comps_ws.cell(r, 14).value) for r in peer_rows]
    med_eb = float(comps_ws["M16"].value)
    med_pe = float(comps_ws["N16"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    # Sort by EV/EBITDA
    ord1 = np.argsort(p_ev_eb)
    t1 = [p_tks[i] for i in ord1]; v1 = [p_ev_eb[i] for i in ord1]
    c1 = [ORANGE if t == "SYK" else NAVY for t in t1]
    ax1.barh(range(len(t1)), v1, color=c1, alpha=0.9)
    ax1.axvline(med_eb, color=RED, ls="--", lw=1.3, label=f"Peer Median ({med_eb:.1f}x)")
    for i, v in enumerate(v1):
        ax1.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(range(len(t1))); ax1.set_yticklabels(t1, fontweight="bold", fontsize=9)
    ax1.set_xlim(0, max(v1) * 1.18)
    ax1.set_xlabel("EV / LTM EBITDA (x)", fontweight="bold")
    ax1.set_title("EV / LTM EBITDA Comparison", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ord2 = np.argsort(p_pe)
    t2 = [p_tks[i] for i in ord2]; v2 = [p_pe[i] for i in ord2]
    c2 = [ORANGE if t == "SYK" else BLUE for t in t2]
    ax2.barh(range(len(t2)), v2, color=c2, alpha=0.9)
    ax2.axvline(med_pe, color=RED, ls="--", lw=1.3, label=f"Peer Median ({med_pe:.1f}x)")
    for i, v in enumerate(v2):
        ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_yticks(range(len(t2))); ax2.set_yticklabels(t2, fontweight="bold", fontsize=9)
    ax2.set_xlim(0, max(v2) * 1.18)
    ax2.set_xlabel("NTM P/E (x)", fontweight="bold")
    ax2.set_title("Forward NTM P/E Comparison", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 19 (Chart 30) - Large-Cap MedTech Peer Trading Multiples (SYK Highlighted in Orange)",
                 fontweight="bold", fontsize=11.5, y=1.02)
    add_source(fig, "Yahoo Finance market data (close Nov 27, 2026); Comparable Companies tab.")
    generated.append(("chart_30_peer_multiples_comparison.png", "Valuation Analysis (Comps)",
                      "Comparable Companies tab / Yahoo Finance (2026-11-27)"))
    save_fig(fig, "chart_30_peer_multiples_comparison.png")

    # ------------------------------------------------------------------
    # CHART 31: Peer Profitability vs. Valuation Scatter (EBITDA Margin vs. EV/EBITDA)
    # ------------------------------------------------------------------
    p_ebm = [float(comps_ws.cell(r, 11).value) * 100 for r in peer_rows]
    p_mcap = [float(comps_ws.cell(r, 4).value) / 1000.0 for r in peer_rows]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    for tk, em, mult, mc in zip(p_tks, p_ebm, p_ev_eb, p_mcap):
        is_syk = (tk == "SYK")
        ax.scatter(em, mult, s=max(90, min(650, mc * 1.8)), color=ORANGE if is_syk else NAVY,
                   alpha=0.88 if is_syk else 0.72, edgecolors="#222222", lw=1.2 if is_syk else 0.7, zorder=4 if is_syk else 3)
        ax.annotate(tk, (em, mult), xytext=(6, 5), textcoords="offset points",
                    fontsize=9, fontweight="bold", color=ORANGE if is_syk else "#222222")
    # Linear trend line across peers
    z = np.polyfit(p_ebm[:-1], p_ev_eb[:-1], 1)
    x_line = np.linspace(min(p_ebm) - 1, max(p_ebm) + 1, 50)
    ax.plot(x_line, np.poly1d(z)(x_line), color=GREY, ls="--", lw=1.2, label="Peer Regression Trend")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 20 (Chart 31) - MedTech Peer Positioning: EBITDA Margin vs. EV/EBITDA Multiple (Bubble Size = Market Cap)",
                 fontweight="bold", fontsize=11, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Yahoo Finance market data (close Nov 27, 2026); Comparable Companies tab.")
    generated.append(("chart_31_peer_margin_vs_multiple_scatter.png", "Valuation Analysis (Comps)",
                      "Comparable Companies tab / Yahoo Finance (2026-11-27)"))
    save_fig(fig, "chart_31_peer_margin_vs_multiple_scatter.png")

    # ------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field (Valuation Summary Tab)
    # ------------------------------------------------------------------
    ff_rows = [11, 10, 8, 9, 6, 7, 12]
    ff_lbls = [
        "52-Week Trading Range*",
        "Comps: NTM EV/Revenue*",
        "Comps: NTM EV/Adj. EBITDA (25%)",
        "Comps: NTM Adj. P/E (25%)",
        "DCF: Perpetuity Growth (30%)",
        "DCF: Exit EV/EBITDA Mult (20%)",
        "Blended 12M Target Range",
    ]
    lows = [float(vs_ws.cell(r, 2).value) for r in ff_rows]
    bases = [float(vs_ws.cell(r, 3).value) for r in ff_rows]
    highs = [float(vs_ws.cell(r, 4).value) for r in ff_rows]
    ff_cols = [LTGREY, LTGREY, TEAL, BLUE, NAVY, PURPLE, GREEN]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    yf = np.arange(len(ff_lbls))
    for i, (lo, ba, hi, col) in enumerate(zip(lows, bases, highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.86, edgecolor="#222222", lw=0.6)
        ax.scatter(ba, i, color="white", edgecolors="#111111", s=45, zorder=5)
        ax.text(lo - 4, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#333333")
        ax.text(hi + 4, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#333333")
    ax.axvline(334.27, color=RED, ls="--", lw=1.8, label="Current Price: $334.27 (2026-11-27)")
    ax.axvline(361.00, color="#000000", ls="-", lw=1.9, label="12M Price Target: $361.00 (+8.0%, HOLD)")
    ax.set_xlim(235, 465)
    ax.set_yticks(yf); ax.set_yticklabels(ff_lbls, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Implied Equity Value per Diluted Share ($)", fontweight="bold", fontsize=10)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_title("Figure 21 (Core Chart 32) - Stryker Valuation Football Field (*Reference Only, 0% Weight)",
                 fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_source(fig, "Internal draft model (Valuation Summary tab); Yahoo Finance 52-week range (2026-11-27) [ASSUMPTION].")
    generated.append(("chart_32_valuation_football_field.png", "Valuation Summary (Core Priority)",
                      "SYK Valuation Summary tab"))
    save_fig(fig, "chart_32_valuation_football_field.png")

    # Verify all generated PNGs with Pillow and write chart_index.txt
    lines = [
        "STRYKER CORPORATION (NYSE: SYK) — CHART INDEX (300 DPI PNGs)",
        "Generated: 2026-11-28 | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 78,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, sec, src) in enumerate(generated, 1):
        p = OUT_DIR / fname
        im = Image.open(p)
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:2d}. {fname:46s} | {im.size[0]}x{im.size[1]}px | {kb:6.1f} KB | Section: {sec} | Source: {src}")
        im.close()

    lines += [
        "",
        "OMITTED CATALOG CHARTS (Disclosed per No-Fabrication Rule):",
        "- Customer Cohort / LTV-CAC / NRR Charts (chart_09, chart_19, chart_20): Omitted because Stryker is a diversified medical device manufacturer selling via hospital/ASC capital and procedural consumables rather than SaaS subscription cohorts; customer-level cohort metrics are not disclosed in SEC Form 10-K/10-Q filings.",
        "- Historical 5Y Forward Multiple Time Series (chart_34) & Sell-Side Target Distribution (chart_35): Omitted because historical daily consensus forward multiple series and individual broker target distributions are paid institutional feed datasets (FactSet/Bloomberg) not available from free primary feeds.",
        "- Precedent M&A Transactions Chart: Omitted because Stryker ($128B+ market cap) is a strategic acquirer rather than a takeover target (Precedents assigned 0% weight).",
    ]
    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated {len(generated)} charts at 300 DPI and wrote {idx_path}")


if __name__ == "__main__":
    generate_all()
