#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Generator for The Coca-Cola Company (NYSE: KO)
Reads verified cached values directly from KO_Financial_Model_2026-11-28.xlsx (data_only=True)
and 5-year market CSVs (through 2026-11-27).
"""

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

MODEL_PATH = Path("research/companies/KO/models/KO_Financial_Model_2026-11-28.xlsx")
DATA_DIR = Path("research/companies/KO/data")
OUT_DIR = Path("research/companies/KO/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
CRIMSON = "#C00000"
GREEN = "#38761D"
ORANGE = "#ED7D31"
GRAY = "#7F7F7F"
DARK_GRAY = "#404040"
GOLD = "#BF9000"
TEAL = "#2B7A78"


def save_fig(fig, filename, source_text):
    fig.text(0.06, 0.012, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify readability & resolution
    with Image.open(out) as im:
        w, h = im.size
    kb = out.stat().st_size / 1024
    print(f"  [OK] {filename:48s} | {w}x{h}px | {kb:6.1f} KB")
    return out


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    inc = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    # Annual columns (exclude LTM stub col F for clean annual time series: C=23A, D=24A, E=25A, G=26E, H=27E, I=28E, J=29E, K=30E)
    ann_cols = ["C", "D", "E", "G", "H", "I", "J", "K"]
    ann_labels = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    # Extended 10Y labels including verified FY21A & FY22A XBRL actuals
    ext_labels = ["FY21A", "FY22A"] + ann_labels

    # Pull annual model series
    rev_ann = [inc[f"{c}6"].value for c in ann_cols]
    rev_ext = [38655.0, 43004.0] + rev_ann
    rev_gr_ext = [None, (43004/38655-1)*100] + [(rev_ext[i]/rev_ext[i-1]-1)*100 for i in range(2, len(rev_ext))]

    gm_ext = [23298/38655*100, 25004/43004*100] + [inc[f"{c}10"].value*100 for c in ann_cols]
    ebit_m_ext = [10308/38655*100, 10909/43004*100] + [inc[f"{c}15"].value*100 for c in ann_cols]
    ebitda_m_ext = [(10308+1452)/38655*100, (10909+1260)/43004*100] + [inc[f"{c}18"].value*100 for c in ann_cols]

    eps_ext = [2.25, 2.19] + [inc[f"{c}33"].value for c in ann_cols]
    dps_ext = [1.68, 1.76] + [inc[f"{c}35"].value for c in ann_cols]

    cfo_ext = [12625.0, 11018.0] + [cf[f"{c}13"].value for c in ann_cols]
    capex_ext = [1367.0, 1484.0] + [-cf[f"{c}15"].value for c in ann_cols]
    fcf_ext = [12625.0-1367.0, 11018.0-1484.0] + [cf[f"{c}29"].value for c in ann_cols]

    index_entries = []

    def reg(num, fname, title, section, source):
        index_entries.append((num, fname, title, section, source))

    print("Generating 18 publication-grade 300 DPI PNG charts for KO...")

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Stock Price Performance (KO vs. S&P 500 & PEP)
    # -------------------------------------------------------------------------
    ko_df = pd.read_csv(DATA_DIR / "ko_history_5y.csv", index_col=0)
    pep_df = pd.read_csv(DATA_DIR / "pep_history_5y.csv", index_col=0)
    sp_df = pd.read_csv(DATA_DIR / "sp500_history_5y.csv", index_col=0)
    for d in (ko_df, pep_df, sp_df):
        d.index = pd.to_datetime(d.index, utc=True).tz_convert(None)
    cutoff = ko_df.index.max() - pd.Timedelta(days=730)
    ko2 = ko_df.loc[ko_df.index >= cutoff, "Close"]
    pep2 = pep_df.loc[pep_df.index >= cutoff, "Close"]
    sp2 = sp_df.loc[sp_df.index >= cutoff, "Close"]
    df_p = pd.concat([ko2, pep2, sp2], axis=1, keys=["KO", "PEP", "SP500"]).dropna()
    idx_df = df_p / df_p.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.4), gridspec_kw={"height_ratios": [3.2, 1.0]}, sharex=True)
    ax1.plot(df_p.index, df_p["KO"], color=CRIMSON, lw=2.2, label=f"KO Price (${df_p['KO'].iloc[-1]:.2f})")
    ax1.axhline(80.00, color=NAVY, ls="--", lw=1.4, label="12M Price Target ($80.00)")
    ax1.fill_between(df_p.index, df_p["KO"].min()*0.95, df_p["KO"], color=CRIMSON, alpha=0.06)
    ax1.set_ylabel("KO Share Price ($)", fontweight="bold", color=CRIMSON)
    ax1.set_ylim(55, 108)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1b = ax1.twinx()
    ax1b.plot(idx_df.index, idx_df["SP500"], color=NAVY, lw=1.4, ls="-.", alpha=0.85, label=f"S&P 500 Rebased ({idx_df['SP500'].iloc[-1]-100:+.1f}%)")
    ax1b.plot(idx_df.index, idx_df["PEP"], color=GRAY, lw=1.3, ls=":", alpha=0.85, label=f"PepsiCo Rebased ({idx_df['PEP'].iloc[-1]-100:+.1f}%)")
    ax1b.set_ylabel("Indexed Performance (24M Ago = 100)", fontweight="bold", color=NAVY)
    ax1b.grid(False)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax1b.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax1.set_title("Figure 1 — The Coca-Cola Company (KO) 24-Month Share Price vs. S&P 500 & PepsiCo", fontsize=12, fontweight="bold", pad=10)
    ax1.spines["top"].set_visible(False)

    vol2 = ko_df.loc[df_p.index, "Volume"] / 1e6
    ax2.bar(df_p.index, vol2, color=LIGHT_BLUE, alpha=0.75, width=2.0)
    ax2.set_ylabel("Vol (M)", fontsize=9, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    src = "Yahoo Finance / NYSE daily closing prices through November 27, 2026; internal draft target price."
    save_fig(fig, "chart_01_stock_price_performance.png", src)
    reg(1, "chart_01_stock_price_performance.png", "KO 24-Month Share Price vs. S&P 500 & PepsiCo", "Page 1 Summary", src)

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Net Revenue & YoY Growth (FY21A-FY30E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(ext_labels))
    bar_colors = [NAVY]*5 + [BLUE]*5
    bars = ax1.bar(x, [r/1000 for r in rev_ext], width=0.58, color=bar_colors, alpha=0.9, label="Consolidated Revenue ($B)")
    ax1.axvline(4.5, color=DARK_GRAY, ls="--", lw=1.1)
    ax1.text(4.65, 60.5, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GRAY, style="italic")
    ax1.annotate("CCBA Africa\nRefranchising\n(-8% A&D)", xy=(6, rev_ext[6]/1000), xytext=(5.5, 55.8),
                 arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.2), fontsize=8, fontweight="bold", color=CRIMSON, ha="center")
    for idx, b in enumerate(bars):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.8, f"${rev_ext[idx]/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, 66)
    ax1.set_ylabel("Net Operating Revenues ($B)", fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ext_labels, fontsize=9)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    valid_x = x[1:]
    valid_g = rev_gr_ext[1:]
    ax2.plot(valid_x, valid_g, color=CRIMSON, marker="o", lw=2.0, markersize=5, label="YoY Revenue Growth (%)")
    ax2.axhline(0, color=GRAY, lw=0.7, ls=":")
    for xi, gi in zip(valid_x, valid_g):
        off = 1.1 if gi >= 0 else -2.1
        ax2.text(xi, gi+off, f"{gi:+.1f}%", ha="center", fontsize=7.8, color=CRIMSON, fontweight="bold")
    ax2.set_ylim(-10, 20)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=CRIMSON)
    ax2.grid(False)
    ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=False, fontsize=9)
    ax1.set_title("Figure 2 — Consolidated Net Operating Revenues & YoY Growth (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    src = "KO FY2025 10-K, SEC XBRL (FY21–FY25A), Q3 2026 10-Q, internal Base Case draft model (FY26E–FY30E [ASSUMPTION])."
    save_fig(fig, "chart_02_revenue_and_growth.png", src)
    reg(2, "chart_02_revenue_and_growth.png", "Consolidated Net Operating Revenues & YoY Growth", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Operating Segment — Stacked Area
    # -------------------------------------------------------------------------
    seg_names = ["North America", "EMEA", "Latin America", "Asia Pacific", "Bottling Investments"]
    seg_series = {}
    for idx, nm in enumerate(seg_names):
        r = 6 + idx
        seg_series[nm] = [rm[f"{c}{r}"].value / 1000.0 for c in ann_cols]

    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    x = np.arange(len(ann_labels))
    pal = [NAVY, BLUE, TEAL, LIGHT_BLUE, ORANGE]
    ax.stackplot(x, *seg_series.values(), labels=list(seg_series.keys()), colors=pal, alpha=0.88)
    ax.axvline(2.5, color=DARK_GRAY, ls="--", lw=1.2)
    ax.text(2.6, 54.0, "Projected (Post-CCBA FY27E+) →", fontsize=8.5, color=DARK_GRAY, style="italic")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Third-Party Revenue ($B)", fontweight="bold")
    ax.set_ylim(0, 62)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 3 — Third-Party Net Revenue by Operating Segment (FY2023A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    src = "KO FY2025 10-K Note 20, Q3 2026 10-Q Note 18, internal Base Case model (excludes Corporate ~$0.15B) [ASSUMPTION]."
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", src)
    reg(3, "chart_03_revenue_by_product_stacked_area.png", "Third-Party Net Revenue by Operating Segment (Stacked Area)", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar
    # -------------------------------------------------------------------------
    us_vals = [rm[f"{c}32"].value / 1000.0 for c in ann_cols]
    intl_vals = [rm[f"{c}33"].value / 1000.0 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(ann_labels))
    ax.bar(x, us_vals, width=0.58, label="United States", color=NAVY)
    ax.bar(x, intl_vals, width=0.58, bottom=us_vals, label="International", color=LIGHT_BLUE)
    for i in range(len(ann_labels)):
        tot = us_vals[i] + intl_vals[i]
        us_pct = us_vals[i] / tot * 100
        ax.text(i, us_vals[i]/2, f"{us_pct:.0f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        ax.text(i, us_vals[i]+intl_vals[i]/2, f"{100-us_pct:.0f}%", ha="center", va="center", color="#111111", fontsize=8.5, fontweight="bold")
        ax.text(i, tot+0.8, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(2.5, color=DARK_GRAY, ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Net Operating Revenues ($B)", fontweight="bold")
    ax.set_ylim(0, 65)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 4 — Net Operating Revenues by Geography: United States vs. International", fontsize=12, fontweight="bold", pad=12)
    src = "KO FY2025 10-K Note 3 (Disaggregated Revenues) & internal Base Case draft model [ASSUMPTION]."
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", src)
    reg(4, "chart_04_revenue_by_geography_stacked_bar.png", "Net Operating Revenues by Geography (Stacked Bar)", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 05: Concentrate vs. Finished Product Mix Evolution
    # -------------------------------------------------------------------------
    conc_pct = [rm[f"{c}44"].value * 100 for c in ann_cols]
    fin_pct = [rm[f"{c}45"].value * 100 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_labels))
    ax.bar(x, conc_pct, width=0.56, label="Concentrate Operations (High-Margin Royalties)", color=NAVY)
    ax.bar(x, fin_pct, width=0.56, bottom=conc_pct, label="Finished Product Operations (Bottling, fairlife, Costa)", color=ORANGE, alpha=0.85)
    for i in range(len(ann_labels)):
        ax.text(i, conc_pct[i]/2, f"{conc_pct[i]:.1f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        ax.text(i, conc_pct[i]+fin_pct[i]/2, f"{fin_pct[i]:.1f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
    ax.axvline(2.5, color=DARK_GRAY, ls="--", lw=1.1)
    ax.annotate("Post-CCBA Step-Up\nto ~67% Concentrate", xy=(4, 66.6), xytext=(4.8, 82),
                arrowprops=dict(arrowstyle="->", color="white", lw=1.3), fontsize=8.5, fontweight="bold", color="white", ha="center")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Share of Consolidated Revenue (%)", fontweight="bold")
    ax.set_ylim(0, 108)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 5 — Structural Mix Shift: Concentrate vs. Finished Product Operations", fontsize=12, fontweight="bold", pad=12)
    src = "KO FY2025 10-K Note 3 & internal Base Case model reflecting Nov 27, 2026 CCBA refranchising [ASSUMPTION]."
    save_fig(fig, "chart_05_concentrate_vs_finished_mix.png", src)
    reg(5, "chart_05_concentrate_vs_finished_mix.png", "Concentrate vs. Finished Product Revenue Mix Evolution", "Company 101", src)

    # -------------------------------------------------------------------------
    # CHART 06: Segment Operating Margins (FY2025A vs. 9M 2026A)
    # -------------------------------------------------------------------------
    segs_m = ["Latin America", "EMEA", "Asia Pacific", "North America", "Bottling Inv.", "Consolidated"]
    m_25 = [59.1, 39.7, 38.3, 25.9, 7.4, 28.7]   # FY2025A GAAP (Note: NA depressed by fairlife charges; BI = 7.4%)
    m_9m26 = [61.5, 42.1, 39.8, 32.3, 10.4, 34.4]  # 9M 2026A GAAP (Q3 2026 10-Q Note 18)
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    y = np.arange(len(segs_m))
    h = 0.36
    ax.barh(y + h/2, m_25, h, label="FY2025A GAAP Op. Margin", color=LIGHT_BLUE)
    ax.barh(y - h/2, m_9m26, h, label="9M 2026A GAAP Op. Margin", color=NAVY)
    for i in range(len(segs_m)):
        ax.text(m_25[i]+0.8, y[i]+h/2, f"{m_25[i]:.1f}%", va="center", fontsize=8.5, color=DARK_GRAY)
        ax.text(m_9m26[i]+0.8, y[i]-h/2, f"{m_9m26[i]:.1f}%", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_yticks(y)
    ax.set_yticklabels(segs_m, fontsize=9.5, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(0, 72)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlabel("Operating Margin (%)", fontweight="bold")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 6 — Segment GAAP Operating Margin Comparison (FY2025A vs. 9M 2026A)", fontsize=12, fontweight="bold", pad=12)
    src = "KO FY2025 10-K Note 20 & Q3 2026 10-Q Note 18 (FY25 North America reflects $960M fairlife earnout charges)."
    save_fig(fig, "chart_06_segment_operating_margins.png", src)
    reg(6, "chart_06_segment_operating_margins.png", "Segment GAAP Operating Margin Comparison (FY25A vs 9M26A)", "Company 101", src)

    # -------------------------------------------------------------------------
    # CHART 10: Profitability Trajectory (Gross, Operating & EBITDA Margins)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(ext_labels))
    ax.plot(x, gm_ext, color=NAVY, marker="o", lw=2.3, label="Gross Margin (%)")
    ax.plot(x, ebitda_m_ext, color=TEAL, marker="s", lw=2.1, label="GAAP EBITDA Margin (%)")
    ax.plot(x, ebit_m_ext, color=CRIMSON, marker="^", lw=2.1, label="GAAP Operating (EBIT) Margin (%)")
    ax.axvline(4.5, color=DARK_GRAY, ls="--", lw=1.1)
    ax.text(4.65, 67.8, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GRAY, style="italic")
    for idx in (0, 3, 4, 6, 9):
        ax.text(idx, gm_ext[idx]+1.3, f"{gm_ext[idx]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(idx, ebit_m_ext[idx]-2.6, f"{ebit_m_ext[idx]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=CRIMSON)
    ax.annotate("FY24 fairlife\nCharge ($4.2B)", xy=(3, ebit_m_ext[3]), xytext=(2.1, 14.5),
                arrowprops=dict(arrowstyle="->", color=GRAY), fontsize=8, color=DARK_GRAY, ha="center")
    ax.set_xticks(x)
    ax.set_xticklabels(ext_labels, fontsize=9)
    ax.set_ylim(10, 72)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Net Revenue)", fontweight="bold")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 7 — Profitability Expansion: Gross, EBITDA & GAAP EBIT Margins (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    src = "KO FY2025 10-K, SEC XBRL (FY21–FY25A), internal Base Case model (FY26E–FY30E [ASSUMPTION])."
    save_fig(fig, "chart_10_gross_and_operating_margins.png", src)
    reg(7, "chart_10_gross_and_operating_margins.png", "Gross, EBITDA & GAAP Operating Margin Expansion", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 11: Diluted EPS & 64-Year Dividend Aristocrat Trajectory
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(ext_labels))
    w = 0.36
    b1 = ax.bar(x - w/2, eps_ext, w, color=NAVY, label="GAAP Diluted EPS ($)")
    b2 = ax.bar(x + w/2, dps_ext, w, color=CRIMSON, alpha=0.85, label="Dividends Per Share ($ — 64-Yr Streak)")
    ax.axvline(4.5, color=DARK_GRAY, ls="--", lw=1.1)
    for i in range(len(ext_labels)):
        ax.text(x[i]-w/2, eps_ext[i]+0.08, f"${eps_ext[i]:.2f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
        ax.text(x[i]+w/2, dps_ext[i]+0.08, f"${dps_ext[i]:.2f}", ha="center", va="bottom", fontsize=7.5, color=CRIMSON)
    ax.set_xticks(x)
    ax.set_xticklabels(ext_labels, fontsize=9)
    ax.set_ylim(0, 5.2)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax.set_ylabel("Per-Share Amount (USD)", fontweight="bold")
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 8 — GAAP Diluted EPS & Dividend King Payout Trajectory (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    src = "KO FY2025 10-K, Feb 2026 Board Dividend Increase ($2.12/sh), internal Base Case model [ASSUMPTION]."
    save_fig(fig, "chart_11_eps_and_dividend_aristocrat.png", src)
    reg(8, "chart_11_eps_and_dividend_aristocrat.png", "GAAP Diluted EPS & Dividend King Trajectory", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 12: Cash Flow Normalization (CFO, CapEx & Levered FCF)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(ext_labels))
    w = 0.36
    ax.bar(x - w/2, [v/1000 for v in cfo_ext], w, color=LIGHT_BLUE, label="Cash from Operations (CFO, $B)")
    ax.bar(x + w/2, [v/1000 for v in fcf_ext], w, color=NAVY, label="Levered Free Cash Flow (FCF, $B)")
    ax.plot(x, [v/1000 for v in capex_ext], color=ORANGE, marker="D", lw=2.0, markersize=5, label="Capital Expenditures ($B)")
    ax.axvline(4.5, color=DARK_GRAY, ls="--", lw=1.1)
    ax.annotate("IRS $6.0B Deposit (2024)\n& fairlife $6.1B Earnout (2025)", xy=(3.5, 5.3), xytext=(3.1, 16.5),
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.2), fontsize=8.3, fontweight="bold", color=CRIMSON, ha="center")
    for i in (0, 2, 4, 5, 7, 9):
        ax.text(x[i]+w/2, fcf_ext[i]/1000+0.4, f"${fcf_ext[i]/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ext_labels, fontsize=9)
    ax.set_ylim(0, 22)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylabel("USD Billions ($B)", fontweight="bold")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 9 — Operating Cash Flow, CapEx & Free Cash Flow Normalization (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    src = "KO FY2025 10-K, Q3 2026 10-Q (LTM FCF $14.3B), internal Base Case model [ASSUMPTION]."
    save_fig(fig, "chart_12_free_cash_flow_and_conversion.png", src)
    reg(9, "chart_12_free_cash_flow_and_conversion.png", "Operating Cash Flow, CapEx & FCF Normalization", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    scens = ["Bear Case\n(25% Prob)", "Base Case\n(50% Prob)", "Bull Case\n(25% Prob)"]
    rev30 = [51.38, 57.14, 61.16]
    ebit30 = [17.83, 21.09, 23.85]
    x = np.arange(3)
    w = 0.35
    ax1.bar(x - w/2, rev30, w, color=NAVY, label="FY2030E Revenue ($B)")
    ax1.bar(x + w/2, ebit30, w, color=TEAL, label="FY2030E EBIT ($B)")
    for i in range(3):
        ax1.text(x[i]-w/2, rev30[i]+1.0, f"${rev30[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax1.text(x[i]+w/2, ebit30[i]+1.0, f"${ebit30[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax1.set_xticks(x)
    ax1.set_xticklabels(scens, fontsize=9)
    ax1.set_ylim(0, 72)
    ax1.set_ylabel("USD Billions ($B)", fontweight="bold")
    ax1.set_title("FY2030E Operating Scale by Scenario", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    tgt_px = [66.00, 80.00, 93.00]
    cols_s = [CRIMSON, NAVY, GREEN]
    bars = ax2.bar(x, tgt_px, width=0.5, color=cols_s, alpha=0.88)
    ax2.axhline(97.40, color=CRIMSON, ls="--", lw=1.6, label="Current Price ($97.40)")
    for i, b in enumerate(bars):
        ret = (tgt_px[i]/97.40 - 1)*100
        ax2.text(b.get_x()+b.get_width()/2, tgt_px[i]+1.5, f"${tgt_px[i]:.0f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(x)
    ax2.set_xticklabels(scens, fontsize=9)
    ax2.set_ylim(0, 115)
    ax2.set_ylabel("Blended Target Price ($/sh)", fontweight="bold")
    ax2.set_title("Implied Target Price vs. Current ($97.40)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 10 — Bear / Base / Bull Scenario Operating & Valuation Comparison", fontsize=12, fontweight="bold", y=1.01)
    src = "Internal KO 9-tab Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION]; NYSE close Nov 27, 2026."
    save_fig(fig, "chart_14_scenario_comparison.png", src)
    reg(10, "chart_14_scenario_comparison.png", "Bear / Base / Bull Scenario Comparison", "Scenario Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 15: Equity-Method Investments — Book Carrying vs. Quoted Market Value
    # -------------------------------------------------------------------------
    inv_names = ["Monster Beverage\n(21%)", "CCEP\n(18%)", "Coca-Cola FEMSA\n(28%)", "Coca-Cola HBC\n(22%)", "Other Public\n(CCBJH/CCI/Andina)"]
    book_v = [5.593, 3.926, 2.236, 1.391, 0.853]
    mkt_v = [15.659, 7.163, 5.543, 4.051, 1.870]
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    x = np.arange(len(inv_names))
    w = 0.36
    ax.bar(x - w/2, book_v, w, color=LIGHT_BLUE, label="Balance Sheet Carrying Value ($14.0B Total)")
    ax.bar(x + w/2, mkt_v, w, color=NAVY, label="Quoted Market Fair Value ($34.3B Total)")
    for i in range(len(inv_names)):
        ax.text(x[i]-w/2, book_v[i]+0.3, f"${book_v[i]:.1f}B", ha="center", fontsize=8, color=DARK_GRAY)
        ax.text(x[i]+w/2, mkt_v[i]+0.3, f"${mkt_v[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(inv_names, fontsize=9)
    ax.set_ylim(0, 18.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylabel("Value ($B)", fontweight="bold")
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 11 — Publicly Traded Equity-Method Stakes: +$20.3B Unrealized Hidden Value", fontsize=12, fontweight="bold", pad=12)
    src = "KO FY2025 Form 10-K Note 6 (Equity Method Investments, quoted fair values as of Dec 31, 2025; excl. $6.2B non-public investees)."
    save_fig(fig, "chart_15_equity_method_investments_value.png", src)
    reg(11, "chart_15_equity_method_investments_value.png", "Equity-Method Investments Carrying vs. Market Value", "Company 101 / Valuation", src)

    # -------------------------------------------------------------------------
    # CHART 16: IRS Transfer Pricing Litigation — Cash & Valuation Swing Analysis
    # -------------------------------------------------------------------------
    irs_cases = ["Full KO Victory\n(11th Cir. Reversal)", "Model Base Case\n(50/50 Expected Value)", "Partial Settlement /\nBrazil-Only Relief", "Full IRS Victory\n(2007–9M26 Applied)"]
    irs_net = [6.589, -4.400, -7.500, -15.400]
    irs_cols = [GREEN, NAVY, ORANGE, CRIMSON]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    y = np.arange(len(irs_cases))
    ax.barh(y, irs_net, height=0.52, color=irs_cols, alpha=0.88)
    ax.axvline(0, color=DARK_GRAY, lw=1.1)
    for i, v in enumerate(irs_net):
        ps = v * 1000 / 4320.6
        if v >= 0:
            ax.text(v + 0.4, i, f"+${v:.1f}B (+${ps:.2f}/sh)", va="center", ha="left", fontsize=9, fontweight="bold", color=GREEN)
        else:
            ax.text(v - 0.4, i, f"-${abs(v):.1f}B (-${abs(ps):.2f}/sh)", va="center", ha="right", fontsize=9, fontweight="bold", color=irs_cols[i])
    ax.set_yticks(y)
    ax.set_yticklabels(irs_cases, fontsize=9.5, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(-22.5, 13.5)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_xlabel("Incremental Net Cash Impact Beyond $6.0B Deposit Already Paid ($B)", fontweight="bold")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 12 — IRS Transfer Pricing Appeal (11th Cir.): Binary Cash & Equity Value Impact", fontsize=12, fontweight="bold", pad=12)
    src = "KO Q3 2026 Form 10-Q Note 11 ($6.6B deposit+interest vs. $15.4B incremental 2010–9M26 exposure); internal scenario estimates [ASSUMPTION]."
    save_fig(fig, "chart_16_irs_tax_dispute_scenarios.png", src)
    reg(12, "chart_16_irs_tax_dispute_scenarios.png", "IRS Transfer Pricing Dispute Cash & Per-Share Swing", "Risk & Valuation", src)

    # -------------------------------------------------------------------------
    # CHART 26: Long-Term Debt Maturity Schedule (FY2025 10-K Note 11)
    # -------------------------------------------------------------------------
    mat_yrs = ["2026", "2027", "2028", "2029", "2030", "2031+ (Thereafter)"]
    # Exact from 10-K Note 11: 1822, 4817, 2923, 2955, 3411; total gross LT face ~44,559 -> 2031+ = 44559 - 15928 = 28631
    mat_vals = [1.822, 4.817, 2.923, 2.955, 3.411, 28.631]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    x = np.arange(len(mat_yrs))
    cols_m = [CRIMSON if i == 1 else (NAVY if i < 5 else LIGHT_BLUE) for i in range(6)]
    bars = ax.bar(x, mat_vals, width=0.55, color=cols_m, alpha=0.9)
    for i, b in enumerate(bars):
        ax.text(b.get_x()+b.get_width()/2, mat_vals[i]+0.5, f"${mat_vals[i]:.2f}B", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.annotate("$15.9B maturing 2026–2030\n(Avg legacy rate 3.3% vs.\n~5.65% marginal refinancing)", xy=(1, 4.82), xytext=(2.4, 18.0),
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.2), fontsize=8.8, fontweight="bold", color=CRIMSON, ha="center")
    ax.set_xticks(x)
    ax.set_xticklabels(mat_yrs, fontsize=9.5)
    ax.set_ylim(0, 33)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylabel("Principal Maturing ($B)", fontweight="bold")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 13 — Long-Term Debt Maturity Profile (As of Dec 31, 2025, Excl. Fair Value Adj.)", fontsize=12, fontweight="bold", pad=12)
    src = "KO FY2025 Form 10-K Note 11 (Debt and Borrowing Arrangements; weighted-average effective rate 3.3%)."
    save_fig(fig, "chart_26_debt_maturity_profile.png", src)
    reg(13, "chart_26_debt_maturity_profile.png", "Long-Term Debt Maturity Schedule", "Balance Sheet & Risk", src)

    # -------------------------------------------------------------------------
    # CHART 27: Principal Shareowners & Institutional Ownership (2026 DEF 14A)
    # -------------------------------------------------------------------------
    own_lbls = ["Berkshire Hathaway\n(400.0M sh)", "The Vanguard Group\n(370.7M sh)", "BlackRock, Inc.\n(313.2M sh)", "Other Institutional\n(~2,050M sh)", "Retail & Insiders\n(~1,168M sh)"]
    own_pcts = [9.29, 8.61, 7.28, 47.62, 27.20]
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    y = np.arange(len(own_lbls))
    ax.barh(y, own_pcts, height=0.55, color=[CRIMSON, NAVY, BLUE, LIGHT_BLUE, GRAY], alpha=0.9)
    for i, v in enumerate(own_pcts):
        ax.text(v + 0.8, i, f"{v:.2f}%", va="center", fontsize=9.5, fontweight="bold")
    ax.set_yticks(y)
    ax.set_yticklabels(own_lbls, fontsize=9.5)
    ax.invert_yaxis()
    ax.set_xlim(0, 56)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlabel("Percent of Common Shares Outstanding (%)", fontweight="bold")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 14 — Principal Shareowners & Institutional Ownership Structure", fontsize=12, fontweight="bold", pad=12)
    src = "KO 2026 Definitive Proxy Statement (Form DEF 14A, filed March 16, 2026); Berkshire Hathaway holds 400.0M shares since 1994."
    save_fig(fig, "chart_27_ownership_structure.png", src)
    reg(14, "chart_27_ownership_structure.png", "Principal Shareowners & Ownership Structure", "Governance", src)

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC vs. g)
    # -------------------------------------------------------------------------
    wacc_vals = [dcf.cell(r, 2).value * 100 for r in range(81, 86)]
    g_vals = [dcf.cell(80, c).value * 100 for c in range(3, 8)]
    mat = np.array([[float(dcf.cell(r, c).value) for c in range(3, 8)] for r in range(81, 86)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(8.2, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=80.0,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    # Highlight center cell (2,2) with dark navy border
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 15 — DCF 5×5 Sensitivity Heatmap: Implied Share Price ($/sh, Perpetuity Method)", fontsize=11.8, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    src = "Internal KO DCF Model (DCF!B80:G85 live SUMPRODUCT formulas); Base center cell = $72.98 vs. Current $97.40 [ASSUMPTION]."
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", src)
    reg(15, "chart_28_dcf_sensitivity_heatmap.png", "DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth)", "Valuation", src)

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
    # -------------------------------------------------------------------------
    wf_labels = ["PV of 5Y\nUFCFs", "PV of\nTerminal Val.", "Implied\nEV", "Less:\nGross Debt", "Less:\nNCI", "Plus: Cash\n& Mkt Sec", "Plus: Equity\nInvestments", "Less: IRS\nTax Adj.", "Implied\nEquity Val."]
    pv_exp = dcf["C51"].value / 1000.0
    pv_tv = dcf["C52"].value / 1000.0
    ev_v = dcf["C53"].value / 1000.0
    debt_v = dcf["C54"].value / 1000.0
    nci_v = dcf["C56"].value / 1000.0
    cash_v = dcf["C57"].value / 1000.0
    eqi_v = dcf["C58"].value / 1000.0
    irs_v = dcf["C59"].value / 1000.0
    eq_v = dcf["C61"].value / 1000.0

    vals_wf = [pv_exp, pv_tv, ev_v, debt_v, nci_v, cash_v, eqi_v, irs_v, eq_v]
    is_tot = [False, False, True, False, False, False, False, False, True]
    bottoms = []
    running = 0.0
    colors_wf = []
    for v, tot in zip(vals_wf, is_tot):
        if tot:
            bottoms.append(0.0)
            colors_wf.append(NAVY)
        else:
            if v >= 0:
                bottoms.append(running)
                running += v
                colors_wf.append(GREEN if len(bottoms) > 3 else BLUE)
            else:
                running += v
                bottoms.append(running)
                colors_wf.append(CRIMSON)
    heights = [abs(v) for v in vals_wf]

    fig, ax = plt.subplots(figsize=(9.6, 5.0))
    x = np.arange(len(wf_labels))
    ax.bar(x, heights, bottom=bottoms, width=0.58, color=colors_wf, alpha=0.9)
    for i, (v, h, b) in enumerate(zip(vals_wf, heights, bottoms)):
        top = b + h
        lbl = f"${v:,.1f}B" if is_tot[i] else f"{v:+,.1f}B"
        ax.text(i, top + 6, lbl, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK_GRAY)
    ax.set_xticks(x)
    ax.set_xticklabels(wf_labels, fontsize=8.5)
    ax.set_ylim(0, 365)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylabel("USD Billions ($B)", fontweight="bold")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title(f"Figure 16 — DCF Enterprise-to-Equity Value Bridge Waterfall (Base Implied: ${dcf['C63'].value:.2f}/sh)", fontsize=12, fontweight="bold", pad=12)
    src = "Internal KO DCF Model (DCF tab; Q3 2026 BS items, $38.0B equity-method FV, -$4.4B prob.-weighted IRS adj.) [ASSUMPTION]."
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", src)
    reg(16, "chart_29_dcf_value_bridge_waterfall.png", "DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation", src)

    # -------------------------------------------------------------------------
    # CHART 30: Trading Comparables — Operating Margin vs. EV/EBITDA & NTM P/E
    # -------------------------------------------------------------------------
    comp_tickers = ["PEP", "KDP", "MNST", "CELH", "CCEP", "MDLZ", "PG", "KO"]
    comp_om = [cc.cell(r, 9).value*100 for r in range(6, 13)] + [cc.cell(20, 9).value*100]
    comp_eve = [cc.cell(r, 11).value for r in range(6, 13)] + [cc.cell(20, 11).value]
    comp_fpe = [cc.cell(r, 12).value for r in range(6, 13)] + [cc.cell(20, 12).value]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
    for i, t in enumerate(comp_tickers):
        is_ko = (t == "KO")
        ax1.scatter(comp_om[i], comp_eve[i], s=140 if is_ko else 75, color=CRIMSON if is_ko else NAVY,
                    edgecolors="black" if is_ko else "white", lw=1.2, zorder=5)
        dx, dy = (0.7, -1.3) if t == "MNST" else (0.7, 0.4)
        ax1.annotate(t, (comp_om[i]+dx, comp_eve[i]+dy), fontsize=8.8, fontweight="bold" if is_ko else "normal", color=CRIMSON if is_ko else DARK_GRAY)
    # Trendline on peers
    z = np.polyfit(comp_om[:-1], comp_eve[:-1], 1)
    xs = np.linspace(12, 33, 50)
    ax1.plot(xs, np.polyval(z, xs), color=GRAY, ls="--", lw=1.2, label="Peer Regression")
    ax1.set_xlabel("Operating Margin (%)", fontweight="bold")
    ax1.set_ylabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax1.set_xlim(11, 35)
    ax1.set_ylim(9, 31)
    ax1.set_title("Operating Margin vs. EV/EBITDA", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    order = np.argsort(comp_fpe)
    t_ord = [comp_tickers[i] for i in order]
    pe_ord = [comp_fpe[i] for i in order]
    c_ord = [CRIMSON if t == "KO" else (LIGHT_BLUE if t != "PG" else NAVY) for t in t_ord]
    y = np.arange(len(t_ord))
    ax2.barh(y, pe_ord, height=0.58, color=c_ord, alpha=0.9)
    med_pe = cc["L16"].value
    ax2.axvline(med_pe, color=DARK_GRAY, ls="--", lw=1.3, label=f"Peer Median ({med_pe:.1f}x)")
    for i, v in enumerate(pe_ord):
        ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold" if t_ord[i] == "KO" else "normal")
    ax2.set_yticks(y)
    ax2.set_yticklabels(t_ord, fontsize=9, fontweight="bold")
    ax2.set_xlim(0, 39)
    ax2.set_xlabel("NTM P/E Multiple (x)", fontweight="bold")
    ax2.set_title("NTM P/E Peer Benchmarking", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — Comparable Companies Benchmarking: Margin Quality vs. Trading Multiples", fontsize=12, fontweight="bold", y=1.01)
    src = "Yahoo Finance market data as of Nov 27, 2026 & KO Comparable Companies model tab."
    save_fig(fig, "chart_30_comps_margin_vs_multiple.png", src)
    reg(17, "chart_30_comps_margin_vs_multiple.png", "Comparable Companies Margin vs. Multiples Benchmarking", "Valuation", src)

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field ($/share)
    # -------------------------------------------------------------------------
    ff_methods = [
        "DCF — Perpetuity Growth\n(35% Weight)",
        "DCF — Exit EV/EBITDA\n(25% Weight)",
        "Trading Comps — NTM EV/EBITDA\n(20% Weight)",
        "Trading Comps — NTM P/E\n(20% Weight)",
        "52-Week Trading Range\n(0% Weight — Ref.)",
    ]
    ff_lows = [vs.cell(r, 3).value for r in range(6, 11)]
    ff_mids = [vs.cell(r, 4).value for r in range(6, 11)]
    ff_highs = [vs.cell(r, 5).value for r in range(6, 11)]
    curr_px = vs["D15"].value
    tgt_px_val = vs["D16"].value

    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    y_pos = np.arange(len(ff_methods))
    ff_cols = [NAVY, BLUE, TEAL, GREEN, GRAY]
    for i, (m, lo, mid, hi) in enumerate(zip(ff_methods, ff_lows, ff_mids, ff_highs)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=ff_cols[i], alpha=0.82)
        if i < 4:
            ax.plot(mid, i, "o", color="white", markersize=6.5, markeredgecolor="black", markeredgewidth=1.0, zorder=6)
        ax.text(lo - 0.9, i, f"${lo:.2f}", va="center", ha="right", fontsize=9, fontweight="bold", color=DARK_GRAY,
                bbox=dict(facecolor="white", edgecolor="none", pad=1.0, alpha=0.85))
        ax.text(hi + 0.9, i, f"${hi:.2f}", va="center", ha="left", fontsize=9, fontweight="bold", color=DARK_GRAY,
                bbox=dict(facecolor="white", edgecolor="none", pad=1.0, alpha=0.85))

    ax.axvline(curr_px, color=CRIMSON, ls="--", lw=2.0, label=f"Current Price: ${curr_px:.2f} (Nov 27, 2026)")
    ax.axvline(tgt_px_val, color="#000000", ls="-", lw=2.0, label=f"12M Blended Target: ${tgt_px_val:.2f} (-17.9% / SELL)")
    ax.set_xlim(54, 112)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_methods, fontsize=9.5, fontweight="bold")
    ax.invert_yaxis()
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price (USD)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 18 — Valuation Football Field: Multi-Methodology Fair Value Range ($/share)", fontsize=12, fontweight="bold", pad=28)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    src = "Internal KO Valuation Summary tab (KO_Financial_Model_2026-11-28.xlsx); NYSE closing price Nov 27, 2026."
    save_fig(fig, "chart_32_valuation_football_field.png", src)
    reg(18, "chart_32_valuation_football_field.png", "Valuation Football Field (Multi-Methodology Range)", "Valuation", src)

    # -------------------------------------------------------------------------
    # WRITE chart_index.txt
    # -------------------------------------------------------------------------
    lines = [
        "THE COCA-COLA COMPANY (NYSE: KO) — CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — INTERNAL ANALYST REVIEW ONLY",
        f"Total Generated Charts: {len(index_entries)}",
        "=" * 90,
        "",
        "GENERATED CHARTS (SEQUENTIAL REPORT FIGURE MAPPING):",
    ]
    for num, fname, title, section, src in index_entries:
        lines.append(f"Figure {num:02d} | {fname}")
        lines.append(f"          Title:   {title}")
        lines.append(f"          Section: {section}")
        lines.append(f"          Source:  {src}")
        lines.append("")

    lines += [
        "=" * 90,
        "OMITTED OPTIONAL CATALOG CHARTS (DISCLOSURE-DRIVEN — NO FABRICATION RULE):",
        "- chart_09 (Customer Segmentation by Retail Account): KO does not disclose individual retailer revenue shares in Form 10-K beyond aggregate sales to equity-method bottlers ($19,044M in FY2025).",
        "- chart_19 / chart_20 (SaaS Cohort Retention / Unit Economics LTV/CAC): Not applicable to a consumer staples beverage franchisor.",
        "- chart_23 (R&D Intensity): KO does not report standalone R&D expense on the Consolidated Statement of Income.",
        "- chart_35 (Detailed Wall Street Broker Distribution): Individual sell-side broker target distributions require a paid consensus feed (FactSet/Bloomberg).",
    ]
    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines))
    print(f"\nWrote {idx_path} ({len(index_entries)} verified charts)")


if __name__ == "__main__":
    main()
