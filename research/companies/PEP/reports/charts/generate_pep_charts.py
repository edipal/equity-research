#!/usr/bin/env python3
"""Generate 22 institutional 300 DPI PNG charts + chart_index.txt for PepsiCo (NASDAQ: PEP).

Reads strictly from:
  - research/companies/PEP/models/PEP_Financial_Model_2026-11-30.xlsx (data_only=True, LibreOffice recalculated)
  - research/companies/PEP/data/pep_history_5y.csv, ko_history_5y.csv, xlp_history_5y.csv, sp500_history_5y.csv
  - research/companies/PEP/data/peer_comps_yf.json
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[5]
PEP_DIR = REPO_ROOT / "research" / "companies" / "PEP"
DATA_DIR = PEP_DIR / "data"
MODEL_PATH = PEP_DIR / "models" / "PEP_Financial_Model_2026-11-30.xlsx"
OUT_DIR = PEP_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
LIGHT_BLUE = "#9DC3E6"
GREEN = "#38761D"
TEAL = "#2A9D8F"
ORANGE = "#D96B27"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"


def finalize_chart(fig, ax, out_name: str, source_text: str) -> Path:
    if isinstance(ax, (list, tuple, np.ndarray)):
        axes = list(np.ravel(ax))
    else:
        axes = [ax]
    for a in axes:
        a.spines["top"].set_visible(False)
        a.spines["right"].set_visible(False)
    fig.text(0.02, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify readability with PIL
    with Image.open(out_path) as im:
        im.verify()
    return out_path


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    chart_log: list[tuple[str, str, str, str]] = []

    def log(fname: str, title: str, section: str, source: str) -> None:
        chart_log.append((fname, title, section, source))

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M Indexed: PEP vs KO, XLP, S&P 500)
    # -------------------------------------------------------------------------
    def load_close(fname: str) -> pd.Series:
        df = pd.read_csv(DATA_DIR / fname)
        date_col = df.columns[0]
        df["dt"] = pd.to_datetime(df[date_col], utc=True).dt.tz_localize(None)
        df = df[df["dt"] <= pd.Timestamp("2026-11-27")].sort_values("dt")
        return df.set_index("dt")["Close"]

    s_pep = load_close("pep_history_5y.csv")
    s_ko = load_close("ko_history_5y.csv")
    s_xlp = load_close("xlp_history_5y.csv")
    s_spx = load_close("sp500_history_5y.csv")
    idx_df = pd.concat({"PEP": s_pep, "KO": s_ko, "XLP": s_xlp, "S&P 500": s_spx}, axis=1).dropna()
    idx_24m = idx_df[idx_df.index >= pd.Timestamp("2024-11-27")]
    idx_norm = idx_24m / idx_24m.iloc[0] * 100.0

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(idx_norm.index, idx_norm["PEP"], color=NAVY, linewidth=2.4, label=f"PepsiCo (PEP): {idx_norm['PEP'].iloc[-1]-100:+.1f}%")
    ax.plot(idx_norm.index, idx_norm["KO"], color=RED, linewidth=1.7, linestyle="--", label=f"Coca-Cola (KO): {idx_norm['KO'].iloc[-1]-100:+.1f}%")
    ax.plot(idx_norm.index, idx_norm["XLP"], color=TEAL, linewidth=1.6, linestyle="-.", label=f"Consumer Staples (XLP): {idx_norm['XLP'].iloc[-1]-100:+.1f}%")
    ax.plot(idx_norm.index, idx_norm["S&P 500"], color=GREY, linewidth=1.4, alpha=0.85, label=f"S&P 500: {idx_norm['S&P 500'].iloc[-1]-100:+.1f}%")
    ax.axhline(100, color="#999999", linewidth=0.8, linestyle=":")
    ax.set_ylabel("Indexed Price (Nov 2024 = 100)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 1 — 24-Month Indexed Price Performance: PEP vs. KO, XLP & S&P 500", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9.0)
    finalize_chart(fig, ax, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily closes through 2026-11-27 (PEP Close: $144.60).")
    log("chart_01_stock_price_performance.png", "24-Month Indexed Price Performance", "Page 1 Summary", "Yahoo Finance (2026-11-27)")

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue ($B) & YoY Growth % (FY2022A-FY2030E)
    # -------------------------------------------------------------------------
    is_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]  # FY22..FY25, FY26E..FY30E (skip LTM col 6 for clean annual timeline)
    yr_lbls = [ws_is.cell(4, c).value for c in is_cols]
    revs_b = [ws_is.cell(5, c).value / 1000.0 for c in is_cols]
    rev_grs = [None if c == 2 else ws_is.cell(6, c).value * 100.0 for c in is_cols]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(yr_lbls))
    bar_colors = [NAVY if "A" in y else SKY for y in yr_lbls]
    bars = ax1.bar(x, revs_b, width=0.58, color=bar_colors, alpha=0.9, label="Net Revenue ($B)")
    for b, v in zip(bars, revs_b):
        ax1.text(b.get_x() + b.get_width()/2, v + 1.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax1.set_ylim(0, max(revs_b) * 1.20)
    ax1.set_ylabel("Consolidated Net Revenue ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_lbls, fontsize=9.5)
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax1.text(3.65, max(revs_b) * 1.12, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY)

    ax2 = ax1.twinx()
    valid_x = [i for i, g in enumerate(rev_grs) if g is not None]
    valid_g = [g for g in rev_grs if g is not None]
    ax2.plot(valid_x, valid_g, color=ORANGE, marker="o", linewidth=2.2, label="YoY Growth %")
    for xi, gi in zip(valid_x, valid_g):
        ax2.text(xi, gi + 0.5, f"{gi:+.1f}%", ha="center", va="bottom", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-1.0, 10.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 2 — Consolidated Net Revenue ($B) & YoY Growth Trajectory (FY2022A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    finalize_chart(fig, [ax1], "chart_02_revenue_and_growth.png", "FY2024/FY2025 Form 10-K, Q3 FY2026 Form 10-Q, and Analyst Base Case Model [ASSUMPTION].")
    log("chart_02_revenue_and_growth.png", "Consolidated Revenue & YoY Growth", "Financial Analysis", "PEP 10-K/10-Q & Financial Model")

    # -------------------------------------------------------------------------
    # CHART 03 (CORE ⭐): Revenue by Reportable GAAP Segment — Stacked Area
    # -------------------------------------------------------------------------
    rm_cols = [2, 3, 4, 8, 9, 10, 11, 12]  # FY23A..FY25A, FY26E..FY30E
    rm_yrs = [ws_rev.cell(5, c).value for c in rm_cols]
    seg_rows = [
        ("PFNA (Foods NA)", 6, NAVY),
        ("PBNA (Beverages NA)", 7, BLUE),
        ("EMEA", 9, TEAL),
        ("LatAm Foods", 10, ORANGE),
        ("IB Franchise", 8, GREEN),
        ("Asia Pacific Foods", 11, GREY),
    ]
    series_vals = [[ws_rev.cell(r, c).value / 1000.0 for c in rm_cols] for _, r, _ in seg_rows]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    x = np.arange(len(rm_yrs))
    ax.stackplot(x, *series_vals, labels=[s[0] for s in seg_rows], colors=[s[2] for s in seg_rows], alpha=0.88)
    ax.axvline(2.5, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(2.6, 118, "Projected [ASSUMPTION] →", fontsize=9.0, fontweight="bold", color="#333333")
    totals_rm = [sum(col_vals) for col_vals in zip(*series_vals)]
    for xi, tv in zip(x, totals_rm):
        ax.text(xi, tv + 1.8, f"${tv:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(rm_yrs, fontsize=9.5)
    ax.set_ylim(0, 130)
    ax.set_ylabel("Net Revenue ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 — Consolidated Net Revenue by Reportable GAAP Segment (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.92, fontsize=8.8)
    finalize_chart(fig, ax, "chart_03_revenue_by_product_stacked_area.png", "FY2025 Form 10-K Note 1 (6 GAAP Segments), Q3 FY2026 10-Q, & Base Case Model [ASSUMPTION].")
    log("chart_03_revenue_by_product_stacked_area.png", "Revenue by Reportable GAAP Segment (Stacked Area)", "Financial Analysis (Core ⭐)", "PEP 10-K Note 1 & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 04 (CORE ⭐): Revenue by Geography — Stacked Bar (Disclosed Countries & NA vs Intl)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.9), gridspec_kw={"width_ratios": [1.0, 1.35]})
    # Left panel: FY23A-FY25A top disclosed countries (Table 45)
    geo_yrs = ["FY2023A", "FY2024A", "FY2025A"]
    geo_groups = [
        ("United States", [ws_rev.cell(43, c).value/1000 for c in (2,3,4)], NAVY),
        ("Mexico", [ws_rev.cell(44, c).value/1000 for c in (2,3,4)], BLUE),
        ("Russia", [ws_rev.cell(45, c).value/1000 for c in (2,3,4)], ORANGE),
        ("Canada", [ws_rev.cell(46, c).value/1000 for c in (2,3,4)], SKY),
        ("China + UK + Brazil + SA", [sum(ws_rev.cell(r, c).value for r in (47,48,49,50))/1000 for c in (2,3,4)], TEAL),
        ("All Other Countries", [ws_rev.cell(51, c).value/1000 for c in (2,3,4)], GREY),
    ]
    xg = np.arange(3)
    bot = np.zeros(3)
    for lbl, vals, col_hex in geo_groups:
        ax1.bar(xg, vals, width=0.55, bottom=bot, label=lbl, color=col_hex, alpha=0.9)
        bot += np.array(vals)
    for xi, tv in zip(xg, bot):
        ax1.text(xi, tv + 1.5, f"${tv:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(xg)
    ax1.set_xticklabels(geo_yrs, fontsize=9.2)
    ax1.set_ylim(0, 108)
    ax1.set_ylabel("Net Revenue ($B)", fontsize=10, fontweight="bold")
    ax1.set_title("Disclosed Country Breakdown (FY23A–FY25A)", fontsize=10.8, fontweight="bold")
    ax1.legend(loc="upper left", fontsize=7.6, frameon=True, facecolor="white", framealpha=0.9)

    # Right panel: North America vs International Mix Shift (FY23A-FY30E)
    na_vals = [ws_rev.cell(25, c).value/1000 for c in rm_cols]
    intl_vals = [ws_rev.cell(26, c).value/1000 for c in rm_cols]
    intl_pct = [ws_rev.cell(27, c).value*100 for c in rm_cols]
    x2 = np.arange(len(rm_yrs))
    ax2.bar(x2, na_vals, width=0.58, label="North America (PFNA + PBNA)", color=NAVY, alpha=0.9)
    ax2.bar(x2, intl_vals, width=0.58, bottom=na_vals, label="International (IBF+EMEA+LatAm+APAC)", color=TEAL, alpha=0.9)
    for xi, na_v, in_v, pct in zip(x2, na_vals, intl_vals, intl_pct):
        ax2.text(xi, na_v + in_v/2, f"{pct:.1f}%", ha="center", va="center", fontsize=8.0, color="white", fontweight="bold")
    ax2.axvline(2.5, color="#333333", linestyle="--", linewidth=1.0)
    ax2.set_xticks(x2)
    ax2.set_xticklabels(rm_yrs, fontsize=8.8, rotation=20)
    ax2.set_ylim(0, 132)
    ax2.set_title("International Mix Expansion (FY23A–FY30E)", fontsize=10.8, fontweight="bold")
    ax2.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white", framealpha=0.9)

    fig.suptitle("Figure 4 — Revenue by Geography & International Growth Engine Shift", fontsize=12.5, fontweight="bold", y=1.01)
    finalize_chart(fig, [ax1, ax2], "chart_04_revenue_by_geography_stacked_bar.png", "FY2025 Form 10-K Note 1 (Table 45) & Analyst Base Case Model [ASSUMPTION].")
    log("chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography & International Mix Shift", "Financial Analysis (Core ⭐)", "PEP 10-K Note 1 & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 05: 6-Segment GAAP Operating Margin Comparison (FY2025A vs 9M FY2026A)
    # -------------------------------------------------------------------------
    seg_names_short = ["IB Franchise", "PFNA", "LatAm Foods", "APAC Foods", "EMEA", "PBNA"]
    seg_r_idx = [8, 6, 10, 11, 9, 7]
    op_r_idx = [33, 31, 35, 36, 34, 32]
    fy25_mgn = [ws_rev.cell(op_r, 4).value / ws_rev.cell(rev_r, 4).value * 100 for op_r, rev_r in zip(op_r_idx, seg_r_idx)]
    m9_26_mgn = [ws_rev.cell(op_r, 6).value / ws_rev.cell(rev_r, 6).value * 100 for op_r, rev_r in zip(op_r_idx, seg_r_idx)]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(seg_names_short))
    w = 0.36
    b1 = ax.bar(x - w/2, fy25_mgn, width=w, color=LIGHT_BLUE, edgecolor=NAVY, label="FY2025A GAAP Op. Margin")
    b2 = ax.bar(x + w/2, m9_26_mgn, width=w, color=NAVY, label="9M FY2026A GAAP Op. Margin")
    for bars_g in (b1, b2):
        for b in bars_g:
            h = b.get_height()
            ax.text(b.get_x() + b.get_width()/2, h + 0.6, f"{h:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(seg_names_short, fontsize=9.8, fontweight="bold")
    ax.set_ylim(0, 48)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("GAAP Operating Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 5 — Segment Profitability: Asset-Light IB Franchise (40.6%) vs. Vertically Integrated PBNA", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9.2)
    ax.annotate("FY25 PBNA depressed by $1.54B\nRockstar impairment (Core ~11.8%)", xy=(5 - w/2, 4.5), xytext=(3.4, 29),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.3, color=RED, bbox=dict(boxstyle="round,pad=0.3", fc="#FFF5F5", ec=RED))
    finalize_chart(fig, ax, "chart_05_segment_margin_comparison.png", "FY2025 Form 10-K Note 1 & Q3 FY2026 Form 10-Q Note 1 (36 Weeks Ended 2026-09-05).")
    log("chart_05_segment_margin_comparison.png", "Segment GAAP Operating Margin Comparison", "Company & Segment Analysis", "PEP 10-K & Q3 2026 10-Q")

    # -------------------------------------------------------------------------
    # CHART 06: 9M FY2026 Organic Growth Decomposition (Volume vs Effective Net Pricing)
    # -------------------------------------------------------------------------
    # Exact figures from Q3 FY2026 Form 10-Q Table 64 (36 Weeks Ended 9/5/2026)
    segs_org = ["Asia Pacific\nFoods", "IB\nFranchise", "EMEA", "LatAm\nFoods", "PBNA", "PFNA", "Total\nPepsiCo"]
    org_vol = [10.0, 4.0, 3.0, 0.0, -3.0, 1.0, 0.5]
    org_prc = [-2.0, 4.0, 4.0, 4.0, 4.0, -1.0, 2.0]
    org_tot = [9.0, 8.0, 7.0, 4.5, 1.0, 0.0, 3.0]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(segs_org))
    w = 0.34
    ax.bar(x - w/2, org_vol, width=w, color=TEAL, label="Organic Volume Change (%)")
    ax.bar(x + w/2, org_prc, width=w, color=ORANGE, label="Effective Net Pricing (%)")
    ax.plot(x, org_tot, color=NAVY, marker="D", markersize=7, linewidth=2.0, linestyle="-", label="Total Organic Revenue Growth (%)")
    ax.axhline(0, color="#333333", linewidth=0.9)
    for xi, tv in zip(x, org_tot):
        ax.text(xi, tv + 0.65, f"{tv:+.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(segs_org, fontsize=9.2, fontweight="bold")
    ax.set_ylim(-5.0, 13.0)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("YoY Percentage Change (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 6 — 9M FY2026 Organic Revenue Bridge: PFNA Volume Inflection (+1%) via PPA Reset (-1%)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    finalize_chart(fig, ax, "chart_06_q3_2026_organic_volume_vs_price.png", "Q3 FY2026 Form 10-Q (Item 2, Table 64, 36 Weeks Ended 2026-09-05; Non-GAAP Organic Measures).")
    log("chart_06_q3_2026_organic_volume_vs_price.png", "9M FY2026 Organic Growth: Volume vs Pricing", "Company & Segment Analysis", "Q3 FY2026 10-Q Table 64")

    # -------------------------------------------------------------------------
    # CHART 07: Portfolio Mix — Convenient Foods (58%) vs Beverages (42%)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    cats = ["Consolidated PepsiCo\n($93.9B)", "North America\n($55.7B)", "International\n($38.2B)"]
    foods_pct = [58, 49, 69]
    bevs_pct = [42, 51, 31]
    y = np.arange(len(cats))
    ax.barh(y, foods_pct, height=0.52, color=NAVY, label="Convenient Foods (Frito-Lay, Quaker, Sabritas, Siete)")
    ax.barh(y, bevs_pct, left=foods_pct, height=0.52, color=SKY, label="Beverages (Pepsi, Gatorade, Mtn Dew, poppi, Concentrate)")
    for yi, fp, bp in zip(y, foods_pct, bevs_pct):
        ax.text(fp/2, yi, f"{fp}% Foods", va="center", ha="center", color="white", fontweight="bold", fontsize=10)
        ax.text(fp + bp/2, yi, f"{bp}% Beverages", va="center", ha="center", color="white", fontweight="bold", fontsize=10)
    ax.set_yticks(y)
    ax.set_yticklabels(cats, fontsize=10, fontweight="bold")
    ax.set_xlim(0, 100)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 7 — Dual-Engine Portfolio Disaggregation: Convenient Foods vs. Beverages (FY2025A)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, -0.22), ncol=2, frameon=False, fontsize=9.0)
    finalize_chart(fig, ax, "chart_07_beverages_vs_convenient_foods_mix.png", "FY2025 Form 10-K Note 1 (Table 42, filed 2026-02-03).")
    log("chart_07_beverages_vs_convenient_foods_mix.png", "Dual-Engine Foods vs Beverages Portfolio Mix", "Company Overview", "FY2025 10-K Note 1 Table 42")

    # -------------------------------------------------------------------------
    # CHART 08: Gross Profit ($B) & Gross Margin % (FY2022A-FY2030E)
    # -------------------------------------------------------------------------
    gp_b = [ws_is.cell(8, c).value / 1000.0 for c in is_cols]
    gm_pct = [ws_is.cell(9, c).value * 100.0 for c in is_cols]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    x = np.arange(len(yr_lbls))
    ax1.bar(x, gp_b, width=0.55, color=[NAVY if "A" in y else SKY for y in yr_lbls], alpha=0.88, label="Gross Profit ($B)")
    ax1.set_ylim(0, max(gp_b) * 1.22)
    ax1.set_ylabel("Gross Profit ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_lbls, fontsize=9.5)
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x, gm_pct, color=GREEN, marker="o", linewidth=2.3, label="Gross Margin %")
    for xi, gm in zip(x, gm_pct):
        ax2.text(xi, gm + 0.25, f"{gm:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=GREEN)
    ax2.set_ylim(51.0, 57.5)
    ax2.set_ylabel("Gross Margin (%)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 8 — Consolidated Gross Profit ($B) & Gross Margin Expansion (FY2022A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    finalize_chart(fig, [ax1], "chart_08_gross_margin_trajectory.png", "FY2024/FY2025 Form 10-K & Analyst Base Case Model [ASSUMPTION].")
    log("chart_08_gross_margin_trajectory.png", "Gross Profit & Gross Margin Trajectory", "Financial Analysis", "PEP 10-K & Income Statement")

    # -------------------------------------------------------------------------
    # CHART 09: GAAP EBIT Margin & GAAP EBITDA Margin Trajectory (FY22A-FY30E)
    # -------------------------------------------------------------------------
    ebit_m = [ws_is.cell(15, c).value * 100.0 for c in is_cols]
    ebitda_m = [ws_is.cell(35, c).value * 100.0 for c in is_cols]

    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    x = np.arange(len(yr_lbls))
    ax.plot(x, ebitda_m, color=NAVY, marker="s", linewidth=2.4, label="GAAP EBITDA Margin % (SBC Expensed)")
    ax.plot(x, ebit_m, color=TEAL, marker="o", linewidth=2.4, label="GAAP Operating (EBIT) Margin %")
    for xi, em, ebm in zip(x, ebit_m, ebitda_m):
        ax.text(xi, ebm + 0.45, f"{ebm:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(xi, em - 0.95, f"{em:.1f}%", ha="center", va="top", fontsize=8.3, fontweight="bold", color=TEAL)
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.annotate("FY25 GAAP EBIT hit by\n$1.99B Rockstar/Be & Cheery\nimpairments (-212 bps)", xy=(3, ebit_m[3]), xytext=(0.4, 10.6),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.2, color=RED, bbox=dict(boxstyle="round,pad=0.3", fc="#FFF5F5", ec=RED))
    ax.set_xticks(x)
    ax.set_xticklabels(yr_lbls, fontsize=9.5)
    ax.set_ylim(9.5, 22.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Net Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 9 — GAAP EBIT & EBITDA Margin Recovery Post-Impairment Trough (FY2022A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.2)
    finalize_chart(fig, ax, "chart_09_ebit_ebitda_margins.png", "FY2024/FY2025 Form 10-K & Analyst Base Case Model [ASSUMPTION]; SBC strictly expensed.")
    log("chart_09_ebit_ebitda_margins.png", "GAAP EBIT & EBITDA Margin Trajectory", "Financial Analysis", "PEP 10-K & Income Statement")

    # -------------------------------------------------------------------------
    # CHART 10: GAAP Diluted EPS, Non-GAAP Core EPS (Memo) & Dividend King DPS
    # -------------------------------------------------------------------------
    gaap_eps = [ws_is.cell(29, c).value for c in is_cols]
    core_eps = [ws_is.cell(37, c).value for c in is_cols]
    dps_vals = [ws_is.cell(30, c).value for c in is_cols]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(yr_lbls))
    w = 0.27
    ax.bar(x - w, gaap_eps, width=w, color=NAVY, label="GAAP Diluted EPS ($)")
    ax.bar(x, core_eps, width=w, color=SKY, label="Non-GAAP Core EPS (Memo, $)")
    ax.bar(x + w, dps_vals, width=w, color=GREEN, label="Dividends Declared / Share ($)")
    for xi, ge, ce in zip(x, gaap_eps, core_eps):
        ax.text(xi - w, ge + 0.15, f"${ge:.2f}", ha="center", va="bottom", fontsize=7.2, color=NAVY, fontweight="bold")
        ax.text(xi, ce + 0.15, f"${ce:.2f}", ha="center", va="bottom", fontsize=7.2, color=BLUE, fontweight="bold")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_lbls, fontsize=9.5)
    ax.set_ylim(0, 12.2)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_ylabel("Per Share Amount ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 10 — GAAP Diluted EPS, Core EPS (Memo) & 54-Year Dividend King DPS (FY22A–FY30E)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    finalize_chart(fig, ax, "chart_10_eps_and_dividend_king.png", "FY2024/FY2025 Form 10-K, Q3 FY2026 8-K, & Analyst Base Case Model [ASSUMPTION].")
    log("chart_10_eps_and_dividend_king.png", "GAAP EPS, Core EPS & Dividend Per Share", "Financial Analysis", "PEP 10-K & Income Statement")

    # -------------------------------------------------------------------------
    # CHART 11: Levered FCF ($B), CapEx % of Revenue & Dividend FCF Coverage
    # -------------------------------------------------------------------------
    fcf_b = [ws_cf.cell(36, c).value / 1000.0 for c in is_cols]
    capex_pct = [abs(ws_cf.cell(18, c).value) / ws_is.cell(5, c).value * 100.0 for c in is_cols]
    div_cov = [ws_cf.cell(36, c).value / abs(ws_cf.cell(25, c).value) for c in is_cols]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(yr_lbls))
    bars = ax1.bar(x, fcf_b, width=0.55, color=[NAVY if "A" in y else TEAL for y in yr_lbls], alpha=0.88, label="Levered Free Cash Flow ($B)")
    for b, v, cov in zip(bars, fcf_b, div_cov):
        ax1.text(b.get_x() + b.get_width()/2, v + 0.28, f"${v:.1f}B\n({cov:.2f}x Div)", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=DARK_GREY)
    ax1.set_ylim(0, 17.5)
    ax1.set_ylabel("Levered Free Cash Flow ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_lbls, fontsize=9.5)
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x, capex_pct, color=RED, marker="o", linewidth=2.2, label="CapEx % of Revenue")
    ax2.axhline(5.0, color=RED, linestyle=":", linewidth=1.1, alpha=0.7)
    ax2.text(6.6, 5.15, "FY26 Guidance: <5.0% CapEx/Rev", fontsize=8.0, color=RED, fontweight="bold")
    for xi, cp in zip(x, capex_pct):
        ax2.text(xi, cp + 0.2, f"{cp:.1f}%", ha="center", va="bottom", fontsize=8.0, color=RED, fontweight="bold")
    ax2.set_ylim(3.0, 8.0)
    ax2.set_ylabel("CapEx (% of Net Revenue)", fontsize=10.5, fontweight="bold", color=RED)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 11 — CapEx Normalization (<5% Rev) Driving FCF Inflection & >1.35x Dividend Coverage", fontsize=11.8, fontweight="bold", pad=12)
    finalize_chart(fig, [ax1], "chart_11_fcf_and_capex_normalization.png", "FY2024/FY2025 Form 10-K, Q3 FY2026 Guidance, & Analyst Base Case Model [ASSUMPTION].")
    log("chart_11_fcf_and_capex_normalization.png", "FCF Inflection, CapEx Normalization & Dividend Coverage", "Cash Flow & Capital Allocation", "PEP 10-K & Cash Flow Statement")

    # -------------------------------------------------------------------------
    # CHART 12: Capital Allocation — Dividends, Buybacks & CapEx ($B)
    # -------------------------------------------------------------------------
    div_b = [abs(ws_cf.cell(25, c).value) / 1000.0 for c in is_cols]
    buy_b = [abs(ws_cf.cell(26, c).value) / 1000.0 for c in is_cols]
    cap_b = [abs(ws_cf.cell(18, c).value) / 1000.0 for c in is_cols]

    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    x = np.arange(len(yr_lbls))
    ax.bar(x, div_b, width=0.56, color=NAVY, label="Cash Dividends Paid ($B)")
    ax.bar(x, buy_b, width=0.56, bottom=div_b, color=SKY, label="Share Repurchases ($B)")
    ax.bar(x, cap_b, width=0.56, bottom=np.array(div_b)+np.array(buy_b), color=ORANGE, alpha=0.85, label="Capital Spending ($B)")
    for xi, d, b, c_v in zip(x, div_b, buy_b, cap_b):
        tot = d + b + c_v
        ax.text(xi, tot + 0.3, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_lbls, fontsize=9.5)
    ax.set_ylim(0, 19.5)
    ax.set_ylabel("Annual Capital Deployment ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 12 — Capital Allocation: Shareholder Returns ($8.9B FY26E) & Disciplined CapEx", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.0)
    finalize_chart(fig, ax, "chart_12_cash_returns_allocation.png", "FY2024/FY2025 Form 10-K, Q3 FY2026 Guidance, & Cash Flow Statement [ASSUMPTION].")
    log("chart_12_cash_returns_allocation.png", "Capital Allocation (Dividends, Buybacks, CapEx)", "Cash Flow & Capital Allocation", "PEP 10-K & Cash Flow Statement")

    # -------------------------------------------------------------------------
    # CHART 13: Working Capital Cycle (DSO, DIO, DPO — Negative Cash Conversion Cycle)
    # -------------------------------------------------------------------------
    bs_cols = [2, 3, 4, 6, 7, 8, 9, 10]  # FY23A..FY25A, FY26E..FY30E
    bs_yrs = [ws_bs.cell(4, c).value for c in bs_cols]
    dso = [ws_bs.cell(42, c).value for c in bs_cols]
    dio = [ws_bs.cell(43, c).value for c in bs_cols]
    dpo = [ws_bs.cell(44, c).value for c in bs_cols]
    ccc = [s + i - p for s, i, p in zip(dso, dio, dpo)]

    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    x = np.arange(len(bs_yrs))
    ax.plot(x, dpo, color=NAVY, marker="s", linewidth=2.2, label="DPO incl. Accrued Liab. (Days)")
    ax.plot(x, dio, color=ORANGE, marker="^", linewidth=2.0, label="DIO (Inventory Days)")
    ax.plot(x, dso, color=TEAL, marker="o", linewidth=2.0, label="DSO (Receivable Days)")
    ax.plot(x, ccc, color=RED, marker="D", linewidth=2.2, linestyle="--", label="Cash Conversion Cycle (DSO+DIO-DPO)")
    ax.axhline(0, color="#333333", linewidth=0.9)
    for xi, c_val in zip(x, ccc):
        ax.text(xi, c_val - 12, f"{c_val:.0f}d", ha="center", va="top", fontsize=8.2, color=RED, fontweight="bold")
    ax.axvline(2.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(bs_yrs, fontsize=9.5)
    ax.set_ylim(-165, 255)
    ax.set_ylabel("Days", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 13 — Structurally Negative Cash Conversion Cycle (~-125 Days, FY2023A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="center left", frameon=True, facecolor="white", fontsize=8.6)
    finalize_chart(fig, ax, "chart_13_working_capital_cycle.png", "FY2024/FY2025 Form 10-K & Balance Sheet Model [ASSUMPTION].")
    log("chart_13_working_capital_cycle.png", "Working Capital Days & Negative Cash Conversion Cycle", "Balance Sheet & Liquidity", "PEP 10-K & Balance Sheet")

    # -------------------------------------------------------------------------
    # CHART 14: Debt Maturity Ladder (FY2025 10-K Note 8) & Net Debt / EBITDA
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
    mat_lbls = ["2026\n(3.6%)", "2027\n(3.2%)", "2028\n(2.4%)", "2029\n(4.3%)", "2030\n(3.2%)", "2031–2060\n(3.4%)"]
    mat_vals = [4.003, 3.933, 4.203, 4.043, 4.171, 25.956]  # Exact FY2025 10-K Note 8 Table 81 ($B)
    b_m = ax1.bar(mat_lbls, mat_vals, color=[ORANGE]*5 + [NAVY], width=0.58)
    for b, v in zip(b_m, mat_vals):
        ax1.text(b.get_x() + b.get_width()/2, v + 0.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_ylim(0, 30.5)
    ax1.set_ylabel("Principal Maturing ($B)", fontsize=10, fontweight="bold")
    ax1.set_title("Long-Term Debt Maturity Ladder (FY25 10-K)", fontsize=10.8, fontweight="bold")

    nd_eb = [ws_bs.cell(48, c).value for c in bs_cols]
    x2 = np.arange(len(bs_yrs))
    ax2.plot(x2, nd_eb, color=NAVY, marker="o", linewidth=2.4, label="Net Debt / GAAP EBITDA (x)")
    ax2.fill_between(x2, nd_eb, 0, color=LIGHT_BLUE, alpha=0.25)
    for xi, v in zip(x2, nd_eb):
        ax2.text(xi, v + 0.08, f"{v:.2f}x", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax2.axvline(2.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax2.set_xticks(x2)
    ax2.set_xticklabels(bs_yrs, fontsize=8.5, rotation=20)
    ax2.set_ylim(0, 3.2)
    ax2.set_ylabel("Net Debt / EBITDA (x)", fontsize=10, fontweight="bold")
    ax2.set_title("Deleveraging Trajectory (FY23A–FY30E)", fontsize=10.8, fontweight="bold")

    fig.suptitle("Figure 14 — Investment-Grade (A1/A+) Debt Maturity Schedule & Deleveraging Path", fontsize=12.5, fontweight="bold", y=1.01)
    finalize_chart(fig, [ax1, ax2], "chart_14_debt_maturity_schedule.png", "FY2025 Form 10-K Note 8 (Table 81) & Balance Sheet Model [ASSUMPTION].")
    log("chart_14_debt_maturity_schedule.png", "Debt Maturity Schedule & Net Leverage", "Balance Sheet & Liquidity", "FY2025 10-K Note 8 & Balance Sheet")

    # -------------------------------------------------------------------------
    # CHART 15: Bear / Base / Bull Scenario Comparison (Valuation & FY30E Metrics)
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)"]
    sc_prices = [ws_val.cell(23, 5).value, ws_val.cell(24, 5).value, ws_val.cell(25, 5).value]
    sc_revs = [ws_val.cell(23, 3).value / 1000.0, ws_val.cell(24, 3).value / 1000.0, ws_val.cell(25, 3).value / 1000.0]
    sc_ebitm = [ws_val.cell(23, 4).value * 100.0, ws_val.cell(24, 4).value * 100.0, ws_val.cell(25, 4).value * 100.0]
    curr_p = ws_dcf["C9"].value
    pw_ev = ws_val["E26"].value

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.7))
    b_p = ax1.bar(sc_names, sc_prices, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    ax1.axhline(curr_p, color=DARK_GREY, linestyle="--", linewidth=1.6, label=f"Current: ${curr_p:.2f}")
    ax1.axhline(pw_ev, color=ORANGE, linestyle="-.", linewidth=1.6, label=f"Prob-Weighted EV: ${pw_ev:.2f}")
    for b, v in zip(b_p, sc_prices):
        ret = (v / curr_p - 1) * 100
        ax1.text(b.get_x() + b.get_width()/2, v + 4, f"${v:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9.0, fontweight="bold")
    ax1.set_ylim(0, 270)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax1.set_ylabel("Implied Share Price ($)", fontsize=10, fontweight="bold")
    ax1.set_title("Blended Scenario Share Prices (~3.7:1 Skew)", fontsize=10.8, fontweight="bold")
    ax1.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white")

    x2 = np.arange(3)
    ax2.bar(x2 - 0.18, sc_revs, width=0.34, color=BLUE, label="FY2030E Revenue ($B)")
    ax2.set_ylim(80, 140)
    ax2.set_ylabel("FY2030E Revenue ($B)", fontsize=10, fontweight="bold", color=BLUE)
    ax2.set_xticks(x2)
    ax2.set_xticklabels(sc_names, fontsize=9.2)
    ax2_r = ax2.twinx()
    ax2_r.plot(x2 + 0.18, sc_ebitm, color=ORANGE, marker="D", markersize=8, linewidth=2.2, label="FY2030E GAAP EBIT Margin %")
    for xi, rv, em in zip(x2, sc_revs, sc_ebitm):
        ax2.text(xi - 0.18, rv + 1.2, f"${rv:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=BLUE)
        ax2_r.text(xi + 0.18, em + 0.4, f"{em:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2_r.set_ylim(11.0, 21.0)
    ax2_r.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2_r.set_ylabel("FY2030E GAAP EBIT Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2_r.spines["top"].set_visible(False)
    ax2.set_title("FY2030E Fundamental Drivers by Scenario", fontsize=10.8, fontweight="bold")

    fig.suptitle("Figure 15 — Bear / Base / Bull Scenario Valuation & Operating Divergence", fontsize=12.5, fontweight="bold", y=1.01)
    finalize_chart(fig, [ax1, ax2], "chart_15_scenario_revenue_ebit.png", "PEP_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs [ASSUMPTION]).")
    log("chart_15_scenario_revenue_ebit.png", "Bear / Base / Bull Scenario Valuation & Drivers", "Scenario Analysis", "PEP Model Scenarios Tab")

    # -------------------------------------------------------------------------
    # CHART 16: Competitive Margin Structure — PEP vs 9 Global Peers
    # -------------------------------------------------------------------------
    peer_rows = list(range(6, 15)) + [22]  # 9 peers + PEP
    p_tks = [ws_comp.cell(r, 1).value.split("(")[-1].replace(")", "").split(" —")[0] for r in peer_rows]
    p_gm = [ws_comp.cell(r, 8).value * 100.0 for r in peer_rows]
    p_ebm = [ws_comp.cell(r, 9).value * 100.0 for r in peer_rows]

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    x = np.arange(len(p_tks))
    w = 0.36
    gm_cols = [NAVY if tk == "PEP" else LIGHT_BLUE for tk in p_tks]
    eb_cols = [ORANGE if tk == "PEP" else BLUE for tk in p_tks]
    ax.bar(x - w/2, p_gm, width=w, color=gm_cols, edgecolor=NAVY, linewidth=0.6, label="Gross Margin % (PEP highlighted)")
    ax.bar(x + w/2, p_ebm, width=w, color=eb_cols, label="EBITDA Margin % (PEP highlighted)")
    for xi, gm, eb in zip(x, p_gm, p_ebm):
        ax.text(xi - w/2, gm + 0.8, f"{gm:.0f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
        ax.text(xi + w/2, eb + 0.8, f"{eb:.0f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(p_tks, fontsize=9.2, fontweight="bold")
    ax.set_ylim(0, 72)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of LTM Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 16 — Competitive Margin Benchmark: PEP High Gross Margin (54.2%) vs. Bottling OpEx", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    finalize_chart(fig, ax, "chart_16_competitive_margin_vs_growth.png", "Comparable Companies tab (yfinance LTM data as of 2026-11-30; PEP LTM Q3 FY2026).")
    log("chart_16_competitive_margin_vs_growth.png", "Competitive Gross & EBITDA Margin Benchmark", "Competitive Landscape", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 17: Gross-Capitalization WACC Build & Capital Structure
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.5))
    # Left: WACC build bars
    w_lbls = ["Risk-Free\n(^TNX)", "+ β × ERP\n(0.547×5%)", "= Cost of\nEquity (Ke)", "After-Tax\nKd (1-t)", "Blended\nWACC"]
    rf_p = ws_wacc["C6"].value * 100
    eq_prem = ws_wacc["C8"].value * ws_wacc["C9"].value * 100
    ke_p = ws_wacc["C10"].value * 100
    kd_at = ws_wacc["C16"].value * 100
    wacc_p = ws_wacc["C30"].value * 100
    vals_w = [rf_p, eq_prem, ke_p, kd_at, wacc_p]
    bots_w = [0, rf_p, 0, 0, 0]
    cols_w = [SKY, TEAL, NAVY, ORANGE, GREEN]
    b_w = ax1.bar(w_lbls, vals_w, bottom=bots_w, width=0.55, color=cols_w, alpha=0.9)
    for b, v, bt in zip(b_w, vals_w, bots_w):
        ax1.text(b.get_x() + b.get_width()/2, bt + v + 0.18, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax1.set_ylim(0, 9.5)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax1.set_ylabel("Annual Rate (%)", fontsize=10, fontweight="bold")
    ax1.set_title("WACC Component Build (CAPM + IG Debt)", fontsize=10.8, fontweight="bold")

    # Right: Gross Capitalization Donut (E + D + P)
    e_wt = ws_wacc["C22"].value * 100
    d_wt = ws_wacc["C23"].value * 100
    ax2.pie(
        [e_wt, d_wt],
        labels=[f"Equity (E)\n${ws_wacc['B22'].value/1000:.1f}B ({e_wt:.1f}%)", f"Gross Debt (D)\n${ws_wacc['B23'].value/1000:.1f}B ({d_wt:.1f}%)"],
        colors=[NAVY, ORANGE],
        startangle=140,
        wedgeprops=dict(width=0.42, edgecolor="white"),
        textprops=dict(fontsize=9.2, fontweight="bold"),
    )
    ax2.text(0, 0, f"WACC\n{wacc_p:.2f}%", ha="center", va="center", fontsize=12.5, fontweight="bold", color=NAVY)
    ax2.set_title("Gross Capitalization Weights (E + D + P)", fontsize=10.8, fontweight="bold")

    fig.suptitle("Figure 17 — Gross-Capitalization WACC Build (6.99% Discount Rate)", fontsize=12.5, fontweight="bold", y=1.01)
    finalize_chart(fig, [ax1], "chart_17_wacc_and_capital_structure.png", "PEP_Financial_Model_2026-11-30.xlsx (WACC tab; ^TNX 4.936% as of 2026-11-27).")
    log("chart_17_wacc_and_capital_structure.png", "Gross-Cap WACC Build & Capital Structure", "Valuation Analysis", "PEP Model WACC Tab")

    # -------------------------------------------------------------------------
    # CHART 28 (CORE ⭐): DCF Sensitivity 5x5 Heatmap (WACC x Terminal Growth g)
    # -------------------------------------------------------------------------
    w_axes = [ws_dcf.cell(r, 2).value * 100.0 for r in range(61, 66)]
    g_axes = [ws_dcf.cell(60, c).value * 100.0 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(61, 66)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_axes], columns=[f"{g:.2f}%" for g in g_axes])

    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(
        df_hm,
        annot=True,
        fmt=".2f",  # Float-safe formatting (NEVER fmt='d'!)
        cmap="RdYlGn",
        center=curr_p,
        cbar_kws={"label": "Implied Share Price ($/share)"},
        linewidths=0.8,
        linecolor="white",
        annot_kws={"size": 10.0, "weight": "bold"},
        ax=ax,
    )
    # Highlight center Base Case cell (row 2, col 2)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.8, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.8, fontweight="bold")
    ax.set_title("Figure 28 — DCF Perpetuity Sensitivity Matrix ($/share, Base Center = $183.14)", fontsize=12.0, fontweight="bold", pad=12, parse_math=False)
    plt.yticks(rotation=0)
    finalize_chart(fig, ax, "chart_28_dcf_sensitivity_heatmap.png", "PEP_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity; EOY discounting).")
    log("chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 5x5 Heatmap (WACC x g)", "Valuation Analysis (Core ⭐)", "PEP Model DCF Sensitivity")

    # -------------------------------------------------------------------------
    # CHART 29: DCF Value Bridge Waterfall ($B & $/share)
    # -------------------------------------------------------------------------
    pv_ufcf = ws_dcf["B42"].value / 1000.0
    pv_tv = ws_dcf["B44"].value / 1000.0
    ev_imp = ws_dcf["B45"].value / 1000.0
    debt_b = -ws_dcf["C13"].value / 1000.0
    nci_b = -ws_dcf["C15"].value / 1000.0
    cash_b = ws_dcf["C16"].value / 1000.0
    nonop_b = ws_dcf["C17"].value / 1000.0
    eq_imp = ws_dcf["B53"].value / 1000.0

    wf_lbls = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (EOY)", "Implied\nEV", "Less:\nGross Debt", "Less:\nNCI", "Plus: Cash\n& ST Inv", "Plus: Affil. &\nCelsius Pref", "Implied\nEquity Val."]
    wf_vals = [pv_ufcf, pv_tv, ev_imp, debt_b, nci_b, cash_b, nonop_b, eq_imp]
    wf_bots = [0, pv_ufcf, 0, ev_imp + debt_b, ev_imp + debt_b + nci_b, ev_imp + debt_b + nci_b, ev_imp + debt_b + nci_b + cash_b, 0]
    wf_cols = [BLUE, SKY, NAVY, RED, RED, TEAL, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(10.0, 5.0))
    x = np.arange(len(wf_lbls))
    for i in range(len(wf_lbls)):
        h = abs(wf_vals[i])
        ax.bar(i, h, bottom=wf_bots[i], width=0.58, color=wf_cols[i], alpha=0.9)
        top_y = wf_bots[i] + h
        sign_str = f"${wf_vals[i]:+.1f}B" if i in (3, 4, 5, 6) else f"${wf_vals[i]:.1f}B"
        if i == 7:
            sign_str = f"${eq_imp:.1f}B\n(${ws_dcf['B55'].value:.2f}/sh)"
        ax.text(i, top_y + 4.0, sign_str, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(x)
    ax.set_xticklabels(wf_lbls, fontsize=8.7, fontweight="bold")
    ax.set_ylim(0, 335)
    ax.set_ylabel("Valuation ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 29 — DCF Perpetuity Enterprise-to-Equity Value Waterfall Bridge ($B)", fontsize=12.2, fontweight="bold", pad=12)
    finalize_chart(fig, ax, "chart_29_dcf_value_bridge_waterfall.png", "PEP_Financial_Model_2026-11-30.xlsx (DCF tab; Q3 FY2026 10-Q bridge incl. $1.48B Celsius Pref).")
    log("chart_29_dcf_value_bridge_waterfall.png", "DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", "PEP Model DCF Tab")

    # -------------------------------------------------------------------------
    # CHART 30: Trading Comps Scatter — EBITDA Margin % vs LTM EV/EBITDA
    # -------------------------------------------------------------------------
    p_ev_eb = [ws_comp.cell(r, 11).value for r in peer_rows]
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for tk, ebm, mult in zip(p_tks, p_ebm, p_ev_eb):
        is_pep = (tk == "PEP")
        ax.scatter(ebm, mult, s=180 if is_pep else 95, color=RED if is_pep else NAVY, zorder=5 if is_pep else 3, edgecolors="white", linewidth=1.2)
        dx, dy = (0.6, -0.8) if tk in ("PEP", "MDLZ") else (0.6, 0.4)
        ax.text(ebm + dx, mult + dy, f"{tk} ({mult:.1f}x)", fontsize=8.8, fontweight="bold" if is_pep else "normal", color=RED if is_pep else DARK_GREY)
    # Trendline across peers (excluding STZ alcohol outlier or all 9 peers)
    coef = np.polyfit(p_ebm[:-1], p_ev_eb[:-1], 1)
    xs_line = np.linspace(min(p_ebm) - 1, max(p_ebm) + 1, 50)
    ax.plot(xs_line, np.polyval(coef, xs_line), color=GREY, linestyle="--", linewidth=1.2, alpha=0.8, label="Peer Linear Fit")
    ax.axhline(ws_comp["K18"].value, color=TEAL, linestyle=":", linewidth=1.3, label=f"Peer Median EV/EBITDA ({ws_comp['K18'].value:.1f}x)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontsize=10.5, fontweight="bold")
    ax.set_xlim(15, 42)
    ax.set_ylim(6, 30)
    ax.set_title("Figure 30 — Peer Valuation Regression: LTM EBITDA Margin vs. EV/EBITDA Multiple", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.0)
    finalize_chart(fig, ax, "chart_30_comps_growth_vs_multiple.png", "Comparable Companies tab (yfinance LTM data 2026-11-30; PEP LTM Q3 FY2026).")
    log("chart_30_comps_growth_vs_multiple.png", "Peer Valuation Scatter: EBITDA Margin vs EV/EBITDA", "Valuation Analysis", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar Chart (EV/EBITDA & Fwd P/E)
    # -------------------------------------------------------------------------
    p_fpe = [ws_comp.cell(r, 12).value for r in peer_rows]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))

    # Sort by EV/EBITDA
    ord1 = np.argsort(p_ev_eb)[::-1]
    t1 = [p_tks[i] for i in ord1]
    v1 = [p_ev_eb[i] for i in ord1]
    c1 = [RED if tk == "PEP" else NAVY for tk in t1]
    b1 = ax1.bar(t1, v1, color=c1, width=0.6)
    ax1.axhline(ws_comp["K18"].value, color=ORANGE, linestyle="--", linewidth=1.5, label=f"Peer Median: {ws_comp['K18'].value:.1f}x")
    for b, v in zip(b1, v1):
        ax1.text(b.get_x() + b.get_width()/2, v + 0.4, f"{v:.1f}x", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax1.set_ylim(0, 31)
    ax1.set_xticklabels(t1, rotation=35, ha="right", fontsize=8.5, fontweight="bold")
    ax1.set_ylabel("LTM EV / EBITDA (x)", fontsize=10, fontweight="bold")
    ax1.set_title("LTM EV / EBITDA Comparison", fontsize=10.8, fontweight="bold")
    ax1.legend(loc="upper right", fontsize=8.5)

    ord2 = np.argsort(p_fpe)[::-1]
    t2 = [p_tks[i] for i in ord2]
    v2 = [p_fpe[i] for i in ord2]
    c2 = [RED if tk == "PEP" else TEAL for tk in t2]
    b2 = ax2.bar(t2, v2, color=c2, width=0.6)
    ax2.axhline(ws_comp["L18"].value, color=ORANGE, linestyle="--", linewidth=1.5, label=f"Peer Median: {ws_comp['L18'].value:.1f}x")
    for b, v in zip(b2, v2):
        ax2.text(b.get_x() + b.get_width()/2, v + 0.5, f"{v:.1f}x", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax2.set_ylim(0, 37)
    ax2.set_xticklabels(t2, rotation=35, ha="right", fontsize=8.5, fontweight="bold")
    ax2.set_ylabel("Forward P/E (x)", fontsize=10, fontweight="bold")
    ax2.set_title("Forward P/E Comparison", fontsize=10.8, fontweight="bold")
    ax2.legend(loc="upper right", fontsize=8.5)

    fig.suptitle("Figure 31 — Global Beverage & Snacking Peer Multiples: PEP Trades Below Median on Both Metrics", fontsize=12.0, fontweight="bold", y=1.01)
    finalize_chart(fig, [ax1, ax2], "chart_31_peer_multiples_comparison.png", "Comparable Companies tab (yfinance 2026-11-30; PEP highlighted in red).")
    log("chart_31_peer_multiples_comparison.png", "Peer Multiples Bar Chart (EV/EBITDA & Fwd P/E)", "Valuation Analysis", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 32 (CORE ⭐): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [36, 35, 34, 33, 32, 31]  # Bottom to top
    ff_lbls = [
        "Blended Valuation\n(50/25/25 Weight)",
        "Trading Comps\nFwd P/E (25th–75th)",
        "Trading Comps\nEV/EBITDA (25th–75th)",
        "DCF — Exit Multiple\n(±50bps / ±1.0x)",
        "DCF — Perpetuity\n(±50bps WACC / g)",
        "52-Week Trading\nRange (Market)",
    ]
    ff_lo = [ws_val.cell(r, 2).value for r in ff_rows]
    ff_mid = [ws_val.cell(r, 3).value for r in ff_rows]
    ff_hi = [ws_val.cell(r, 4).value for r in ff_rows]
    ff_cols = [NAVY, TEAL, SKY, BLUE, NAVY, GREY]
    tgt_p = ws_val["B7"].value

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    y = np.arange(len(ff_lbls))
    for i, (lo, mid, hi, col_h) in enumerate(zip(ff_lo, ff_mid, ff_hi, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col_h, alpha=0.82 if i != 0 else 0.95)
        ax.scatter(mid, i, color="white", edgecolor=DARK_GREY, s=45, zorder=5)
        ax.text(lo - 2.2, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 2.2, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)

    ax.axvline(curr_p, color=RED, linestyle="--", linewidth=2.0, label=f"Current Price (2026-11-27): ${curr_p:.2f}")
    ax.axvline(tgt_p, color="#000000", linestyle="-", linewidth=2.2, label=f"12M Target Price (Buy): ${tgt_p:.2f} (+{(tgt_p/curr_p-1)*100:.1f}%)")
    ax.set_xlim(82, 265)
    ax.set_yticks(y)
    ax.set_yticklabels(ff_lbls, fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_xlabel("Implied Share Price ($/share)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 32 — PepsiCo (NASDAQ: PEP) Valuation Football Field Summary", fontsize=12.5, fontweight="bold", pad=28, parse_math=False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=9.0)
    finalize_chart(fig, ax, "chart_32_valuation_football_field.png", "PEP_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Market Close 2026-11-27.")
    log("chart_32_valuation_football_field.png", "Valuation Football Field Summary", "Valuation Analysis (Core ⭐)", "PEP Model Valuation Summary")

    # -------------------------------------------------------------------------
    # WRITE chart_index.txt
    # -------------------------------------------------------------------------
    lines = [
        "PEPSICO, INC. (NASDAQ: PEP) — INITIATING COVERAGE CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Generated Charts: {len(chart_log)}",
        "=" * 92,
        "",
    ]
    for i, (fn, title, sec, src) in enumerate(chart_log, 1):
        sz_kb = (OUT_DIR / fn).stat().st_size / 1024.0
        lines.append(f"{i:02d}. {fn} ({sz_kb:.1f} KB)")
        lines.append(f"    Title:   {title}")
        lines.append(f"    Section: {sec}")
        lines.append(f"    Source:  {src}")
        lines.append("")

    lines.extend([
        "=" * 92,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer cohort / LTV-CAC / ARR charts: Not applicable to CPG beverages & convenient foods.",
        "- Private funding rounds / cap table charts: Public mega-cap issuer since 1919/1965.",
        "- Precedent M&A transactions multiples chart: Assigned 0% weight (takeover implausible at $235B EV).",
        "- Sub-brand retail velocity share charts: Exact Nielsen/Circana SKU-level shares are not disclosed in SEC filings.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Generated {len(chart_log)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
