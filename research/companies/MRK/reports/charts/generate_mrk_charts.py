#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator for Merck & Co., Inc. (NYSE: MRK)
Generates 22 print-ready 300 DPI PNG charts + chart_index.txt directly from
MRK_Financial_Model_2026-11-30.xlsx (data_only=True) and live Yahoo Finance CSVs.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO_ROOT / "research/companies/MRK/models/MRK_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/MRK/data"
OUT_DIR = REPO_ROOT / "research/companies/MRK/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2F8F83"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#BFBFBF"
GOLD = "#BF9000"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.alpha": 0.35,
    "grid.linestyle": "--",
})


def find_row(ws, substr: str) -> int:
    for r in range(1, ws.max_row + 1):
        val = str(ws.cell(r, 1).value or "")
        if substr.lower() in val.lower():
            return r
    raise KeyError(f"Row containing '{substr}' not found in '{ws.title}'")


def read_row_vals(ws, r: int, cols=range(3, 12)) -> np.ndarray:
    return np.array([float(ws.cell(r, c).value or 0.0) for c in cols], dtype=float)


def finish_fig(fig, filename: str, source_text: str) -> Path:
    fig.text(0.02, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    snap = json.loads((DATA_DIR / "model_snapshot_2026-11-30.json").read_text())
    YEARS = ["23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]
    FY_FULL = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    x = np.arange(len(YEARS))

    cur_px = float(ws_v["B15"].value)
    tgt_px = float(ws_v["B17"].value)
    tgt_raw = float(ws_v["B16"].value)

    index_entries: list[tuple[str, str, str, str]] = []

    def log(fig_num: int, fname: str, title: str, section: str, src: str):
        index_entries.append((f"Figure {fig_num}", fname, f"{title} | Section: {section}", src))

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500 & XLV)
    # -------------------------------------------------------------------------
    mrk_df = pd.read_csv(DATA_DIR / "mrk_price_history.csv", index_col=0, parse_dates=True)
    spx_df = pd.read_csv(DATA_DIR / "spx_price_history.csv", index_col=0, parse_dates=True)
    xlv_df = pd.read_csv(DATA_DIR / "xlv_price_history.csv", index_col=0, parse_dates=True)
    for df in (mrk_df, spx_df, xlv_df):
        df.index = pd.to_datetime(df.index, utc=True).tz_convert("America/New_York").tz_localize(None)
    comb = pd.concat([
        mrk_df["Close"].rename("MRK"),
        spx_df["Close"].rename("SPX"),
        xlv_df["Close"].rename("XLV"),
    ], axis=1).loc["2024-11-27":"2026-11-27"].dropna()
    norm_spx = comb["SPX"] / comb["SPX"].iloc[0] * comb["MRK"].iloc[0]
    norm_xlv = comb["XLV"] / comb["XLV"].iloc[0] * comb["MRK"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(comb.index, comb["MRK"], color=NAVY, linewidth=2.2, label=f"MRK (${cur_px:.2f} Close)")
    ax.plot(comb.index, norm_spx, color=GREY, linewidth=1.3, linestyle="--", label="S&P 500 (Rebased to MRK)")
    ax.plot(comb.index, norm_xlv, color=TEAL, linewidth=1.3, linestyle=":", label="XLV Health Care ETF (Rebased)")
    ax.axhline(tgt_px, color=ORANGE, linestyle="-.", linewidth=1.4, label=f"12M Target Price (${tgt_px:.2f}, HOLD)")
    ax.scatter([pd.Timestamp("2025-12-09")], [96.06], color=RED, s=36, zorder=5)
    ax.annotate("52W Low: $96.06 (Dec 2025)", xy=(pd.Timestamp("2025-12-09"), 96.06),
                xytext=(pd.Timestamp("2025-07-15"), 74), fontsize=8.3, color=RED, fontweight="bold",
                arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
    ax.set_ylim(68, 166)
    ax.scatter([pd.Timestamp("2026-08-25")], [156.92], color=GREEN, s=36, zorder=5)
    ax.annotate("52W High: $156.92\n(Aug 2026)", xy=(pd.Timestamp("2026-08-25"), 156.92),
                xytext=(pd.Timestamp("2026-01-15"), 153), fontsize=8.5, color=GREEN,
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=0.9))
    ax.set_ylabel("Share Price ($)", fontweight="bold")
    ax.set_title("Figure 1 - Merck & Co. (MRK) 24-Month Share Price Performance vs. S&P 500 & XLV", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closes (2024-11-27 to 2026-11-27); internal draft 12M target ($138.00).")
    log(1, "chart_01_stock_price_performance.png", "24M Stock Price Performance vs. S&P 500 & XLV", "Page 1 Summary", "Yahoo Finance (2026-11-27)")

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (2023A-2031E)
    # -------------------------------------------------------------------------
    rev = read_row_vals(ws_is, find_row(ws_is, "Total Revenue")) / 1000.0
    rev_yoy = np.array([1.4, (rev[1]/rev[0]-1)*100, (rev[2]/rev[1]-1)*100] + [(rev[i]/rev[i-1]-1)*100 for i in range(3, 9)])
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    colors_bar = [NAVY]*3 + [BLUE]*6
    bars = ax1.bar(x, rev, width=0.58, color=colors_bar, alpha=0.9, label="Consolidated Revenue ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 1.0, f"${rev[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(2.5, color="#595959", linestyle="--", lw=1.0)
    ax1.axvline(5.5, color=RED, linestyle=":", lw=1.2)
    ax1.text(5.58, 81.5, "KEYTRUDA U.S. LOE\n(Late 2028)", fontsize=8.2, color=RED, fontweight="bold")
    ax1.set_ylim(0, 88)
    ax1.set_xticks(x); ax1.set_xticklabels(YEARS, fontsize=9.5)
    ax1.set_ylabel("Consolidated Sales ($B)", fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, rev_yoy, color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="YoY Growth (%)")
    ax2.axhline(0, color="#7F7F7F", lw=0.8, linestyle="-")
    for i, v in enumerate(rev_yoy):
        ax2.text(x[i], v + (1.0 if v >= 0 else -1.8), f"{v:+.1f}%", ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax2.set_ylim(-10, 16)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 2 - Consolidated Revenue ($B) & YoY Growth Trajectory (FY2023A-FY2031E)", fontsize=11.5, fontweight="bold", pad=10)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_fig(fig, "chart_02_revenue_and_growth.png", "Merck FY2025 Form 10-K (filed 2026-02-24); internal draft Base Case model [ASSUMPTION].")
    log(2, "chart_02_revenue_and_growth.png", "Consolidated Revenue & YoY Growth (FY2023A-FY2031E)", "Financial Analysis", "FY2025 10-K & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Franchise — Stacked Area (2023A-2031E)
    # -------------------------------------------------------------------------
    k_iv   = read_row_vals(ws_rev, find_row(ws_rev, "KEYTRUDA (IV)")) / 1000.0
    k_qlex = read_row_vals(ws_rev, find_row(ws_rev, "KEYTRUDA QLEX")) / 1000.0
    oth_onc = read_row_vals(ws_rev, find_row(ws_rev, "Other Commercial Oncology")) / 1000.0
    new_onc = read_row_vals(ws_rev, find_row(ws_rev, "New Oncology Pipeline")) / 1000.0
    winr   = read_row_vals(ws_rev, find_row(ws_rev, "WINREVAIR")) / 1000.0
    ohtu   = read_row_vals(ws_rev, find_row(ws_rev, "OHTUVAYRE")) / 1000.0
    new_cm = read_row_vals(ws_rev, find_row(ws_rev, "New CM/Immuno/ID")) / 1000.0
    gard   = read_row_vals(ws_rev, find_row(ws_rev, "GARDASIL")) / 1000.0
    vax_o  = (read_row_vals(ws_rev, find_row(ws_rev, "Growth Vaccines")) + read_row_vals(ws_rev, find_row(ws_rev, "Mature Pediatric"))) / 1000.0
    leg_o  = (read_row_vals(ws_rev, find_row(ws_rev, "Legacy & Post-LOE")) + read_row_vals(ws_rev, find_row(ws_rev, "Other Revenues"))) / 1000.0
    ah_tot = read_row_vals(ws_rev, find_row(ws_rev, "Total Animal Health")) / 1000.0

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    series = [
        ("KEYTRUDA IV", k_iv, "#1F4E79"),
        ("KEYTRUDA QLEX (SC)", k_qlex, "#2E75B6"),
        ("WINREVAIR + OHTUVAYRE", winr + ohtu, "#2F8F83"),
        ("New Pipeline (Onc + CM/Immuno/ID)", new_onc + new_cm, "#548235"),
        ("Other Comm. Onc + Vaccines/ID", oth_onc + gard + vax_o, "#ED7D31"),
        ("Animal Health", ah_tot, "#BF9000"),
        ("Legacy Pharma & Other", leg_o, "#A5A5A5"),
    ]
    ax.stackplot(x, *[s[1] for s in series], labels=[s[0] for s in series], colors=[s[2] for s in series], alpha=0.88)
    ax.axvline(2.5, color="#333333", linestyle="--", lw=1.1)
    ax.text(2.62, 79, "Projected ->", fontsize=9, fontweight="bold", color="#333333")
    ax.axvline(5.0, color=RED, linestyle=":", lw=1.3)
    ax.text(5.1, 79, "2028 U.S. LOE", fontsize=8.8, fontweight="bold", color=RED)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, fontsize=9.5)
    ax.set_ylim(0, 86)
    ax.set_ylabel("Revenue ($B)", fontweight="bold")
    ax.set_title("Figure 3 - Revenue by Franchise / Product Pillar (Stacked Area, FY2023A-FY2031E)", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.92, fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Merck FY2025 10-K (Note 18), Q3 2026 10-Q; internal draft Base Case projections [ASSUMPTION].")
    log(3, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Franchise Stacked Area (FY2023A-FY2031E) [CORE]", "Financial Analysis", "FY2025 10-K & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar (2023A-2031E)
    # -------------------------------------------------------------------------
    geo_names = ["United States", "Europe, Middle East & Africa", "Latin America", "Asia Pacific (ex-Japan/China)", "Japan", "China", "Other (Canada & Misc.)"]
    geo_labels = ["United States", "EMEA", "Latin America", "APAC ex-JP/CN", "Japan", "China", "Other"]
    geo_colors = [NAVY, BLUE, SKY, TEAL, GOLD, RED, LGREY]
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    bottom = np.zeros(len(YEARS))
    for gn, gl, gc in zip(geo_names, geo_labels, geo_colors):
        vals = read_row_vals(ws_rev, find_row(ws_rev, gn)) / 1000.0
        ax.bar(x, vals, width=0.60, bottom=bottom, label=gl, color=gc, alpha=0.9)
        bottom += vals
    ax.axvline(2.5, color="#333333", linestyle="--", lw=1.0)
    for i in range(len(YEARS)):
        ax.text(x[i], bottom[i] + 0.9, f"${bottom[i]:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.set_ylim(0, 86)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, fontsize=9.5)
    ax.set_ylabel("Revenue ($B)", fontweight="bold")
    ax.set_title("Figure 4 - Consolidated Revenue by Geography (10-K Note 18, FY2023A-FY2031E)", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper left", ncol=4, frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Merck FY2025 Form 10-K (Note 18), Q3 2026 8-K Table 3c; internal draft projections [ASSUMPTION].")
    log(4, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography Stacked Bar (FY2023A-FY2031E) [CORE]", "Financial Analysis", "FY2025 10-K & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 05: Two-Segment Revenue & Segment Profit Margin (FY23A-9M26A)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    p_lbl = ["FY2023A", "FY2024A", "FY2025A", "9M 2026A"]
    px_i = np.arange(4)
    ph_rev = [53.583, 57.400, 58.142, 45.377]
    ph_prof = [38.880, 44.533, 45.754, 36.262]
    ph_m = [p/r*100 for p, r in zip(ph_prof, ph_rev)]
    ah_r = [5.625, 5.877, 6.354, 5.243]
    ah_p = [1.737, 1.938, 2.131, 1.900]
    ah_m = [p/r*100 for p, r in zip(ah_p, ah_r)]

    ax1.bar(px_i - 0.18, ph_rev, 0.35, color=NAVY, label="Segment Sales ($B)")
    ax1.bar(px_i + 0.18, ph_prof, 0.35, color=SKY, label="Segment Profit ($B)")
    ax1t = ax1.twinx()
    ax1t.plot(px_i, ph_m, color=ORANGE, marker="o", lw=2, label="Segment Margin (%)")
    ax1t.set_ylim(60, 90); ax1.set_ylim(0, 72)
    ax1.set_xticks(px_i); ax1.set_xticklabels(p_lbl, fontsize=8.8)
    ax1.set_title("Pharmaceutical Segment (Ex-MRL R&D)", fontweight="bold", fontsize=10.5)
    ax1.set_ylabel("USD Billions"); ax1t.set_ylabel("Margin (%)", color=ORANGE)
    ax1.legend(loc="upper left", fontsize=7.8)

    ax2.bar(px_i - 0.18, ah_r, 0.35, color=TEAL, label="Segment Sales ($B)")
    ax2.bar(px_i + 0.18, ah_p, 0.35, color=GREEN, label="Segment Profit ($B)")
    ax2t = ax2.twinx()
    ax2t.plot(px_i, ah_m, color=ORANGE, marker="o", lw=2, label="Segment Margin (%)")
    ax2t.set_ylim(20, 45); ax2.set_ylim(0, 8.2)
    ax2.set_xticks(px_i); ax2.set_xticklabels(p_lbl, fontsize=8.8)
    ax2.set_title("Animal Health Segment (Fully Loaded)", fontweight="bold", fontsize=10.5)
    ax2.set_ylabel("USD Billions"); ax2t.set_ylabel("Margin (%)", color=ORANGE)
    ax2.legend(loc="upper left", fontsize=7.8)
    fig.suptitle("Figure 5 - Reporting Segment Economics: Pharmaceutical vs. Animal Health", fontsize=11.5, fontweight="bold", y=1.01)
    finish_fig(fig, "chart_05_segment_revenue_and_profit.png", "Merck FY2025 Form 10-K (Note 18) & Q3 2026 Form 10-Q (Note 15).")
    log(5, "chart_05_segment_revenue_and_profit.png", "Pharmaceutical vs. Animal Health Segment Economics", "Company Overview", "FY2025 10-K & Q3 2026 10-Q")

    # -------------------------------------------------------------------------
    # CHART 06: KEYTRUDA Franchise (IV + QLEX) vs. Ex-KEYTRUDA Bridge
    # -------------------------------------------------------------------------
    k_tot = k_iv + k_qlex
    ex_k = rev - k_tot
    k_pct = k_tot / rev * 100
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.bar(x - 0.19, k_iv, 0.36, color=NAVY, label="KEYTRUDA IV ($B)")
    ax1.bar(x - 0.19, k_qlex, 0.36, bottom=k_iv, color=SKY, label="KEYTRUDA QLEX SC ($B)")
    ax1.bar(x + 0.19, ex_k, 0.36, color=TEAL, label="Ex-KEYTRUDA Portfolio ($B)")
    ax1.set_ylim(0, 68)
    ax1.set_xticks(x); ax1.set_xticklabels(YEARS, fontsize=9.5)
    ax1.set_ylabel("Revenue ($B)", fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(x, k_pct, color=RED, marker="s", lw=2.1, label="KEYTRUDA % of Total Sales")
    for i, v in enumerate(k_pct):
        ax2.text(x[i], v + 1.8, f"{v:.1f}%", ha="center", fontsize=8.2, color=RED, fontweight="bold")
    ax2.set_ylim(0, 65); ax2.set_ylabel("KEYTRUDA Concentration (%)", fontweight="bold", color=RED)
    ax1.set_title("Figure 6 - KEYTRUDA (IV + QLEX SC) Concentration vs. Ex-KEYTRUDA Replacement Bridge", fontsize=11.5, fontweight="bold", pad=10)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.2)
    finish_fig(fig, "chart_06_keytruda_cliff_vs_replacement_bridge.png", "Merck FY2025 10-K, Q3 2026 10-Q; internal draft Base Case projections [ASSUMPTION].")
    log(6, "chart_06_keytruda_cliff_vs_replacement_bridge.png", "KEYTRUDA IV+QLEX Cliff vs. Ex-KEYTRUDA Bridge", "Investment Thesis", "FY2025 10-K & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 07: Post-2028 Commercial & Pipeline Growth Pillars (2025A-2031E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    sl = slice(2, 9)  # 25A-31E
    x7 = np.arange(7)
    y7 = YEARS[sl]
    ax.plot(x7, k_qlex[sl], marker="o", lw=2.3, color=NAVY, label="KEYTRUDA QLEX (SC)")
    ax.plot(x7, winr[sl], marker="s", lw=2.3, color=TEAL, label="WINREVAIR (PAH)")
    ax.plot(x7, new_onc[sl], marker="^", lw=2.2, color=ORANGE, label="New Oncology Pipeline (sac-TMT/Intismeran/MK-4208)")
    ax.plot(x7, new_cm[sl], marker="D", lw=2.2, color=GREEN, label="New CM/Immuno/ID (Enlicitide/Tulisokibart/MK-1406)")
    ax.plot(x7, ohtu[sl], marker="v", lw=2.0, color=BLUE, label="OHTUVAYRE (COPD — Verona)")
    ax.plot(x7, read_row_vals(ws_rev, find_row(ws_rev, "Growth Vaccines"))[sl]/1000.0, marker="P", lw=1.9, color=GOLD, label="CAPVAXIVE + ENFLONSIA + PREVYMIS")
    ax.set_xticks(x7); ax.set_xticklabels(y7, fontsize=9.5)
    ax.set_ylabel("Annual Revenue ($B)", fontweight="bold")
    ax.set_title("Figure 7 - Post-2028 Key Replacement Growth Pillars Ramp (FY2025A-FY2031E)", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_07_replacement_pillars_ramp.png", "Merck Q3 2026 10-Q; internal draft Base Case franchise ramp [ASSUMPTION].")
    log(7, "chart_07_replacement_pillars_ramp.png", "Post-2028 Replacement Growth Pillars Ramp", "Products & Pipeline", "Q3 2026 10-Q & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 08: GARDASIL Reset & Animal Health Compounding (2-Panel)
    # -------------------------------------------------------------------------
    ah_live = read_row_vals(ws_rev, find_row(ws_rev, "Livestock")) / 1000.0
    ah_comp = read_row_vals(ws_rev, find_row(ws_rev, "Companion Animal")) / 1000.0
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    ax1.bar(x, gard, width=0.58, color=[NAVY]*3 + [BLUE]*6, alpha=0.9)
    for i, v in enumerate(gard):
        ax1.text(x[i], v + 0.18, f"${v:.1f}B", ha="center", fontsize=7.8, fontweight="bold")
    ax1.axvline(2.5, color="#595959", linestyle="--", lw=1)
    ax1.annotate("China halt\n(-39% YoY)", xy=(2, 5.23), xytext=(2.8, 7.6), fontsize=8.2, color=RED,
                 arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
    ax1.set_xticks(x); ax1.set_xticklabels(YEARS, fontsize=8.5)
    ax1.set_ylim(0, 10.5); ax1.set_ylabel("Revenue ($B)", fontweight="bold")
    ax1.set_title("GARDASIL / GARDASIL 9 Reset & Stabilization", fontweight="bold", fontsize=10.2)

    ax2.bar(x, ah_live, width=0.58, color=TEAL, label="Livestock ($B)")
    ax2.bar(x, ah_comp, width=0.58, bottom=ah_live, color=GOLD, label="Companion Animal ($B)")
    for i, v in enumerate(ah_tot):
        ax2.text(x[i], v + 0.18, f"${v:.1f}B", ha="center", fontsize=7.8, fontweight="bold")
    ax2.axvline(2.5, color="#595959", linestyle="--", lw=1)
    ax2.set_xticks(x); ax2.set_xticklabels(YEARS, fontsize=8.5)
    ax2.set_ylim(0, 11.0); ax2.set_ylabel("Revenue ($B)", fontweight="bold")
    ax2.set_title("Animal Health: Non-LOE Compounder (+6.6% CAGR)", fontweight="bold", fontsize=10.2)
    ax2.legend(loc="upper left", fontsize=8.2)
    fig.suptitle("Figure 8 - Non-Oncology Anchors: GARDASIL Rebase & Animal Health Compounding", fontsize=11.5, fontweight="bold", y=1.01)
    finish_fig(fig, "chart_08_gardasil_china_reset_and_animal_health.png", "Merck FY2025 10-K, Q3 2026 10-Q; internal draft Base Case [ASSUMPTION].")
    log(8, "chart_08_gardasil_china_reset_and_animal_health.png", "GARDASIL Rebase & Animal Health Compounding", "Products & Pipeline", "FY2025 10-K & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 10: GAAP Gross Profit & Gross Margin Trajectory
    # -------------------------------------------------------------------------
    gp = read_row_vals(ws_is, find_row(ws_is, "Gross Profit")) / 1000.0
    gm = read_row_vals(ws_is, find_row(ws_is, "Gross Margin")) * 100.0
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    ax1.bar(x, gp, width=0.55, color=[NAVY]*3 + [BLUE]*6, alpha=0.88, label="GAAP Gross Profit ($B)")
    ax1.set_ylim(0, 72); ax1.set_xticks(x); ax1.set_xticklabels(YEARS, fontsize=9.5)
    ax1.set_ylabel("GAAP Gross Profit ($B)", fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, gm, color=ORANGE, marker="o", lw=2.2, label="GAAP Gross Margin (%)")
    for i, v in enumerate(gm):
        ax2.text(x[i], v + 0.6, f"{v:.1f}%", ha="center", fontsize=8.3, color=ORANGE, fontweight="bold")
    ax2.set_ylim(68, 82); ax2.set_ylabel("GAAP Gross Margin (%)", fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 9 - GAAP Gross Profit ($B) & Gross Margin Trajectory (FY2023A-FY2031E)", fontsize=11.5, fontweight="bold", pad=10)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.5)
    finish_fig(fig, "chart_10_gross_margin_trajectory.png", "Merck FY2025 10-K; internal draft Base Case [ASSUMPTION] (includes intangible amortization in COGS).")
    log(9, "chart_10_gross_margin_trajectory.png", "GAAP Gross Profit & Margin Trajectory", "Financial Analysis", "FY2025 10-K & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 11: GAAP EBIT & GAAP EBITDA Margins (Post-SBC & Post-BD)
    # -------------------------------------------------------------------------
    ebit = read_row_vals(ws_is, find_row(ws_is, "Operating Income (GAAP EBIT)")) / 1000.0
    ebitda = read_row_vals(ws_is, find_row(ws_is, "GAAP EBITDA (=")) / 1000.0
    ebitda_m = ebitda / rev * 100.0
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    ax1.bar(x - 0.18, ebit, 0.35, color=NAVY, label="GAAP EBIT ($B)")
    ax1.bar(x + 0.18, ebitda, 0.35, color=SKY, label="GAAP EBITDA ($B)")
    ax1.set_ylim(0, 40); ax1.set_xticks(x); ax1.set_xticklabels(YEARS, fontsize=9.5)
    ax1.set_ylabel("USD Billions", fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=ORANGE, marker="o", lw=2.1, label="GAAP EBITDA Margin (%)")
    for i, v in enumerate(ebitda_m):
        ax2.text(x[i], v + 1.5, f"{v:.1f}%", ha="center", fontsize=8.1, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 55); ax2.set_ylabel("GAAP EBITDA Margin (%)", fontweight="bold", color=ORANGE)
    ax1.annotate("Prometheus/Daiichi\nIPR&D", xy=(0, 6.2), xytext=(0.2, 22), fontsize=7.8, color=RED, arrowprops=dict(arrowstyle="->", color=RED))
    ax1.annotate("Cidara/Terns\n$15.1B IPR&D", xy=(3, 13.4), xytext=(2.8, 28), fontsize=7.8, color=RED, arrowprops=dict(arrowstyle="->", color=RED))
    ax1.set_title("Figure 10 - GAAP EBIT & EBITDA ($B) and Margin Trajectory (Post-SBC & Post-BD)", fontsize=11.5, fontweight="bold", pad=10)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", fontsize=8.2)
    finish_fig(fig, "chart_11_ebit_ebitda_margins.png", "Merck FY2025 10-K; internal draft Base Case [ASSUMPTION] (SBC & $3.0B/yr BD expensed).")
    log(10, "chart_11_ebit_ebitda_margins.png", "GAAP EBIT & EBITDA Trajectory (Post-SBC & Post-BD)", "Financial Analysis", "FY2025 10-K & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 12: Free Cash Flow (CFO, CapEx, Levered FCF & Margin)
    # -------------------------------------------------------------------------
    cfo = read_row_vals(ws_cf, find_row(ws_cf, "Cash Flow from Operating Activities")) / 1000.0
    capex = np.abs(read_row_vals(ws_cf, find_row(ws_cf, "Capital Expenditures"))) / 1000.0
    fcf = read_row_vals(ws_cf, find_row(ws_cf, "Free Cash Flow (= CFO")) / 1000.0
    fcf_m = fcf / rev * 100.0
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    ax1.bar(x - 0.18, cfo, 0.35, color=NAVY, label="Operating Cash Flow (CFO, $B)")
    ax1.bar(x + 0.18, fcf, 0.35, color=TEAL, label="Levered Free Cash Flow (FCF, $B)")
    ax1.plot(x, capex, color=GREY, marker="^", lw=1.6, linestyle="--", label="CapEx ($B)")
    ax1.set_ylim(0, 34); ax1.set_xticks(x); ax1.set_xticklabels(YEARS, fontsize=9.5)
    ax1.set_ylabel("USD Billions", fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", lw=2.0, label="FCF Margin (%)")
    for i, v in enumerate(fcf_m):
        ax2.text(x[i], v + 1.3, f"{v:.1f}%", ha="center", fontsize=8.1, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 45); ax2.set_ylabel("FCF Margin (% of Sales)", fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 11 - Operating Cash Flow, CapEx & Levered Free Cash Flow (FY2023A-FY2031E)", fontsize=11.5, fontweight="bold", pad=10)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", ncol=2, fontsize=8.0)
    finish_fig(fig, "chart_12_free_cash_flow_and_conversion.png", "Merck FY2025 10-K; internal draft Base Case [ASSUMPTION] (FY27E-31E FCF deducts $3.0B/yr BD in cash).")
    log(11, "chart_12_free_cash_flow_and_conversion.png", "CFO, CapEx & Levered Free Cash Flow", "Financial Analysis", "FY2025 10-K & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 13: R&D Investment Breakdown — Core Organic R&D vs. Acquired IPR&D / BD
    # -------------------------------------------------------------------------
    core_rd = read_row_vals(ws_is, find_row(ws_is, "Core Organic R&D")) / 1000.0
    bd_rd = read_row_vals(ws_is, find_row(ws_is, "Acquired IPR&D")) / 1000.0
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(x, core_rd, 0.56, color=NAVY, label="Core Organic MRL R&D ($B, incl. SBC)")
    ax.bar(x, bd_rd, 0.56, bottom=core_rd, color=ORANGE, label="Acquired IPR&D & Recurring BD Replenishment ($B)")
    for i in range(len(YEARS)):
        tot = core_rd[i] + bd_rd[i]
        ax.text(x[i], tot + 0.6, f"${tot:.1f}B", ha="center", fontsize=8.3, fontweight="bold")
    ax.axvline(2.5, color="#595959", linestyle="--", lw=1)
    ax.set_ylim(0, 37); ax.set_xticks(x); ax.set_xticklabels(YEARS, fontsize=9.5)
    ax.set_ylabel("GAAP R&D Expense ($B)", fontweight="bold")
    ax.set_title("Figure 12 - GAAP R&D Composition: Organic MRL Engine vs. BD/IPR&D Replenishment", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_13_rd_intensity_organic_vs_bd.png", "Merck FY2025 10-K, Q3 2026 10-Q; Base Case embeds $3.0B/yr recurring BD replenishment in FY27E-31E [ASSUMPTION].")
    log(12, "chart_13_rd_intensity_organic_vs_bd.png", "Organic R&D vs. BD/IPR&D Replenishment", "Projection Assumptions", "FY2025 10-K & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Trajectories (Revenue & EBITDA)
    # -------------------------------------------------------------------------
    f_yrs = ["26E", "27E", "28E", "29E", "30E", "31E"]
    xf = np.arange(6)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    for k, col, mk in [("BULL", GREEN, "^"), ("BASE", NAVY, "o"), ("BEAR", RED, "v")]:
        rv = [snap[k]["rev"][y]/1000.0 for y in FY_FULL[3:]]
        eb = [snap[k]["ebitda"][y]/1000.0 for y in FY_FULL[3:]]
        ax1.plot(xf, rv, color=col, marker=mk, lw=2.2, label=f"{k.title()} (FY31E: ${rv[-1]:.1f}B)")
        ax2.plot(xf, eb, color=col, marker=mk, lw=2.2, label=f"{k.title()} (FY31E: ${eb[-1]:.1f}B)")
    ax1.set_xticks(xf); ax1.set_xticklabels(f_yrs); ax1.set_ylabel("Revenue ($B)", fontweight="bold")
    ax1.set_title("Consolidated Revenue by Scenario", fontweight="bold"); ax1.legend(loc="upper left", fontsize=8.0)
    ax2.set_xticks(xf); ax2.set_xticklabels(f_yrs); ax2.set_ylabel("GAAP EBITDA ($B)", fontweight="bold")
    ax2.set_title("GAAP EBITDA by Scenario (Post-SBC/BD)", fontweight="bold"); ax2.legend(loc="lower right", fontsize=8.0)
    fig.suptitle("Figure 13 - Bear / Base / Bull Operating Scenarios Across the 2028 KEYTRUDA Cliff", fontsize=11.5, fontweight="bold", y=1.01)
    finish_fig(fig, "chart_14_scenario_revenue_and_ebitda.png", "Internal draft 3-scenario model (Scenarios tab Case 1/2/3 live toggle) [ASSUMPTION].")
    log(13, "chart_14_scenario_revenue_and_ebitda.png", "Bear / Base / Bull Revenue & EBITDA Trajectories", "Scenario Analysis", "Draft Model Scenarios Tab")

    # -------------------------------------------------------------------------
    # CHART 15: U.S. Patent & Biologics Exclusivity Timeline (Gantt 2026-2043)
    # -------------------------------------------------------------------------
    patents = [
        ("KEYTRUDA QLEX (SC)", 2026, 2043, TEAL, "2043 (U.S. SC Patent)"),
        ("ENFLONSIA (RSV)",    2026, 2039, TEAL, "2039 (PTE)"),
        ("CAPVAXIVE (PCV-21)", 2026, 2038, TEAL, "2038"),
        ("WINREVAIR (PAH)",    2026, 2036, BLUE, "2036 Biol. Excl. / 2037 MoU"),
        ("OHTUVAYRE (COPD)",   2026, 2035, BLUE, "2035 (PTE)"),
        ("WELIREG (HIF-2a)",   2026, 2035, BLUE, "2035 (PTE)"),
        ("LENVIMA (Settled)",  2026, 2030, GOLD, "Jul 2030 (Settlement)"),
        ("PREVYMIS (CMV)",     2026, 2029, GOLD, "2029"),
        ("GARDASIL 9 (HPV)",   2026, 2028, ORANGE, "2028 (Complex VLP)"),
        ("KEYTRUDA IV",        2026, 2028, RED,  "2028 (U.S. LOE + IRA)"),
        ("LYNPARZA (Alliance)",2026, 2027, RED,  "2027"),
        ("JANUVIA / BRIDION",  2026, 2026.5, GREY, "2026 (Generic Entry)"),
    ]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    yp = np.arange(len(patents))
    for i, (nm, st, en, col, lbl) in enumerate(patents):
        ax.barh(i, en - st, left=st, height=0.58, color=col, alpha=0.88)
        ax.text(en + 0.25, i, lbl, va="center", ha="left", fontsize=8.3, fontweight="bold")
    ax.axvline(2028, color=RED, linestyle="--", lw=1.3)
    ax.set_yticks(yp); ax.set_yticklabels([p[0] for p in patents], fontsize=9.0)
    ax.invert_yaxis()
    ax.set_xlim(2025.8, 2048.5)
    ax.set_xlabel("Year of Key U.S. Patent / Regulatory Exclusivity Expiration", fontweight="bold")
    ax.set_title("Figure 14 - Merck Key Marketed Portfolio U.S. Exclusivity Runway (FY2025 10-K)", fontsize=11.5, fontweight="bold", pad=10)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_15_patent_loe_exclusivity_timeline.png", "Merck FY2025 Form 10-K (Item 1 Patent Protection Table, pp. 13-14, filed 2026-02-24).")
    log(14, "chart_15_patent_loe_exclusivity_timeline.png", "Key Product U.S. Patent & Exclusivity Runway", "Industry & Competitive", "FY2025 10-K Item 1")

    # -------------------------------------------------------------------------
    # CHART 16: Balance Sheet Leverage & Capital Allocation Trajectory
    # -------------------------------------------------------------------------
    gdebt = read_row_vals(ws_bs, find_row(ws_bs, "Total Gross Financial Debt")) / 1000.0
    cash_bs = read_row_vals(ws_bs, find_row(ws_bs, "Cash and Cash Equivalents")) / 1000.0
    ndebt = read_row_vals(ws_bs, find_row(ws_bs, "Net Debt (Gross Debt")) / 1000.0
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(x - 0.18, gdebt, 0.35, color=NAVY, label="Total Gross Debt ($B)")
    ax.bar(x + 0.18, cash_bs, 0.35, color=TEAL, label="Cash & Equivalents ($B)")
    ax.plot(x, ndebt, color=RED, marker="o", lw=2.2, label="Net Debt ($B)")
    ax.axhline(0, color="#333333", lw=0.8)
    for i, v in enumerate(ndebt):
        ax.text(x[i], v + 1.8, f"${v:.1f}B", ha="center", fontsize=8.0, color=RED, fontweight="bold")
    ax.axvline(2.5, color="#595959", linestyle="--", lw=1)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, fontsize=9.5)
    ax.set_ylim(-12, 64)
    ax.set_ylabel("USD Billions", fontweight="bold")
    ax.set_title("Figure 15 - Balance Sheet Trajectory: Post-M&A Debt Peak ($53.8B) & Deleveraging", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_16_capital_allocation_and_leverage.png", "Merck FY2025 10-K, Q3 2026 10-Q; internal draft Base Case Balance Sheet [ASSUMPTION].")
    log(15, "chart_16_capital_allocation_and_leverage.png", "Gross Debt, Cash & Deleveraging Trajectory", "Financial Analysis", "FY2025 10-K, Q3 10-Q & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 18: GAAP vs. Non-GAAP Diluted EPS Trajectory (Separated!)
    # -------------------------------------------------------------------------
    eps_g = read_row_vals(ws_is, find_row(ws_is, "GAAP Diluted EPS"))
    eps_ng = read_row_vals(ws_is, find_row(ws_is, "Non-GAAP Diluted EPS ($) — Merck"))
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(x - 0.18, eps_g, 0.35, color=NAVY, label="GAAP Diluted EPS ($)")
    ax.bar(x + 0.18, eps_ng, 0.35, color=SKY, label="Non-GAAP Diluted EPS (Merck Basis — incl. BD/IPR&D)")
    for i in range(len(YEARS)):
        ax.text(x[i] - 0.18, eps_g[i] + 0.25, f"${eps_g[i]:.2f}", ha="center", fontsize=7.6, color=NAVY, fontweight="bold")
        ax.text(x[i] + 0.18, eps_ng[i] + 0.25, f"${eps_ng[i]:.2f}", ha="center", fontsize=7.6, color=BLUE, fontweight="bold")
    ax.axvline(2.5, color="#595959", linestyle="--", lw=1)
    ax.set_ylim(0, 12.2); ax.set_xticks(x); ax.set_xticklabels(YEARS, fontsize=9.5)
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold")
    ax.set_title("Figure 16 - GAAP vs. Non-GAAP Diluted EPS Trajectory (FY2023A-FY2031E)", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_18_eps_gaap_vs_nongaap.png", "Merck FY2025 10-K & 8-K Table 2a; internal draft Base Case [ASSUMPTION] (FY26E includes $6.05/sh BD/IPR&D).")
    log(16, "chart_18_eps_gaap_vs_nongaap.png", "GAAP vs. Non-GAAP Diluted EPS Trajectory", "Financial Analysis", "FY2025 10-K & Draft Model")

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)
    # -------------------------------------------------------------------------
    # Grid #1 in DCF tab: Axis row = 56, data rows = 57..61, cols C..G (3..7)
    r_ax = find_row(ws_d, "WACC \\ Terminal Growth")
    g_vals = [float(ws_d.cell(r_ax, c).value) * 100.0 for c in range(3, 8)]
    w_vals = [float(ws_d.cell(r_ax + 1 + i, 2).value) * 100.0 for i in range(5)]
    mat = np.array([[float(ws_d.cell(r_ax + 1 + i, 3 + j).value) for j in range(5)] for i in range(5)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
                cbar_kws={"label": "Implied Share Price ($/sh)"}, linewidths=0.7, linecolor="white", ax=ax)
    # Highlight Base Center Cell (2, 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 17 - DCF Perpetuity Sensitivity Matrix ($/share, EOY Discounting)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", f"Internal draft DCF model (live 5x5 SUMPRODUCT grid); boxed center = Base (USD {mat[2,2]:.2f}); midpoint = USD {cur_px:.2f} close.")
    log(17, "chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 5x5 Heatmap (WACC x g) [CORE]", "Valuation Analysis", "Draft Model DCF Tab")

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
    # -------------------------------------------------------------------------
    pv_exp = float(ws_d["C39"].value) / 1000.0
    pv_tv  = float(ws_d["C42"].value) / 1000.0
    ev_tot = float(ws_d["C43"].value) / 1000.0
    debt_b = -float(ws_d["C13"].value) / 1000.0
    nci_b  = -(float(ws_d["C14"].value) + float(ws_d["C15"].value)) / 1000.0
    cash_b = float(ws_d["C16"].value) / 1000.0
    inv_b  = float(ws_d["C17"].value) / 1000.0
    eq_tot = float(ws_d["C50"].value) / 1000.0

    labels_wf = ["PV Explicit\nUFCFs (5Y)", "PV Terminal\nValue (76.7%)", "Implied\nEV", "Less:\nGross Debt", "Less:\nNCI", "Plus:\nCash/ST Inv", "Plus:\nEq. Inv.", "Implied\nEquity Val."]
    vals_wf = [pv_exp, pv_tv, ev_tot, debt_b, nci_b, cash_b, inv_b, eq_tot]
    bottoms = [0, pv_exp, 0, ev_tot + debt_b, ev_tot + debt_b + nci_b, ev_tot + debt_b + nci_b, ev_tot + debt_b + nci_b + cash_b, 0]
    heights = [pv_exp, pv_tv, ev_tot, abs(debt_b), abs(nci_b), cash_b, inv_b, eq_tot]
    cols_wf = [BLUE, SKY, NAVY, RED, RED, TEAL, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xw = np.arange(len(labels_wf))
    ax.bar(xw, heights, bottom=bottoms, width=0.58, color=cols_wf, alpha=0.9)
    for i, (v, b, h) in enumerate(zip(vals_wf, bottoms, heights)):
        y_txt = b + h + 7
        sign = "" if i in (0, 1, 2, 7) else ("+" if v > 0 else "")
        ax.text(xw[i], y_txt, f"{sign}${v:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.text(7, eq_tot/2, f"${float(ws_d['C52'].value):.2f}\n/share", ha="center", va="center", fontsize=8.2, fontweight="bold", color="white")
    ax.set_xticks(xw); ax.set_xticklabels(labels_wf, fontsize=8.4)
    ax.set_ylim(0, 440)
    ax.set_ylabel("USD Billions", fontweight="bold")
    ax.set_title("Figure 18 - Base Case DCF Enterprise-to-Equity Value Bridge Waterfall", fontsize=11.5, fontweight="bold", pad=10)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Internal draft DCF model (DCF tab, Q3 2026 10-Q balance sheet bridge, 2,487.5M TSM diluted shares).")
    log(18, "chart_29_dcf_value_bridge_waterfall.png", "DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", "Draft Model DCF Tab")

    # -------------------------------------------------------------------------
    # CHART 30: Comps Growth vs. EV/EBITDA Scatter Plot (10 Peers + MRK)
    # -------------------------------------------------------------------------
    peer_tks, peer_gr, peer_ev_eb, peer_fpe = [], [], [], []
    for rr in range(6, 16):
        nm = str(ws_c.cell(rr, 1).value)
        tk = nm.split("(")[-1].split(")")[0].split(",")[0].strip()
        peer_tks.append(tk)
        peer_gr.append(float(ws_c.cell(rr, 7).value) * 100.0)
        peer_ev_eb.append(float(ws_c.cell(rr, 12).value))
        peer_fpe.append(float(ws_c.cell(rr, 13).value))
    mrk_gr = float(ws_c.cell(23, 7).value) * 100.0
    mrk_ev_eb = float(ws_c.cell(23, 12).value)
    mrk_fpe = float(ws_c.cell(23, 13).value)

    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    ax.scatter(peer_gr, peer_ev_eb, s=85, color=BLUE, alpha=0.85, edgecolors=NAVY, lw=1.0, label="Global Biopharma Peers (10)")
    ax.scatter([mrk_gr], [mrk_ev_eb], s=140, color=RED, marker="*", zorder=6, label=f"Merck (MRK): {mrk_gr:.1f}% Gr, {mrk_ev_eb:.1f}x")
    for tk, gx, ey in zip(peer_tks, peer_gr, peer_ev_eb):
        dx = 0.7 if tk != "PFE" else 0.7
        dy = 0.5 if tk not in ("AZN", "NVS") else (-1.2 if tk == "NVS" else 0.6)
        ax.annotate(tk, (gx, ey), xytext=(gx + dx, ey + dy), fontsize=8.5, fontweight="bold", color="#333333")
    ax.annotate("MRK", (mrk_gr, mrk_ev_eb), xytext=(mrk_gr + 0.9, mrk_ev_eb - 1.3), fontsize=9.5, fontweight="bold", color=RED)
    # OLS trendline across peers
    z = np.polyfit(peer_gr, peer_ev_eb, 1)
    xs = np.linspace(min(peer_gr) - 1, max(peer_gr) + 1, 50)
    ax.plot(xs, np.polyval(z, xs), color=GREY, linestyle="--", lw=1.2, label="Peer Regression Trendline")
    ax.set_xlabel("YoY Revenue Growth (%)", fontweight="bold")
    ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold")
    ax.set_title("Figure 19 - Global Biopharma Comps: Revenue Growth vs. EV / LTM EBITDA", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_30_comps_growth_vs_multiple_scatter.png", "Yahoo Finance (2026-11-27 close) & SEC EDGAR LTM Q3 2026 filings (Comparable Companies tab).")
    log(19, "chart_30_comps_growth_vs_multiple_scatter.png", "Comps Revenue Growth vs. EV/EBITDA Scatter", "Valuation Analysis", "Draft Model Comps Tab")

    # -------------------------------------------------------------------------
    # CHART 31: Peer Trading Multiples Comparison (EV/EBITDA & Fwd P/E)
    # -------------------------------------------------------------------------
    all_tks = peer_tks + ["MRK"]
    all_ev = peer_ev_eb + [mrk_ev_eb]
    all_pe = peer_fpe + [mrk_fpe]
    med_ev = float(ws_c["L19"].value)
    med_pe = float(ws_c["M19"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.9))
    order1 = np.argsort(all_ev)
    y1 = np.arange(len(all_tks))
    c1 = [RED if all_tks[i] == "MRK" else BLUE for i in order1]
    ax1.barh(y1, [all_ev[i] for i in order1], color=c1, height=0.62, alpha=0.88)
    ax1.axvline(med_ev, color=NAVY, linestyle="--", lw=1.4, label=f"Peer Median: {med_ev:.1f}x")
    for idx_b, i in enumerate(order1):
        ax1.text(all_ev[i] + 0.4, idx_b, f"{all_ev[i]:.1f}x", va="center", fontsize=8.2, fontweight="bold" if all_tks[i]=="MRK" else "normal")
    ax1.set_yticks(y1); ax1.set_yticklabels([all_tks[i] for i in order1], fontsize=8.8)
    ax1.set_xlim(0, 32); ax1.set_xlabel("EV / LTM EBITDA (x)", fontweight="bold")
    ax1.set_title("EV / LTM EBITDA Comparison", fontweight="bold"); ax1.legend(loc="lower right", fontsize=8.2)

    order2 = np.argsort(all_pe)
    c2 = [RED if all_tks[i] == "MRK" else TEAL for i in order2]
    ax2.barh(y1, [all_pe[i] for i in order2], color=c2, height=0.62, alpha=0.88)
    ax2.axvline(med_pe, color=NAVY, linestyle="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for idx_b, i in enumerate(order2):
        ax2.text(all_pe[i] + 0.4, idx_b, f"{all_pe[i]:.1f}x", va="center", fontsize=8.2, fontweight="bold" if all_tks[i]=="MRK" else "normal")
    ax2.set_yticks(y1); ax2.set_yticklabels([all_tks[i] for i in order2], fontsize=8.8)
    ax2.set_xlim(0, 32); ax2.set_xlabel("Forward P/E (NTM, x)", fontweight="bold")
    ax2.set_title("Forward P/E (NTM) Comparison", fontweight="bold"); ax2.legend(loc="lower right", fontsize=8.2)

    fig.suptitle("Figure 20 - Global Large-Cap Biopharma Trading Multiples Benchmarking", fontsize=11.5, fontweight="bold", y=1.01)
    finish_fig(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance (2026-11-27 close) & SEC EDGAR LTM Q3 2026 filings (Comparable Companies tab).")
    log(20, "chart_31_peer_multiples_comparison.png", "Peer EV/EBITDA & Forward P/E Benchmarking", "Valuation Analysis", "Draft Model Comps Tab")

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "DCF — Perpetuity Growth\n(50% Weight)",
        "DCF — Exit EV/EBITDA\n(25% Weight)",
        "Biopharma Comps\n(25% Weight)",
        "Blended 12M Target\n(100% Weight)",
        "52-Week Trading Range\n(Reference Only)",
    ]
    ff_lows  = [float(ws_v["B6"].value), float(ws_v["B7"].value), float(ws_v["B8"].value), float(ws_v["B10"].value), float(ws_v["B9"].value)]
    ff_highs = [float(ws_v["D6"].value), float(ws_v["D7"].value), float(ws_v["D8"].value), float(ws_v["D10"].value), float(ws_v["D9"].value)]
    ff_bases = [float(ws_v["C6"].value), float(ws_v["C7"].value), float(ws_v["C8"].value), float(ws_v["C10"].value), cur_px]
    ff_cols  = [NAVY, BLUE, TEAL, GOLD, LGREY]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    yf = np.arange(len(ff_methods))
    for i, (m, lo, hi, bs, col) in enumerate(zip(ff_methods, ff_lows, ff_highs, ff_bases, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84)
        ax.scatter([bs], [i], color="white", edgecolors="black", s=55, zorder=5)
        ax.text(lo - 1.8, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 1.8, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.axvline(cur_px, color=RED, linestyle="--", lw=1.9, label=f"Current Price (2026-11-27): ${cur_px:.2f}")
    ax.axvline(tgt_px, color="black", linestyle="-", lw=1.9, label=f"12M Target Price (HOLD): ${tgt_px:.2f}")
    ax.set_yticks(yf); ax.set_yticklabels(ff_methods, fontsize=9.2)
    ax.invert_yaxis()
    ax.set_xlim(78, 195)
    ax.set_xlabel("Implied Share Price ($/share)", fontweight="bold")
    ax.set_title("Figure 21 - Merck & Co. (MRK) Valuation Football Field (Base Case)", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_32_valuation_football_field.png", "Internal draft Valuation Summary tab; current close Yahoo Finance (2026-11-27). White dots denote Base midpoints.")
    log(21, "chart_32_valuation_football_field.png", "Valuation Football Field [CORE]", "Valuation Analysis", "Draft Model Valuation Summary Tab")

    # -------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull & Probability-Weighted Implied Share Prices
    # -------------------------------------------------------------------------
    sc_lbls = ["Bear Case\n(25% Prob)", "Base Case\n(50% Prob)", "Prob.-Weighted\nExpected Value", "Bull Case\n(25% Prob)"]
    sc_vals = [float(ws_v["F29"].value), float(ws_v["F30"].value), float(ws_v["F32"].value), float(ws_v["F31"].value)]
    sc_cols = [RED, NAVY, GOLD, GREEN]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    xs3 = np.arange(4)
    bars = ax.bar(xs3, sc_vals, width=0.52, color=sc_cols, alpha=0.88)
    ax.axhline(cur_px, color="#333333", linestyle="--", lw=1.7, label=f"Current Price: ${cur_px:.2f}")
    for i, (b, v) in enumerate(zip(bars, sc_vals)):
        ret = (v / cur_px - 1) * 100
        ax.text(b.get_x() + b.get_width()/2, v + 3.5, f"${v:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9.2, fontweight="bold")
    ax.set_ylim(0, 225); ax.set_xticks(xs3); ax.set_xticklabels(sc_lbls, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Implied Share Price ($/share)", fontweight="bold")
    ax.set_title("Figure 22 - Bear / Base / Bull & Probability-Weighted Valuation Comparison", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.0)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_33_scenario_implied_prices.png", "Internal draft Valuation Summary tab (exact live Case 1/2/3 toggles) vs. 2026-11-27 close ($141.32).")
    log(22, "chart_33_scenario_implied_prices.png", "Bear / Base / Bull & Prob-Weighted Valuation", "Valuation Analysis", "Draft Model Valuation Summary Tab")

    # -------------------------------------------------------------------------
    # Verify all generated PNGs via Pillow & Write chart_index.txt
    # -------------------------------------------------------------------------
    lines = [
        "MERCK & CO., INC. (NYSE: MRK) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 95,
        f"Total Charts Generated: {len(index_entries)} (including all 4 core priority charts: chart_03, chart_04, chart_28, chart_32)",
        "",
    ]
    for fig_lbl, fn, desc, src in index_entries:
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w, h = im.size
        sz_kb = p.stat().st_size / 1024.0
        assert sz_kb > 30, f"Chart {fn} unexpectedly small ({sz_kb:.1f} KB)"
        lines.append(f"{fig_lbl:10s} | {fn:46s} | {w}x{h}px ({sz_kb:5.1f} KB) | {desc} | Source: {src}")

    lines += [
        "",
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — NO FABRICATION RULE):",
        "- chart_09 (Customer Segmentation) / chart_19 (Customer Acquisition Trends) / chart_20 (SaaS Unit Economics): Not applicable/disclosed for prescription biopharma selling via wholesale distributors and public-sector vaccine channels.",
        "- chart_26 (Debt Maturity Bar) & chart_27 (Detailed Ownership Pie): Summarized directly in narrative/tables from FY2025 10-K Note 10 and 2026 DEF 14A.",
        "- chart_35 (Wall Street Consensus Target Distribution): Omitted because sell-side broker target distribution feed is unavailable without paid MCP subscription.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"SUCCESS: Generated and verified {len(index_entries)} charts at 300 DPI + chart_index.txt")


if __name__ == "__main__":
    main()
