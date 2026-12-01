#!/usr/bin/env python3
"""
Task 4: Institutional 300-DPI Chart Generator for Suncor Energy Inc. (NYSE: SU / TSX: SU.TO)
Generates 22 institutional charts directly from LibreOffice-recalculated SU_Financial_Model_2026-11-30.xlsx
and verified market/filing CSVs, plus chart_index.txt.
"""

from __future__ import annotations

from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mtick
import numpy as np
import pandas as pd
import seaborn as sns
from openpyxl import load_workbook
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[4]
SU_DIR = REPO_ROOT / "research" / "companies" / "SU"
DATA_DIR = SU_DIR / "data"
MODEL_PATH = SU_DIR / "models" / "SU_Financial_Model_2026-11-30.xlsx"
OUT_DIR = SU_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2B8A8A"
GREEN = "#548235"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"


def save_fig(fig, filename: str, source: str) -> Path:
    fig.text(0.01, 0.008, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white", pad_inches=0.18)
    plt.close(fig)
    return out


def style_ax(ax, grid_axis="y"):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis=grid_axis, linestyle="--", alpha=0.35)


def load_csv_series(name: str) -> pd.Series:
    df = pd.read_csv(DATA_DIR / name)
    # First column is Date
    dcol = df.columns[0]
    df[dcol] = pd.to_datetime(df[dcol], utc=True).dt.tz_convert(None)
    s = df.set_index(dcol)["Close"].astype(float)
    s = s.loc[s.index <= pd.Timestamp("2026-11-27 23:59:59")]
    return s.sort_index()


def main():
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_wacc = wb["WACC"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Helper to pull row series across annual cols (FY22A, FY23A, FY24A, FY25A, FY26E..FY31E) -> skip LTM col 6 for clean annual timeline!
    ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
    ANN_LABELS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    LAST_ACTUAL_IDX = 3.5  # vertical dashed divider between FY25A (idx 3) and FY26E (idx 4)

    def get_row(ws, row, cols=ANN_COLS):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    chart_log: list[tuple[str, str, str, str]] = []

    # --------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M Indexed vs. S&P/TSX, XEG.TO, XLE & WTI)
    # --------------------------------------------------------------------------
    su_cad = load_csv_series("su_cad_history.csv")
    tsx = load_csv_series("tsx_history.csv")
    xeg = load_csv_series("xeg_history.csv")
    wti = load_csv_series("wti_history.csv")
    start_dt = pd.Timestamp("2024-11-27")
    df_p = pd.DataFrame({"SU.TO (TSX)": su_cad, "S&P/TSX": tsx, "XEG.TO (Cdn Energy)": xeg, "WTI Crude": wti}).loc[start_dt:].ffill().dropna()
    df_idx = df_p / df_p.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [2.2, 1.0]}, sharex=True)
    ax1.plot(df_p.index, df_p["SU.TO (TSX)"], color=NAVY, linewidth=2.2, label=f"TSX: SU.TO (2026-11-27 Close: C${df_p['SU.TO (TSX)'].iloc[-1]:.2f})")
    ax1.axhline(96.00, color=GREEN, linestyle="--", linewidth=1.4, label="12M Price Target: C$96.00 (Hold)")
    ax1.fill_between(df_p.index, df_p["SU.TO (TSX)"].min() * 0.95, df_p["SU.TO (TSX)"], color=PALE_BLUE, alpha=0.25)
    ax1.set_ylabel("Share Price (CAD)", fontweight="bold")
    ax1.set_title("Figure 1 — Suncor Energy (TSX: SU.TO) 2-Year Share Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax1)

    ax2.plot(df_idx.index, df_idx["SU.TO (TSX)"], color=NAVY, linewidth=1.8, label="SU.TO")
    ax2.plot(df_idx.index, df_idx["XEG.TO (Cdn Energy)"], color=AMBER, linewidth=1.4, label="XEG.TO")
    ax2.plot(df_idx.index, df_idx["S&P/TSX"], color=GREY, linewidth=1.3, linestyle="--", label="S&P/TSX")
    ax2.plot(df_idx.index, df_idx["WTI Crude"], color=TEAL, linewidth=1.2, linestyle=":", label="WTI")
    ax2.set_ylabel("Indexed (100)", fontweight="bold")
    ax2.legend(loc="upper left", ncol=4, frameon=False, fontsize=8)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    style_ax(ax2)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (2024-11-27 to 2026-11-27)")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "2-Year Share Price & Relative Performance vs. TSX / XEG / WTI", "Yahoo Finance (2026-11-27)"))

    # --------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A–FY31E)
    # --------------------------------------------------------------------------
    gross_rev = [v / 1000.0 for v in get_row(ws_is, 5)]
    net_rev = [v / 1000.0 for v in get_row(ws_is, 7)]
    yoy = [None] + [(gross_rev[i] / gross_rev[i - 1] - 1) * 100 for i in range(1, len(gross_rev))]

    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    x = np.arange(len(ANN_LABELS))
    colors = [NAVY if i < 4 else BLUE for i in range(len(ANN_LABELS))]
    bars = ax1.bar(x - 0.18, gross_rev, width=0.36, color=colors, label="IFRS Gross Revenue (C$B)")
    ax1.bar(x + 0.18, net_rev, width=0.36, color=PALE_BLUE, edgecolor=NAVY, linewidth=0.5, label="Net Operating Revenue (C$B)")
    ax1.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.text(LAST_ACTUAL_IDX + 0.15, max(gross_rev) * 0.98, "Forecast [ASSUMPTION] ->", fontsize=8.5, color=DARK_GREY)
    for b in bars:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.0, f"{b.get_height():.1f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS)
    ax1.set_ylabel("Revenue (CAD Billions)", fontweight="bold")
    ax1.set_ylim(0, max(gross_rev) * 1.18)
    ax1.set_title("Figure 2 — Consolidated IFRS Gross & Net Revenue Trajectory (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=10)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=AMBER, marker="o", linewidth=1.8, label="Gross Rev YoY Growth (%)")
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper right", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax1)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_02_revenue_growth.png", "Suncor Form 40-F / Q3 2026 Form 6-K & Financial Model [ASSUMPTION for FY26E-FY31E]")
    chart_log.append(("chart_02_revenue_growth.png", "Financial Analysis", "Consolidated IFRS Gross & Net Revenue Trajectory", "Form 40-F & SU Financial Model"))

    # --------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Operating Segment — Stacked Area
    # --------------------------------------------------------------------------
    os_sco = [v / 1000.0 for v in get_row(ws_rev, 32)]
    os_bit = [v / 1000.0 for v in get_row(ws_rev, 33)]
    ep_rev = [v / 1000.0 for v in get_row(ws_rev, 35)]
    rm_rev = [v / 1000.0 for v in get_row(ws_rev, 39)]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.stackplot(
        x, os_sco, os_bit, ep_rev, rm_rev,
        labels=["Oil Sands — SCO & Diesel", "Oil Sands — Bitumen", "Exploration & Production", "Refining & Marketing"],
        colors=[NAVY, BLUE, TEAL, AMBER], alpha=0.88,
    )
    ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.2)
    ax.text(LAST_ACTUAL_IDX + 0.15, (max(os_sco) + max(rm_rev)) * 1.15, "Projected ->", fontsize=9, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Pre-Elimination Segment Gross Revenue (CAD Billions)", fontweight="bold")
    ax.set_title("Figure 3 — Gross Revenue by Operating Segment & Product Stream (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Suncor Note 5/6 Segment Disclosures & Revenue Model [ASSUMPTION for FY26E-FY31E]")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core)", "Gross Revenue by Operating Segment & Product (Stacked Area)", "Form 40-F Note 5/6 & Revenue Model"))

    # --------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar
    # --------------------------------------------------------------------------
    rev_ca = [v / 1000.0 for v in get_row(ws_rev, 50)]
    rev_us = [v / 1000.0 for v in get_row(ws_rev, 51)]
    rev_intl = [v / 1000.0 for v in get_row(ws_rev, 52)]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.60
    ax.bar(x, rev_ca, w, label="Canada (Oil Sands, E&P, 3 Refineries, Petro-Canada)", color=NAVY)
    ax.bar(x, rev_us, w, bottom=rev_ca, label="United States (Commerce City Refinery & U.S. Retail)", color=LIGHT_BLUE)
    bot2 = np.array(rev_ca) + np.array(rev_us)
    ax.bar(x, rev_intl, w, bottom=bot2, label="Other Foreign (International E&P / Exports)", color=AMBER)
    ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.2)
    for i, tot in enumerate(bot2 + np.array(rev_intl)):
        ax.text(i, tot + 1.0, f"C${tot:.1f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Operating Revenues Net of Royalties (CAD Billions)", fontweight="bold")
    ax.set_ylim(0, max(bot2 + np.array(rev_intl)) * 1.15)
    ax.set_title("Figure 4 — Net Operating Revenues by Geography (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Suncor IFRS Note 6 Geographical Information & Revenue Model [ASSUMPTION for FY26E-FY31E]")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core)", "Net Operating Revenues by Geography (Stacked Bar)", "Form 40-F Note 6 & Revenue Model"))

    # --------------------------------------------------------------------------
    # CHART 05: Upstream Production Growth by Asset & Product Type (mbbls/d)
    # --------------------------------------------------------------------------
    sco_vol = get_row(ws_rev, 18)
    bit_vol = get_row(ws_rev, 19)
    ep_vol = get_row(ws_rev, 24)
    tot_up = get_row(ws_rev, 25)

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.bar(x, sco_vol, 0.58, label="Upgraded Net SCO & Diesel", color=NAVY)
    ax.bar(x, bit_vol, 0.58, bottom=sco_vol, label="Non-Upgraded Bitumen", color=BLUE)
    ax.bar(x, ep_vol, 0.58, bottom=np.array(sco_vol) + np.array(bit_vol), label="Exploration & Production (Ex-Ithaca 2027+)", color=TEAL)
    ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.2)
    for i, t in enumerate(tot_up):
        ax.text(i, t + 14, f"{t:.0f}k", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Production Volume (mbbls/d)", fontweight="bold")
    ax.set_ylim(0, max(tot_up) * 1.15)
    ax.set_title("Figure 5 — Upstream Production Growth & Mix Shift (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=10)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_05_upstream_production_mix.png", "Suncor Operating Summaries (Form 40-F / Q3 2026) & Base Case Model")
    chart_log.append(("chart_05_upstream_production_mix.png", "Company 101 / Operations", "Upstream Production Growth & Mix Shift (mbbls/d)", "Form 40-F & Revenue Model"))

    # --------------------------------------------------------------------------
    # CHART 06: Oil Sands Unit Cash Operating Costs Turnaround (C$/bbl)
    # --------------------------------------------------------------------------
    yrs_cost = ["FY2023A", "FY2024A", "FY2025A", "FY2026E*", "FY2027E", "FY2028E", "FY2030E"]
    os_ops_c = [29.70, 26.90, 26.55, 27.20, 26.20, 25.40, 24.80]
    fh_c = [34.40, 32.80, 33.10, 33.00, 31.80, 30.80, 30.00]
    syn_c = [37.15, 35.15, 33.70, 34.00, 32.80, 32.00, 31.40]
    fig, ax = plt.subplots(figsize=(9, 4.7))
    xc = np.arange(len(yrs_cost))
    ax.plot(xc, os_ops_c, marker="o", linewidth=2.3, color=NAVY, label="Oil Sands Operations (Base + Firebag/MacKay)")
    ax.plot(xc, fh_c, marker="s", linewidth=2.0, color=BLUE, label="Fort Hills (100% WI)")
    ax.plot(xc, syn_c, marker="^", linewidth=2.0, color=AMBER, label="Syncrude (58.74% WI)")
    ax.axvline(2.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for i in [0, 2, 6]:
        ax.text(i, os_ops_c[i] - 1.4, f"C${os_ops_c[i]:.2f}", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(i, syn_c[i] + 0.7, f"C${syn_c[i]:.2f}", ha="center", fontsize=8, color=AMBER, fontweight="bold")
    ax.set_xticks(xc)
    ax.set_xticklabels(yrs_cost)
    ax.set_ylabel("Cash Operating Costs (C$/bbl)", fontweight="bold")
    ax.set_ylim(21, 41)
    ax.set_title("Figure 6 — Rich Kruger Turnaround: Oil Sands Unit Cash Operating Cost Compression", fontsize=12, fontweight="bold", pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_06_oilsands_unit_cash_costs.png", "FY2025 Form 40-F MD&A p.24 & 2026 Guidance / Analyst Forecast [ASSUMPTION]")
    chart_log.append(("chart_06_oilsands_unit_cash_costs.png", "Company 101 / Turnaround", "Oil Sands Unit Cash Operating Costs by Asset (C$/bbl)", "FY2025 MD&A p.24 & Guidance"))

    # --------------------------------------------------------------------------
    # CHART 07: Downstream Refining Throughput, Utilization & Nameplate Capacity
    # --------------------------------------------------------------------------
    ref_thru = get_row(ws_rev, 26)
    ref_cap = get_row(ws_rev, 27)
    ref_util = [v * 100 for v in get_row(ws_rev, 28)]

    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    ax1.bar(x, ref_thru, width=0.55, color=NAVY, alpha=0.88, label="Refinery Crude Throughput (mbbls/d)")
    ax1.step(x, ref_cap, where="mid", color=RED, linewidth=2.0, linestyle="--", label="Nameplate Capacity (466k -> 511k Jan 2026)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS)
    ax1.set_ylabel("Volume (mbbls/d)", fontweight="bold")
    ax1.set_ylim(350, 560)
    ax1.set_title("Figure 7 — Refining Network Throughput, Capacity Expansion (+10%) & Utilization", fontsize=12, fontweight="bold", pad=10)
    ax2 = ax1.twinx()
    ax2.plot(x, ref_util, color=AMBER, marker="o", linewidth=2.0, label="Refinery Utilization (%)")
    ax2.set_ylabel("Utilization (%)", fontweight="bold", color=AMBER)
    ax2.set_ylim(82, 110)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower right", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax1)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_07_refining_throughput_utilization.png", "FY2025 AIF, Q3 2026 ER (511k Nameplate) & Revenue Model")
    chart_log.append(("chart_07_refining_throughput_utilization.png", "Company 101 / Refining", "Refining Throughput, Capacity Expansion & Utilization", "FY2025 AIF & Q3 2026 ER"))

    # --------------------------------------------------------------------------
    # CHART 08: Refinery-by-Refinery FY2025 Throughput & Yield Mix (4 Refineries)
    # --------------------------------------------------------------------------
    refs = ["Edmonton\n(Alberta)", "Montreal\n(Quebec)", "Commerce City\n(Colorado)", "Sarnia\n(Ontario)"]
    gas_y = [43, 40, 50, 47]
    dist_y = [52, 41, 33, 40]
    oth_y = [5, 19, 17, 13]
    thru_25 = [142.7, 149.0, 99.1, 89.5]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    xr = np.arange(len(refs))
    bars = ax1.bar(xr, thru_25, color=[NAVY, BLUE, TEAL, LIGHT_BLUE], width=0.55)
    for b in bars:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 3, f"{b.get_height():.1f}k", ha="center", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(xr)
    ax1.set_xticklabels(refs, fontsize=8.5)
    ax1.set_ylabel("FY2025 Throughput (mbbls/d)", fontweight="bold")
    ax1.set_ylim(0, 175)
    ax1.set_title("FY2025 Crude Throughput by Refinery", fontsize=10.5, fontweight="bold")
    style_ax(ax1)

    ax2.bar(xr, gas_y, 0.55, label="Gasoline %", color=NAVY)
    ax2.bar(xr, dist_y, 0.55, bottom=gas_y, label="Distillates (Diesel/Jet) %", color=AMBER)
    ax2.bar(xr, oth_y, 0.55, bottom=np.array(gas_y) + np.array(dist_y), label="Other %", color=GREY)
    ax2.set_xticks(xr)
    ax2.set_xticklabels(refs, fontsize=8.5)
    ax2.set_ylabel("Product Yield Mix (%)", fontweight="bold")
    ax2.set_ylim(0, 112)
    ax2.set_title("FY2025 Refined Product Yield Mix", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper center", ncol=3, frameon=False, fontsize=7.8)
    style_ax(ax2)
    fig.suptitle("Figure 8 — Suncor Refining Asset Footprint & High-Distillate Product Yield", fontsize=12, fontweight="bold", y=1.01)
    plt.tight_layout(rect=(0, 0.03, 1, 0.96))
    save_fig(fig, "chart_08_refinery_footprint_yields.png", "Suncor FY2025 Annual Information Form (p. 10)")
    chart_log.append(("chart_08_refinery_footprint_yields.png", "Company 101 / Refining", "Refinery-by-Refinery FY2025 Throughput & Yield Mix", "FY2025 AIF p. 10"))

    # --------------------------------------------------------------------------
    # CHART 09: NI 51-101 2P Reserves Breakdown (7,440 mmbbls Gross, 24-Yr RLI)
    # --------------------------------------------------------------------------
    cats = ["Oil Sands\nMining (2P)", "Oil Sands\nIn Situ (2P)", "E&P Canada\nOffshore (2P)"]
    proved = [2597, 2006, 140]
    probable = [860, 1730, 107]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    xres = np.arange(len(cats))
    ax.bar(xres, proved, 0.50, label="Proved (1P): 4,743 mmbbls", color=NAVY)
    ax.bar(xres, probable, 0.50, bottom=proved, label="Probable: 2,698 mmbbls", color=LIGHT_BLUE)
    for i, tot in enumerate(np.array(proved) + np.array(probable)):
        ax.text(i, tot + 100, f"{tot:,} mmbbls", ha="center", fontweight="bold", fontsize=9.5)
    ax.set_xticks(xres)
    ax.set_xticklabels(cats, fontsize=9.5)
    ax.set_ylabel("Gross Reserves (Million Barrels)", fontweight="bold")
    ax.set_ylim(0, 4400)
    ax.set_title("Figure 9 — NI 51-101 Gross Proved & Probable (2P) Reserves (7.44B bbls | ~24-Yr Life)", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_09_reserves_2p_breakdown.png", "Suncor FY2025 AIF (GLJ Ltd. Independent Reserves Report, Effective 2025-12-31)")
    chart_log.append(("chart_09_reserves_2p_breakdown.png", "Company 101 / Reserves", "NI 51-101 2P Oil Sands & E&P Reserves (7.44B bbls)", "FY2025 AIF p. 16"))

    # --------------------------------------------------------------------------
    # CHART 10: Commodity Price & Refining Crack Environment (Historical + Base Deck)
    # --------------------------------------------------------------------------
    wti_s = get_row(ws_rev, 6)
    wcs_diff = [-v for v in get_row(ws_rev, 7)]  # positive discount magnitude
    crack_s = get_row(ws_rev, 10)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    ax1.plot(x, wti_s, marker="o", linewidth=2.2, color=NAVY, label="WTI Crude (US$/bbl)")
    ax1.plot(x, crack_s, marker="s", linewidth=2.0, color=AMBER, label="Suncor 5-2-2-1 Crack (US$/bbl)")
    ax1.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, rotation=35, ha="right", fontsize=8)
    ax1.set_ylabel("US$ / bbl", fontweight="bold")
    ax1.set_title("WTI Crude & 5-2-2-1 Crack Normalization", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper right", fontsize=8)
    style_ax(ax1)

    ax2.bar(x, wcs_diff, width=0.55, color=[RED if i < 2 else TEAL for i in range(len(x))])
    ax2.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax2.annotate("TMX Commissioned\n(May 2024)", xy=(2, 14.7), xytext=(2.4, 17.5),
                 arrowprops=dict(arrowstyle="->", color=DARK_GREY), fontsize=8, fontweight="bold")
    ax2.set_xticks(x)
    ax2.set_xticklabels(ANN_LABELS, rotation=35, ha="right", fontsize=8)
    ax2.set_ylabel("WCS Discount to WTI (US$/bbl)", fontweight="bold")
    ax2.set_ylim(0, 22)
    ax2.set_title("Post-TMX WCS-WTI Differential Compression", fontsize=10.5, fontweight="bold")
    style_ax(ax2)
    fig.suptitle("Figure 10 — Benchmark Commodity & Refining Spread Assumptions (Base Case)", fontsize=12, fontweight="bold", y=1.01)
    plt.tight_layout(rect=(0, 0.03, 1, 0.96))
    save_fig(fig, "chart_10_commodity_crack_deck.png", "Form 40-F / Q3 2026 Business Environment & Base Case Deck [ASSUMPTION]")
    chart_log.append(("chart_10_commodity_crack_deck.png", "Industry / Drivers", "WTI, 5-2-2-1 Crack & Post-TMX WCS-WTI Differential", "Form 40-F & Scenarios Tab"))

    # --------------------------------------------------------------------------
    # CHART 11: IFRS EBITDA & EBIT Margin Evolution (FY22A–FY31E)
    # --------------------------------------------------------------------------
    ebitda_s = [v / 1000.0 for v in get_row(ws_is, 32)]
    ebitda_m = [v * 100 for v in get_row(ws_is, 33)]
    ebit_m = [v * 100 for v in get_row(ws_is, 18)]

    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    bars = ax1.bar(x, ebitda_s, width=0.55, color=[NAVY if i < 4 else BLUE for i in range(len(x))], label="IFRS EBITDA (C$B)")
    ax1.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for b in bars:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.5, f"{b.get_height():.1f}", ha="center", fontsize=8, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS)
    ax1.set_ylabel("IFRS EBITDA (CAD Billions)", fontweight="bold")
    ax1.set_ylim(0, max(ebitda_s) * 1.2)
    ax1.set_title("Figure 11 — IFRS EBITDA, EBITDA Margin & EBIT Margin (SBC 100% Expensed)", fontsize=12, fontweight="bold", pad=10)
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=AMBER, marker="o", linewidth=2.0, label="EBITDA Margin (%)")
    ax2.plot(x, ebit_m, color=GREEN, marker="s", linewidth=1.8, linestyle="--", label="EBIT Margin (%)")
    ax2.set_ylabel("Margin (% of Gross Revenue)", fontweight="bold")
    ax2.set_ylim(10, 48)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax1)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_11_ebitda_and_margins.png", "Suncor Form 40-F & Income Statement Model (SBC 100% Expensed)")
    chart_log.append(("chart_11_ebitda_and_margins.png", "Financial Analysis", "IFRS EBITDA & EBIT Margin Evolution (FY2022A–FY2031E)", "Income Statement Tab"))

    # --------------------------------------------------------------------------
    # CHART 12: AFFO, CapEx & Free Funds Flow (Cash Generation Engine)
    # --------------------------------------------------------------------------
    affo_s = [v / 1000.0 for v in get_row(ws_cf, 14)]
    capex_s = [-v / 1000.0 for v in get_row(ws_cf, 18)]
    fff_s = [v / 1000.0 for v in get_row(ws_cf, 24)]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.bar(x - 0.25, affo_s, 0.25, label="Adjusted Funds From Operations (AFFO)", color=NAVY)
    ax.bar(x, capex_s, 0.25, label="Capital Expenditures (Cash CapEx)", color=GREY)
    ax.bar(x + 0.25, fff_s, 0.25, label="Free Funds Flow (AFFO - CapEx)", color=GREEN)
    ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for i, f in enumerate(fff_s):
        ax.text(i + 0.25, f + 0.4, f"{f:.1f}", ha="center", fontsize=7.5, fontweight="bold", color=GREEN)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("CAD Billions", fontweight="bold")
    ax.set_ylim(0, max(affo_s) * 1.18)
    ax.set_title("Figure 12 — Adjusted Funds From Operations (AFFO), CapEx & Free Funds Flow", fontsize=12, fontweight="bold", pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_12_free_cash_flow.png", "Suncor Form 40-F & Cash Flow Statement Model [ASSUMPTION for FY26E-FY31E]")
    chart_log.append(("chart_12_free_cash_flow.png", "Financial Analysis", "AFFO, CapEx & Free Funds Flow Trajectory", "Cash Flow Statement Tab"))

    # --------------------------------------------------------------------------
    # CHART 13: Shareholder Returns (Buybacks + Dividends) & Share Count Collapse
    # --------------------------------------------------------------------------
    buybacks_s = [-v / 1000.0 for v in get_row(ws_cf, 29)]
    divs_s = [-v / 1000.0 for v in get_row(ws_cf, 30)]
    shares_end = get_row(ws_bs, 45)

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    ax1.bar(x, divs_s, 0.55, label="Common Dividends Paid (C$B)", color=NAVY)
    ax1.bar(x, buybacks_s, 0.55, bottom=divs_s, label="Share Repurchases / NCIB (C$B)", color=LIGHT_BLUE)
    ax1.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS)
    ax1.set_ylabel("Annual Shareholder Returns (CAD Billions)", fontweight="bold")
    ax1.set_ylim(0, max(np.array(divs_s) + np.array(buybacks_s)) * 1.25)
    ax1.set_title("Figure 13 — 100% Excess FFF Capital Return Engine & Ending Share Count Collapse", fontsize=12, fontweight="bold", pad=10)
    ax2 = ax1.twinx()
    ax2.plot(x, shares_end, color=RED, marker="D", linewidth=2.2, label="Ending Basic Shares (Millions)")
    for i in [0, 3, 4, 9]:
        ax2.text(i, shares_end[i] + 25, f"{shares_end[i]:.0f}M", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax2.set_ylabel("Ending Basic Shares (Millions)", fontweight="bold", color=RED)
    ax2.set_ylim(650, 1500)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax1)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_13_capital_returns_share_count.png", "Suncor Form 40-F, Q3 2026 Form 6-K & Cash Flow / Balance Sheet Model")
    chart_log.append(("chart_13_capital_returns_share_count.png", "Financial Analysis", "Shareholder Returns (Dividends + Buybacks) & Share Count Reduction", "CF & BS Tabs"))

    # --------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (FY2027E EBITDA & FFF)
    # --------------------------------------------------------------------------
    scen_names = ["Bear Case\n($55 WTI / $22 Crack)", "Base Case\n($70->$68 WTI / $31->$29)", "Bull Case\n($85 WTI / $38->$35)"]
    eb_sc = [10.72, 19.73, 26.94]
    fff_sc = [4.14, 10.05, 15.54]
    xs = np.arange(3)
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    b1 = ax.bar(xs - 0.18, eb_sc, 0.35, label="FY2027E IFRS EBITDA (C$B)", color=NAVY)
    b2 = ax.bar(xs + 0.18, fff_sc, 0.35, label="FY2027E Free Funds Flow (C$B)", color=TEAL)
    for bars_g in (b1, b2):
        for b in bars_g:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.5, f"C${b.get_height():.1f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xs)
    ax.set_xticklabels(scen_names, fontsize=9)
    ax.set_ylabel("CAD Billions", fontweight="bold")
    ax.set_ylim(0, 31)
    ax.set_title("Figure 14 — Bear / Base / Bull Operating Scenario Stress Test (FY2027E)", fontsize=12, fontweight="bold", pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_14_scenarios_comparison.png", "SU_Financial_Model_2026-11-30.xlsx (Scenarios Tab, Verified Case=1/2/3)")
    chart_log.append(("chart_14_scenarios_comparison.png", "Scenario Analysis", "Bear / Base / Bull FY2027E EBITDA & Free Funds Flow", "Scenarios Tab"))

    # --------------------------------------------------------------------------
    # CHART 15: Segment Pre-Tax AFFO Contribution (FY22A–FY25A + 9M26A vs 9M25A)
    # --------------------------------------------------------------------------
    seg_p = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M 2025A", "9M 2026A"]
    os_affo = [13.83, 10.73, 11.84, 10.52, 8.11, 11.07]
    ep_affo = [3.18, 1.61, 1.61, 1.20, 0.98, 1.78]
    rm_affo = [6.56, 4.27, 3.54, 3.91, 2.73, 7.89]
    xsg = np.arange(len(seg_p))
    fig, ax = plt.subplots(figsize=(9, 4.7))
    ax.bar(xsg, os_affo, 0.55, label="Oil Sands Pre-Tax AFFO", color=NAVY)
    ax.bar(xsg, ep_affo, 0.55, bottom=os_affo, label="E&P Pre-Tax AFFO", color=TEAL)
    ax.bar(xsg, rm_affo, 0.55, bottom=np.array(os_affo) + np.array(ep_affo), label="Refining & Marketing Pre-Tax AFFO", color=AMBER)
    for i, t in enumerate(np.array(os_affo) + np.array(ep_affo) + np.array(rm_affo)):
        ax.text(i, t + 0.5, f"C${t:.1f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xsg)
    ax.set_xticklabels(seg_p)
    ax.set_ylabel("Segment Pre-Tax AFFO (CAD Billions)", fontweight="bold")
    ax.set_ylim(0, 27)
    ax.set_title("Figure 15 — Segment Pre-Tax AFFO Mix: Integrated Downstream Hedge in Action", fontsize=12, fontweight="bold", pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_15_segment_affo_mix.png", "Suncor FY2023/FY2025 Form 40-F & Q3 2026 Form 6-K MD&A Segment Summary")
    chart_log.append(("chart_15_segment_affo_mix.png", "Financial Analysis", "Segment Pre-Tax AFFO Contribution (FY2022A–9M 2026A)", "Form 40-F & Q3 2026 MD&A"))

    # --------------------------------------------------------------------------
    # CHART 16: Balance Sheet De-Leveraging & Net Debt / EBITDA Trajectory
    # --------------------------------------------------------------------------
    cols_bs = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    lbls_bs = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    nd_ex = [v / 1000.0 for v in get_row(ws_bs, 46, cols_bs)]
    nd_inc = [v / 1000.0 for v in get_row(ws_bs, 47, cols_bs)]
    lev = get_row(ws_bs, 48, cols_bs)
    xb = np.arange(len(lbls_bs))

    fig, ax1 = plt.subplots(figsize=(9.2, 4.7))
    ax1.bar(xb - 0.18, nd_inc, 0.36, label="Total Net Debt (Incl. IFRS 16 Leases, C$B)", color=NAVY)
    ax1.bar(xb + 0.18, nd_ex, 0.36, label="Management Net Debt (Ex-Leases, C$B)", color=LIGHT_BLUE)
    ax1.axhline(0, color=DARK_GREY, linewidth=0.9)
    ax1.set_xticks(xb)
    ax1.set_xticklabels(lbls_bs, rotation=25, ha="right", fontsize=8.5)
    ax1.set_ylabel("Net Debt (CAD Billions)", fontweight="bold")
    ax1.set_title("Figure 16 — Fortress Balance Sheet: Net Debt (Ex- & Incl.-Leases) & Leverage Ratio", fontsize=12, fontweight="bold", pad=10)
    ax2 = ax1.twinx()
    ax2.plot(xb, lev, color=AMBER, marker="o", linewidth=2.0, label="Total Net Debt / EBITDA (x)")
    ax2.set_ylabel("Net Debt / EBITDA (x)", fontweight="bold", color=AMBER)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax1)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_16_net_debt_deleveraging.png", "Suncor Form 40-F, Q3 2026 Balance Sheet & Model Projections")
    chart_log.append(("chart_16_net_debt_deleveraging.png", "Balance Sheet / Credit", "Net Debt (Ex-Leases & Incl. IFRS 16) & Leverage Trajectory", "Balance Sheet Tab"))

    # --------------------------------------------------------------------------
    # CHART 17: Fixed-Term Senior Debt Maturity Ladder (FY2025 Note 20, C$M)
    # --------------------------------------------------------------------------
    mat_yrs = ["2026\n(Paid/Due)", "2027", "2028", "2029", "2030", "2032-35", "2037-39", "2042-51"]
    mat_amt = [973, 559, 343, 65, 654, 1738, 2812, 2901]  # Exact FY2025 Note 20 sums to C$10,045M!
    fig, ax = plt.subplots(figsize=(9, 4.5))
    xm = np.arange(len(mat_yrs))
    bars = ax.bar(xm, mat_amt, width=0.58, color=[GREY if i == 0 else NAVY for i in range(len(mat_yrs))])
    for b in bars:
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 55, f"C${b.get_height():,.0f}M", ha="center", fontsize=8, fontweight="bold")
    ax.set_xticks(xm)
    ax.set_xticklabels(mat_yrs, fontsize=8.5)
    ax.set_ylabel("Principal Maturing (CAD Millions)", fontweight="bold")
    ax.set_ylim(0, 3400)
    ax.set_title("Figure 17 — Long-Dated Senior Unsecured Debt Maturity Profile (Total C$10.05B Gross)", fontsize=11.5, fontweight="bold", pad=10)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_17_debt_maturity_ladder.png", "Suncor FY2025 Form 40-F Note 20 (Debt and Credit Facilities, p. 88)")
    chart_log.append(("chart_17_debt_maturity_ladder.png", "Balance Sheet / Credit", "Senior Unsecured Debt Maturity Schedule (FY2025 Note 20)", "FY2025 Form 40-F Note 20"))

    # --------------------------------------------------------------------------
    # CHART 18: WACC Capital Structure & Cost of Capital Decomposition
    # --------------------------------------------------------------------------
    ke = ws_wacc["C9"].value * 100
    kd_at = ws_wacc["C15"].value * 100
    wacc_v = ws_wacc["C30"].value * 100
    ew = ws_wacc["C24"].value * 100
    dw = ws_wacc["C25"].value * 100

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.3))
    wedges, texts, autotexts = ax1.pie(
        [ew, dw], labels=[f"Market Equity\n(C$107.8B)", f"Gross Debt + Leases\n(C$14.4B)"],
        colors=[NAVY, AMBER], autopct="%1.1f%%", startangle=140, textprops={"fontsize": 9},
    )
    for at in autotexts:
        at.set_color("white")
        at.set_fontweight("bold")
    ax1.set_title("Gross Capitalization Weights (E + D)", fontsize=10.5, fontweight="bold")

    bars = ax2.bar(["Cost of Equity\n(CAPM)", "After-Tax\nCost of Debt", "Blended CAD\nWACC"], [ke, kd_at, wacc_v], color=[NAVY, TEAL, GREEN], width=0.52)
    for b in bars:
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.25, f"{b.get_height():.2f}%", ha="center", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("Annual Rate (%)", fontweight="bold")
    ax2.set_ylim(0, 11.0)
    ax2.set_title("CAD Cost of Capital Build (Rf = 3.70%)", fontsize=10.5, fontweight="bold")
    style_ax(ax2)
    fig.suptitle("Figure 18 — Gross-Capitalization WACC Build (8.34% CAD)", fontsize=12, fontweight="bold", y=1.01)
    plt.tight_layout(rect=(0, 0.03, 1, 0.96))
    save_fig(fig, "chart_18_wacc_breakdown.png", "SU_Financial_Model_2026-11-30.xlsx (WACC Tab) & Bank of Canada (2026-11-27)")
    chart_log.append(("chart_18_wacc_breakdown.png", "Valuation / WACC", "Gross-Capitalization WACC Build & Component Breakdown", "WACC Tab"))

    # --------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF Sensitivity 5x5 Heatmap (Float-Safe .2f!)
    # --------------------------------------------------------------------------
    g_vals = [ws_dcf.cell(81, c).value * 100 for c in range(3, 8)]
    w_vals = [ws_dcf.cell(r, 2).value * 100 for r in range(82, 87)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(82, 87)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=93.55,
        cbar_kws={"label": "Implied Share Price (CAD / Share)"},
        linewidths=0.8, linecolor="white", annot_kws={"size": 9.5, "weight": "bold"}, ax=ax,
    )
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("CAD WACC", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 (Core #28) — Perpetuity DCF Sensitivity Heatmap (CAD / Share vs. C$93.55 Spot)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "SU_Financial_Model_2026-11-30.xlsx (DCF Tab Live SUMPRODUCT Grid)")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation (Core)", "DCF Sensitivity 5x5 Heatmap (WACC vs. Terminal Growth g)", "DCF Tab"))

    # --------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall (CAD Billions)
    # --------------------------------------------------------------------------
    pv_fcf = ws_dcf["C50"].value / 1000.0
    pv_tv = ws_dcf["C51"].value / 1000.0
    ev_v = ws_dcf["C52"].value / 1000.0
    debt_v = ws_dcf["C53"].value / 1000.0  # negative
    nci_v = ws_dcf["C55"].value / 1000.0   # negative
    cash_v = ws_dcf["C56"].value / 1000.0  # positive
    hfs_v = ws_dcf["C57"].value / 1000.0   # positive
    eq_v = ws_dcf["C58"].value / 1000.0

    steps = ["PV Explicit\nUFCFs", "PV Terminal\nValue", "Implied\nEV", "Less: Gross\nDebt+Leases", "Less:\nNCI", "Plus:\nCash", "Plus: Ithaca\nNet HFS", "Implied\nEquity Val"]
    vals_w = [pv_fcf, pv_tv, ev_v, debt_v, nci_v, cash_v, hfs_v, eq_v]
    bottoms = [0, pv_fcf, 0, ev_v + debt_v, ev_v + debt_v + nci_v, ev_v + debt_v + nci_v, ev_v + debt_v + nci_v + cash_v, 0]
    heights = [pv_fcf, pv_tv, ev_v, -debt_v, -nci_v, cash_v, hfs_v, eq_v]
    c_bars = [BLUE, LIGHT_BLUE, NAVY, RED, RED, GREEN, TEAL, NAVY]

    fig, ax = plt.subplots(figsize=(9.6, 4.8))
    xw = np.arange(len(steps))
    ax.bar(xw, heights, bottom=bottoms, width=0.58, color=c_bars, edgecolor="white", linewidth=0.7)
    for i, (b, h, raw) in enumerate(zip(bottoms, heights, vals_w)):
        lbl = f"C${raw:+.1f}B" if i in (3, 4, 5, 6) else f"C${raw:.1f}B"
        ax.text(i, b + h + 2.5, lbl, ha="center", fontsize=8, fontweight="bold")
    ax.set_xticks(xw)
    ax.set_xticklabels(steps, fontsize=8.3)
    ax.set_ylabel("CAD Billions", fontweight="bold")
    ax.set_ylim(0, ev_v * 1.18)
    ax.set_title(f"Figure 20 — Base Case Perpetuity DCF Value Bridge (Implied Equity: C${eq_v:.1f}B = C$110.93/sh)", fontsize=11.5, fontweight="bold", pad=10)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "SU_Financial_Model_2026-11-30.xlsx (DCF Tab, Base Case)")
    chart_log.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation / DCF", "DCF Enterprise-to-Equity Value Bridge Waterfall", "DCF Tab"))

    # --------------------------------------------------------------------------
    # CHART 30: Comps Scatter — LTM EBITDA Margin vs. LTM EV/EBITDA Multiple
    # --------------------------------------------------------------------------
    p_names, p_marg, p_ev_eb, p_is_cdn = [], [], [], []
    for r in range(8, 18):
        p_names.append(ws_comps.cell(r, 1).value.split("(")[-1].replace(")", ""))
        p_marg.append(ws_comps.cell(r, 10).value * 100)
        p_ev_eb.append(ws_comps.cell(r, 12).value)
        p_is_cdn.append("Cdn" in str(ws_comps.cell(r, 2).value))
    su_m = ws_comps["J26"].value * 100
    su_ev = ws_comps["L26"].value

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    for nm, mg, evm, is_c in zip(p_names, p_marg, p_ev_eb, p_is_cdn):
        col = TEAL if is_c else GREY
        ax.scatter(mg, evm, s=110, color=col, alpha=0.85, edgecolors="black", linewidth=0.7)
        ax.text(mg + 0.7, evm + 0.08, nm, fontsize=8.5, fontweight="bold" if is_c else "normal")
    ax.scatter(su_m, su_ev, s=190, color=RED, marker="*", zorder=5, edgecolors="black", linewidth=0.8, label="Suncor Energy (SU — LTM)")
    ax.text(su_m + 0.8, su_ev - 0.15, "SU (LTM 4.7x)", fontsize=9, fontweight="bold", color=RED)
    # Legend proxies
    ax.scatter([], [], s=90, color=TEAL, edgecolors="black", label="Canadian Oil Sands Peers (CNQ, CVE, IMO)")
    ax.scatter([], [], s=90, color=GREY, edgecolors="black", label="Global Majors & U.S. Refiners")
    ax.axhline(ws_comps["L21"].value, color=NAVY, linestyle="--", linewidth=1.1, label=f"10-Peer Median EV/EBITDA ({ws_comps['L21'].value:.1f}x)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax.set_xlim(10, 52)
    ax.set_ylim(3.5, 9.6)
    ax.set_title("Figure 21 — Peer Valuation Positioning: EBITDA Margin vs. LTM EV/EBITDA", fontsize=12, fontweight="bold", pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax, grid_axis="both")
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_30_comps_margin_vs_multiple.png", "SU_Financial_Model_2026-11-30.xlsx (Comparable Companies Tab, 2026-11-27)")
    chart_log.append(("chart_30_comps_margin_vs_multiple.png", "Valuation / Comps", "Peer Positioning Scatter: EBITDA Margin vs. EV/EBITDA", "Comparable Companies Tab"))

    # --------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (LTM EV/EBITDA & Fwd P/E)
    # --------------------------------------------------------------------------
    all_tk = p_names + ["SU (LTM)"]
    all_ev = p_ev_eb + [su_ev]
    all_pe = [ws_comps.cell(r, 13).value for r in range(8, 18)] + [ws_comps["M26"].value]
    order = np.argsort(all_ev)[::-1]
    tk_s = [all_tk[i] for i in order]
    ev_s = [all_ev[i] for i in order]
    pe_s = [all_pe[i] for i in order]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
    yp = np.arange(len(tk_s))
    c1 = [RED if "SU" in t else (NAVY if t in ("CNQ", "CVE", "IMO") else LIGHT_BLUE) for t in tk_s]
    ax1.barh(yp, ev_s, color=c1, height=0.62)
    ax1.axvline(ws_comps["L21"].value, color=AMBER, linestyle="--", linewidth=1.4, label=f"Median: {ws_comps['L21'].value:.1f}x")
    for i, v in enumerate(ev_s):
        ax1.text(v + 0.12, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax1.set_yticks(yp)
    ax1.set_yticklabels(tk_s, fontsize=8.5)
    ax1.invert_yaxis()
    ax1.set_xlim(0, 10.2)
    ax1.set_xlabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax1.set_title("LTM EV / EBITDA (Currency-Normalized)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower right", fontsize=8)
    style_ax(ax1, grid_axis="x")

    ax2.barh(yp, pe_s, color=c1, height=0.62)
    ax2.axvline(ws_comps["M21"].value, color=AMBER, linestyle="--", linewidth=1.4, label=f"Median: {ws_comps['M21'].value:.1f}x")
    for i, v in enumerate(pe_s):
        ax2.text(v + 0.15, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax2.set_yticks(yp)
    ax2.set_yticklabels(tk_s, fontsize=8.5)
    ax2.invert_yaxis()
    ax2.set_xlim(0, 15.2)
    ax2.set_xlabel("Forward P/E (x)", fontweight="bold")
    ax2.set_title("Forward P/E (SU = FY27E Normalized)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", fontsize=8)
    style_ax(ax2, grid_axis="x")
    fig.suptitle("Figure 22 — Peer Trading Multiples Benchmark (Canadian Peers Highlighted in Navy)", fontsize=12, fontweight="bold", y=1.01)
    plt.tight_layout(rect=(0, 0.03, 1, 0.96))
    save_fig(fig, "chart_31_peer_multiples_bar.png", "Yahoo Finance 2026-11-27 & SU Comparable Companies Tab")
    chart_log.append(("chart_31_peer_multiples_bar.png", "Valuation / Comps", "Peer Trading Multiples Bar Chart (EV/EBITDA & Fwd P/E)", "Comparable Companies Tab"))

    # --------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field (CAD / Share)
    # --------------------------------------------------------------------------
    methods = [
        "DCF — Perpetuity Growth\n(40% Weight)",
        "DCF — Exit EV/EBITDA\n(20% Weight)",
        "Trading Comps — 10-Peer\nEV/EBITDA (25% Weight)",
        "Trading Comps — Canadian\nPeers EV/EBITDA (Ref.)",
        "Trading Comps — Forward\nP/E (15% Weight)",
        "52-Week Trading Range\n(TSX: SU.TO Ref.)",
    ]
    lows = [ws_val["B6"].value, ws_val["B7"].value, ws_val["B8"].value, ws_comps["F32"].value, ws_val["B9"].value, ws_val["B10"].value]
    highs = [ws_val["D6"].value, ws_val["D7"].value, ws_val["D8"].value, ws_comps["H32"].value, ws_val["D9"].value, ws_val["D10"].value]
    mids = [ws_val["C6"].value, ws_val["C7"].value, ws_val["C8"].value, ws_comps["G32"].value, ws_val["C9"].value, ws_val["C10"].value]
    curr_px = ws_val["B18"].value  # 93.55
    tgt_px = ws_val["C12"].value   # 96.00

    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    yf = np.arange(len(methods))
    f_cols = [NAVY, BLUE, TEAL, LIGHT_BLUE, AMBER, GREY]
    for i, (lo, hi, mid) in enumerate(zip(lows, highs, mids)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=f_cols[i], alpha=0.82)
        ax.scatter(mid, i, color="white", edgecolor="black", s=45, zorder=4)
        ax.text(lo - 1.5, i, f"C${lo:.2f}", va="center", ha="right", fontsize=8.5, fontweight="bold")
        ax.text(hi + 1.5, i, f"C${hi:.2f}", va="center", ha="left", fontsize=8.5, fontweight="bold")
    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current TSX: SU.TO: C${curr_px:.2f} (US$64.80)")
    ax.axvline(tgt_px, color="#000000", linestyle="-", linewidth=2.0, label=f"12M Price Target: C${tgt_px:.2f} (US$67.00 | Hold)")
    ax.set_xlim(38, 152)
    ax.set_yticks(yf)
    ax.set_yticklabels(methods, fontsize=9)
    ax.invert_yaxis()
    ax.set_xlabel("Implied Share Price (CAD / Share)", fontweight="bold")
    ax.set_title("Figure 23 (Core #32) — Suncor Energy Valuation Football Field (CAD / Share)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax, grid_axis="x")
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_32_valuation_football_field.png", "SU_Financial_Model_2026-11-30.xlsx (Valuation Summary & Comps Tabs)")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation (Core)", "Valuation Football Field (Multi-Methodology CAD Range)", "Valuation Summary Tab"))

    # --------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull Implied Share Prices vs. Current Spot (CAD & USD)
    # --------------------------------------------------------------------------
    sc_lbls = ["Bear Case\n(25% Prob.\n$55 WTI)", "Current Spot\n(2026-11-27\nClose)", "Base Case\n(50% Prob.\n$68-$70 WTI)", "Prob.-Weighted\nExpected\nValue", "Bull Case\n(25% Prob.\n$85 WTI)"]
    sc_cad = [37.00, 93.55, 96.00, 97.75, 162.00]
    sc_usd = [26.00, 64.80, 67.00, 68.62, 114.00]
    sc_cols = [RED, GREY, NAVY, TEAL, GREEN]

    fig, ax = plt.subplots(figsize=(9, 4.7))
    xsc = np.arange(len(sc_lbls))
    bars = ax.bar(xsc, sc_cad, width=0.55, color=sc_cols, alpha=0.9)
    ax.axhline(93.55, color=RED, linestyle="--", linewidth=1.2, alpha=0.7)
    for i, (c_v, u_v) in enumerate(zip(sc_cad, sc_usd)):
        ax.text(i, c_v + 3.5, f"C${c_v:.2f}\n(US${u_v:.2f})", ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xsc)
    ax.set_xticklabels(sc_lbls, fontsize=8.8)
    ax.set_ylabel("Implied Share Price (CAD / Share)", fontweight="bold")
    ax.set_ylim(0, 190)
    ax.set_title("Figure 24 — Risk / Reward Profile: Bear / Base / Bull Targets vs. Current Price", fontsize=12, fontweight="bold", pad=10)
    style_ax(ax)
    plt.tight_layout(rect=(0, 0.03, 1, 1))
    save_fig(fig, "chart_33_scenario_implied_prices.png", "SU_Financial_Model_2026-11-30.xlsx (Valuation Summary, CAD=X 1.4245)")
    chart_log.append(("chart_33_scenario_implied_prices.png", "Valuation / Scenarios", "Bear / Base / Bull & Probability-Weighted Target Prices", "Valuation Summary Tab"))

    # Write chart_index.txt
    lines = [
        "SUNCOR ENERGY INC. (NYSE: SU / TSX: SU.TO) — CHART INDEX",
        "Generated: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 92,
        f"Total Charts Generated: {len(chart_log)}",
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fn, sec, title, src) in enumerate(chart_log, start=1):
        img = Image.open(OUT_DIR / fn)
        sz_kb = (OUT_DIR / fn).stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fn} | {sec} | {title} | {img.size[0]}x{img.size[1]}px ({sz_kb:.0f} KB) | Source: {src}")
    lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- SaaS / Consumer Cohort Retention, ARR/NDR, CAC Payback, and Store-Count Economics: Not applicable to an integrated oil sands & refining energy major.",
        "- Customer Concentration Breakdown: Not applicable (no external customer >= 10% of consolidated revenue per FY2025 Form 40-F).",
        "- Precedent M&A Football Field Bar: Omitted (0% weight; no foreseeable control-premium takeover catalyst for C$108B Canadian flagship).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Successfully generated {len(chart_log)} institutional 300-DPI charts in {OUT_DIR}")


if __name__ == "__main__":
    main()
