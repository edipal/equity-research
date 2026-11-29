#!/usr/bin/env python3
"""
Task 4 Chart Generation Script for Airbus SE (AIR.PA) Initiating Coverage.
Reads cached formula values directly from the LibreOffice-recalculated Excel model
(data_only=True) and verified 2Y daily price histories from Yahoo Finance.
Outputs 20 publication-grade 300 DPI PNG charts + chart_index.txt.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import seaborn as sns
from PIL import Image

MODEL_PATH = Path("research/companies/AIR.PA/models/AIR_Financial_Model_2026-11-28.xlsx")
OUT_DIR = Path("research/companies/AIR.PA/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GRAY = "#7F7F7F"
LGRAY = "#D9E1F2"
PALETTE = [NAVY, BLUE, SKY, GREEN, ORANGE, GRAY]


def finish_fig(fig, out_name: str, source_text: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    out_path = OUT_DIR / out_name
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_sum = wb["Valuation Summary"]

    # Annual columns: FY22A(2), FY23A(3), FY24A(4), FY25A(5), FY26E(7), FY27E(8), FY28E(9), FY29E(10), FY30E(11)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    proj_lbls = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    def get_row(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    chart_log = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs EURO STOXX 50 & CAC 40)
    # -------------------------------------------------------------------------
    air_df = pd.read_csv("/tmp/air_hist.csv", parse_dates=["Date"]).set_index("Date")
    sx_df = pd.read_csv("/tmp/sx5e_hist.csv", parse_dates=["Date"]).set_index("Date")
    cac_df = pd.read_csv("/tmp/cac_hist.csv", parse_dates=["Date"]).set_index("Date")
    air_df.index = pd.to_datetime(air_df.index, utc=True).tz_convert(None)
    sx_df.index = pd.to_datetime(sx_df.index, utc=True).tz_convert(None)
    cac_df.index = pd.to_datetime(cac_df.index, utc=True).tz_convert(None)
    df_m = pd.DataFrame({
        "AIR": air_df["Close"],
        "SX5E": sx_df["Close"],
        "CAC": cac_df["Close"],
    }).dropna()
    df_norm = df_m / df_m.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.2), gridspec_kw={"height_ratios": [3.2, 1.0]}, sharex=True)
    ax1.plot(df_m.index, df_m["AIR"], color=NAVY, lw=2.0, label=f"Airbus SE (AIR.PA): €{df_m['AIR'].iloc[-1]:.2f} (+{(df_norm['AIR'].iloc[-1]-100):.1f}%)")
    ax1_r = ax1.twinx()
    ax1_r.plot(df_norm.index, df_norm["SX5E"], color=ORANGE, lw=1.3, ls="--", label=f"EURO STOXX 50 (Rebased 100, +{(df_norm['SX5E'].iloc[-1]-100):.1f}%)")
    ax1_r.plot(df_norm.index, df_norm["CAC"], color=GRAY, lw=1.1, ls=":", label=f"CAC 40 (Rebased 100, +{(df_norm['CAC'].iloc[-1]-100):.1f}%)")
    ax1.axhline(246.0, color=GREEN, ls="-.", lw=1.3, label="12M Target Price: €246.00 (+25.7%)")
    ax1.set_ylabel("AIR.PA Share Price (EUR)", fontweight="bold", color=NAVY)
    ax1_r.set_ylabel("Index (Rebased = 100)", fontweight="bold", color=GRAY)
    ax1.set_title("Figure 1 - Airbus SE (AIR.PA) 24-Month Share Price Performance vs. Benchmarks", fontsize=12, fontweight="bold", pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax1_r.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.0, frameon=True, facecolor="white", framealpha=0.85)
    ax1.spines["top"].set_visible(False)
    ax1_r.spines["top"].set_visible(False)

    vol = air_df.loc[df_m.index, "Volume"] / 1e6
    ax2.bar(df_m.index, vol, color=SKY, alpha=0.7, width=1.5)
    ax2.set_ylabel("Vol (M)", fontsize=9, fontweight="bold")
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    finish_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (AIR.PA, ^STOXX50E, ^FCHI) daily closes through 2026-11-27; internal draft target.")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Yahoo Finance daily closes (2024-11-27 to 2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A–FY30E)
    # -------------------------------------------------------------------------
    revs = [v / 1e3 for v in get_row(ws_is, 5)]
    rev_g = [0.0] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_lbls))
    bar_cols = [NAVY] * 4 + [BLUE] * 5
    bars = ax.bar(x, revs, width=0.58, color=bar_cols, alpha=0.9, label="Consolidated Revenue (€B)")
    for b, v in zip(bars, revs):
        ax.text(b.get_x() + b.get_width() / 2, v + 1.5, f"€{v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax.text(3.65, max(revs) * 0.96, "Projected (E) ->", fontsize=9, color="#595959", fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.0, label="YoY Growth (%)")
    ax2.set_ylim(0, 18)
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax.set_ylabel("Consolidated Revenue (€ Billions)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, max(revs) * 1.18)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontweight="bold")
    ax.set_title("Figure 2 - Consolidated Revenue Trajectory & YoY Growth (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    finish_fig(fig, "chart_02_revenue_growth.png", "Airbus FY22–FY25 Releases; internal draft model Base Case [ASSUMPTION] for FY26E–FY30E.")
    chart_log.append(("chart_02_revenue_growth.png", "Financial Performance", "Income Statement tab (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY): Revenue by Reportable Segment — Stacked Area
    # -------------------------------------------------------------------------
    seg_comm = [v / 1e3 for v in get_row(ws_rev, 6)]
    seg_ds = [v / 1e3 for v in get_row(ws_rev, 10)]
    seg_heli = [v / 1e3 for v in get_row(ws_rev, 8)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(x, seg_comm, seg_ds, seg_heli, labels=["Airbus (Commercial Aircraft)", "Airbus Defence & Space", "Airbus Helicopters"], colors=[NAVY, BLUE, GREEN], alpha=0.88)
    ax.axvline(3.0, color="#404040", ls="--", lw=1.2)
    ax.text(3.15, (max(seg_comm) + max(seg_ds) + max(seg_heli)) * 0.93, "Projected (E) ->", fontsize=9, color="#404040", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontweight="bold")
    ax.set_ylabel("Gross Segment Revenue (€ Billions, pre-Elim.)", fontweight="bold")
    ax.set_title("Figure 3 - Revenue by Reportable Business Segment (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Airbus FY22–FY25 Releases; internal draft Revenue Model [ASSUMPTION] for FY26E–FY30E.")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (Core Priority)", "Revenue Model tab (Segments)"))

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY): Revenue by Geography — Stacked Bar
    # -------------------------------------------------------------------------
    geo_names = ["Asia-Pacific", "Europe", "North America", "Middle East", "Latin America", "Other Regions"]
    geo_vals = [[v / 1e3 for v in get_row(ws_rev, 29 + i)] for i in range(6)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    bottom = np.zeros(len(ann_lbls))
    for i, (gname, gvals) in enumerate(zip(geo_names, geo_vals)):
        arr = np.array(gvals)
        ax.bar(x, arr, width=0.60, bottom=bottom, label=gname, color=PALETTE[i % len(PALETTE)], alpha=0.90)
        bottom += arr
    ax.axvline(3.5, color="#404040", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontweight="bold")
    ax.set_ylabel("Consolidated Revenue (€ Billions)", fontweight="bold")
    ax.set_title("Figure 4 - Consolidated Revenue by Geographic Region (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Airbus FY23–FY25 Annual Reports / Results Presentations; internal draft Revenue Model [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (Core Priority)", "Revenue Model tab (Geography)"))

    # -------------------------------------------------------------------------
    # CHART 05: Commercial Aircraft Deliveries by Programme Family (FY22A–FY30E)
    # -------------------------------------------------------------------------
    d_a220 = get_row(ws_rev, 20)
    d_a320 = get_row(ws_rev, 21)
    d_a330 = get_row(ws_rev, 22)
    d_a350 = get_row(ws_rev, 23)
    d_tot = get_row(ws_rev, 24)
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    b = np.zeros(len(ann_lbls))
    for lbl, vals, colr in [("A320neo Family", d_a320, NAVY), ("A220 Family", d_a220, SKY), ("A350 Family (incl. A350F)", d_a350, GREEN), ("A330neo Family", d_a330, ORANGE)]:
        arr = np.array(vals)
        ax.bar(x, arr, width=0.60, bottom=b, label=lbl, color=colr, alpha=0.9)
        b += arr
    for xi, tot in zip(x, d_tot):
        ax.text(xi, tot + 18, f"{int(round(tot))}", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.axvline(3.5, color="#404040", ls="--", lw=1.1)
    ax.set_ylim(0, max(d_tot) * 1.16)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontweight="bold")
    ax.set_ylabel("Commercial Aircraft Delivered (Units)", fontweight="bold")
    ax.set_title("Figure 5 - Commercial Aircraft Deliveries by Programme Family (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_05_commercial_deliveries_by_family.png", "Airbus FY22–FY25 & 9M26 Releases; internal draft model Base Case [ASSUMPTION] for FY26E–FY30E.")
    chart_log.append(("chart_05_commercial_deliveries_by_family.png", "Company 101 / Operations", "Revenue Model tab (Deliveries KPIs)"))

    # -------------------------------------------------------------------------
    # CHART 06: Record Order Backlog Evolution & Duopoly Comparison
    # -------------------------------------------------------------------------
    bl_yrs = ["YE 2021", "YE 2022", "YE 2023", "YE 2024", "YE 2025", "Sep 2026"]
    air_bl = [7082, 7239, 8598, 8658, 8754, 9310]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4), gridspec_kw={"width_ratios": [1.35, 1.0]})
    bx = np.arange(len(bl_yrs))
    bars = ax1.bar(bx, air_bl, color=[NAVY]*5 + [GREEN], width=0.58)
    for br, v in zip(bars, air_bl):
        ax1.text(br.get_x() + br.get_width()/2, v + 140, f"{v:,}", ha="center", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(bx)
    ax1.set_xticklabels(bl_yrs, fontsize=8.5, fontweight="bold")
    ax1.set_ylim(0, 10800)
    ax1.set_ylabel("Commercial Backlog (Aircraft Units)", fontweight="bold")
    ax1.set_title("Airbus Commercial Backlog Trajectory", fontsize=10.5, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Panel 2: Sep 2026 OEM Backlog Comparison
    oems = ["Airbus", "Boeing", "COMAC\n(C909+C919*)"]
    oem_bl = [9310, 6300, 1000]
    b2 = ax2.bar(oems, oem_bl, color=[NAVY, ORANGE, GRAY], width=0.52)
    for br, v in zip(b2, oem_bl):
        ax2.text(br.get_x() + br.get_width()/2, v + 160, f"{v:,}+", ha="center", fontsize=9, fontweight="bold")
    ax2.set_ylim(0, 10800)
    ax2.set_title("Commercial Backlog Comparison (Sep 2026)", fontsize=10.5, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 6 - Airbus Commercial Backlog Expansion & Competitive Duopoly Lead", fontsize=12, fontweight="bold", y=0.99)
    finish_fig(fig, "chart_06_backlog_duopoly_lead.png", "Airbus FY22–9M26 Releases (2026-10-28), Boeing Q3 2026 10-Q, AeroCorner/IBA (2026-11-16). *COMAC unaudited domestic orders.")
    chart_log.append(("chart_06_backlog_duopoly_lead.png", "Company 101 / Competitive", "Airbus & Boeing 9M 2026 Releases"))

    # -------------------------------------------------------------------------
    # CHART 07: Airbus vs Boeing vs COMAC Annual Deliveries (2022–9M26)
    # -------------------------------------------------------------------------
    p_lbls = ["FY2022", "FY2023", "FY2024", "FY2025", "9M 2026"]
    a_del = [661, 735, 766, 793, 547]
    b_del = [480, 528, 348, 600, 475]
    c_del = [1,   4,   13,  15,  11]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    px = np.arange(len(p_lbls))
    w = 0.26
    r1 = ax.bar(px - w, a_del, w, label="Airbus SE", color=NAVY)
    r2 = ax.bar(px,     b_del, w, label="Boeing", color=ORANGE)
    r3 = ax.bar(px + w, c_del, w, label="COMAC (C919)", color=GRAY)
    for bars_g in (r1, r2, r3):
        for br in bars_g:
            h = br.get_height()
            ax.text(br.get_x() + br.get_width()/2, h + 12, f"{int(h)}", ha="center", fontsize=8.2, fontweight="bold")
    ax.set_xticks(px)
    ax.set_xticklabels(p_lbls, fontweight="bold")
    ax.set_ylim(0, 920)
    ax.set_ylabel("Commercial Aircraft Delivered (Units)", fontweight="bold")
    ax.set_title("Figure 7 - Commercial Airliner Deliveries: Airbus vs. Boeing vs. COMAC (2022–9M 2026)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_07_airbus_vs_boeing_deliveries.png", "Airbus & Boeing FY22–9M26 Releases; AeroCorner/Air Data News (2026-11-16) for COMAC C919.")
    chart_log.append(("chart_07_airbus_vs_boeing_deliveries.png", "Competitive Landscape", "Airbus, Boeing & COMAC 2022–9M26 filings"))

    # -------------------------------------------------------------------------
    # CHART 08: Airbus Global Market Forecast (2026–2045 TAM Breakdown)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.4))
    ax1.pie([34070, 7990], labels=["Single-Aisle\n34,070 (81%)", "Widebody\n7,990 (19%)"], colors=[NAVY, SKY], autopct="", startangle=140, wedgeprops={"edgecolor": "white", "linewidth": 1.5})
    ax1.set_title("By Aircraft Category (42,060 Total)", fontsize=10.5, fontweight="bold")
    ax2.pie([22240, 19820], labels=["Fleet Growth\n22,240 (53%)", "Fleet Replacement\n19,820 (47%)"], colors=[BLUE, GREEN], autopct="", startangle=140, wedgeprops={"edgecolor": "white", "linewidth": 1.5})
    ax2.set_title("By Demand Driver (2026–2045)", fontsize=10.5, fontweight="bold")
    fig.suptitle("Figure 8 - Global 20-Year Commercial Aircraft Demand (42,060 New Jets, ~€3.1T TAM)", fontsize=12, fontweight="bold", y=0.98)
    finish_fig(fig, "chart_08_gmf_2026_2045_tam.png", "Airbus Global Market Forecast 2026–2045 (published 2026-07-08); implied TAM [ASSUMPTION].")
    chart_log.append(("chart_08_gmf_2026_2045_tam.png", "Market Opportunity (TAM)", "Airbus GMF 2026-2045 Press Release (2026-07-08)"))

    # -------------------------------------------------------------------------
    # CHART 09: Segment EBIT Adjusted Evolution (Commercial / Heli / D&S Turnaround)
    # -------------------------------------------------------------------------
    ebit_periods = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M 2025A", "9M 2026A"]
    e_comm = [4600, 4818, 5093, 5470, 3270, 3362]
    e_heli = [639,  735,  818,  925,  495,  445]
    e_ds   = [384,  229, -566,  798,  420,  672]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ex = np.arange(len(ebit_periods))
    w = 0.25
    ax.bar(ex - w, e_comm, w, label="Commercial Aircraft", color=NAVY)
    ax.bar(ex,     e_heli, w, label="Airbus Helicopters", color=SKY)
    ax.bar(ex + w, e_ds,   w, label="Defence & Space (Turnaround)", color=GREEN)
    ax.axhline(0, color="black", lw=0.8)
    for xi, v in zip(ex + w, e_ds):
        ax.text(xi, v + (120 if v >= 0 else -260), f"€{v:,}M", ha="center", fontsize=8.0, fontweight="bold", color=RED if v < 0 else GREEN)
    ax.set_xticks(ex)
    ax.set_xticklabels(ebit_periods, fontweight="bold")
    ax.set_ylabel("Segment EBIT Adjusted (€ Millions)", fontweight="bold")
    ax.set_title("Figure 9 - Segment EBIT Adjusted & Defence and Space Turnaround (FY22A–9M26A)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_09_segment_ebit_turnaround.png", "Airbus FY23, FY24, FY25 & 9M 2026 Official Results Releases (2026-10-28).")
    chart_log.append(("chart_09_segment_ebit_turnaround.png", "Segment Profitability", "Airbus Official Press Releases (FY22A–9M26A)"))

    # -------------------------------------------------------------------------
    # CHART 10: Gross Margin & Operating Margin Expansion (FY22A–FY30E)
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in get_row(ws_is, 9)]
    ebit_rep_m = [v * 100 for v in get_row(ws_is, 17)]
    ebit_adj_m = [v * 100 for v in get_row(ws_is, 20)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.3, label="Gross Margin (%)")
    ax.plot(x, ebit_adj_m, color=GREEN, marker="s", lw=2.1, label="EBIT Adjusted Margin (%)")
    ax.plot(x, ebit_rep_m, color=ORANGE, marker="^", lw=1.8, ls="--", label="IFRS EBIT (Reported) Margin (%)")
    for xi, v in zip(x, gm):
        ax.text(xi, v + 0.45, f"{v:.1f}%", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
    for xi, v in zip(x, ebit_adj_m):
        ax.text(xi, v - 1.15, f"{v:.1f}%", ha="center", fontsize=8.0, color=GREEN, fontweight="bold")
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax.set_ylim(4, 21)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontweight="bold")
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax.set_title("Figure 10 - Gross Margin, EBIT Adjusted & IFRS EBIT Margin Trajectory (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_10_gross_and_ebit_margins.png", "Airbus FY22–FY25 Releases; internal draft Income Statement [ASSUMPTION] for FY26E–FY30E.")
    chart_log.append(("chart_10_gross_and_ebit_margins.png", "Financial Performance", "Income Statement tab (Margins)"))

    # -------------------------------------------------------------------------
    # CHART 11: IFRS EBITDA & EBITDA Margin (FY22A–FY30E)
    # -------------------------------------------------------------------------
    ebitda = [v / 1e3 for v in get_row(ws_is, 37)]
    ebitda_m = [v * 100 for v in get_row(ws_is, 38)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    bars = ax.bar(x, ebitda, color=[NAVY]*4 + [BLUE]*5, width=0.56, alpha=0.9, label="IFRS EBITDA (€B)")
    for br, v in zip(bars, ebitda):
        ax.text(br.get_x() + br.get_width()/2, v + 0.35, f"€{v:.1f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x, ebitda_m, color=GREEN, marker="o", lw=2.2, label="IFRS EBITDA Margin (%)")
    ax2.set_ylim(8, 20)
    ax2.set_ylabel("IFRS EBITDA Margin (%)", fontweight="bold", color=GREEN)
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax.set_ylim(0, max(ebitda) * 1.22)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontweight="bold")
    ax.set_ylabel("IFRS EBITDA (€ Billions)", fontweight="bold", color=NAVY)
    ax.set_title("Figure 11 - IFRS EBITDA Growth & Margin Expansion (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    finish_fig(fig, "chart_11_ebitda_and_margin.png", "Airbus FY22–FY25 Releases; internal draft Income Statement [ASSUMPTION] for FY26E–FY30E.")
    chart_log.append(("chart_11_ebitda_and_margin.png", "Financial Performance", "Income Statement tab (EBITDA)"))

    # -------------------------------------------------------------------------
    # CHART 12: Free Cash Flow & FCF Margin Trajectory (FY22A–FY30E)
    # -------------------------------------------------------------------------
    fcf = [v / 1e3 for v in get_row(ws_cf, 29)]
    fcf_m = [v * 100 for v in get_row(ws_cf, 30)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    bars = ax.bar(x, fcf, color=[NAVY]*4 + [GREEN]*5, width=0.56, alpha=0.88, label="Levered Free Cash Flow (€B)")
    for br, v in zip(bars, fcf):
        ax.text(br.get_x() + br.get_width()/2, v + 0.25, f"€{v:.1f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="s", lw=2.0, label="FCF Margin (% of Revenue)")
    ax2.set_ylim(0, 16)
    ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=ORANGE)
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax.set_ylim(0, max(fcf) * 1.24)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontweight="bold")
    ax.set_ylabel("Levered Free Cash Flow (€ Billions)", fontweight="bold", color=NAVY)
    ax.set_title("Figure 12 - Levered Free Cash Flow & FCF Margin Expansion (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    finish_fig(fig, "chart_12_free_cash_flow.png", "Airbus IFRS Cash Flow Statements; internal draft Cash Flow Statement [ASSUMPTION] for FY26E–FY30E.")
    chart_log.append(("chart_12_free_cash_flow.png", "Financial Performance", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Diluted EPS & Shareholder Capital Returns (Dividends + €5B Buyback)
    # -------------------------------------------------------------------------
    eps = get_row(ws_is, 35)
    divs = [-v / 1e3 for v in get_row(ws_cf, 21)]
    bb = [-v / 1e3 for v in get_row(ws_cf, 22)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5))
    b1 = ax1.bar(x, eps, color=[NAVY]*4 + [BLUE]*5, width=0.58)
    for br, v in zip(b1, eps):
        ax1.text(br.get_x() + br.get_width()/2, v + 0.3, f"€{v:.2f}", ha="center", fontsize=7.6, fontweight="bold")
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=35, ha="right", fontsize=8.2)
    ax1.set_ylim(0, max(eps) * 1.18)
    ax1.set_ylabel("Diluted EPS (EUR)", fontweight="bold")
    ax1.set_title("IFRS Diluted EPS Compounding", fontsize=10.5, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.bar(x, divs, color=NAVY, width=0.58, label="Cash Dividends (€B)")
    ax2.bar(x, bb, bottom=divs, color=GREEN, width=0.58, label="Share Buybacks (€B)")
    ax2.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax2.set_xticks(x)
    ax2.set_xticklabels(ann_lbls, rotation=35, ha="right", fontsize=8.2)
    ax2.set_ylabel("Annual Cash Returned (€ Billions)", fontweight="bold")
    ax2.set_title("Shareholder Capital Returns (€5B Buyback)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 13 - Diluted EPS Trajectory & Capital Return Acceleration (FY22A–FY30E)", fontsize=12, fontweight="bold", y=0.99)
    finish_fig(fig, "chart_13_eps_and_capital_returns.png", "Airbus Releases (incl. Nov 9, 2026 €5B buyback launch); internal draft model [ASSUMPTION].")
    chart_log.append(("chart_13_eps_and_capital_returns.png", "Financial Performance", "Income Statement & Cash Flow Statement tabs"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (FY29E EBIT & Target Price)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_ebit29 = [8.14, 12.58, 15.40]
    sc_tgt = [155.64, 246.08, 320.69]
    b1 = ax1.bar(sc_names, sc_ebit29, color=[RED, NAVY, GREEN], width=0.52, alpha=0.88)
    ax1.axhspan(12.0, 13.0, color=SKY, alpha=0.25, label="Mgmt FY29 Target (€12–13B)")
    for br, v in zip(b1, sc_ebit29):
        ax1.text(br.get_x() + br.get_width()/2, v + 0.35, f"€{v:.2f}B", ha="center", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 18)
    ax1.set_ylabel("FY2029E EBIT Adjusted (€ Billions)", fontweight="bold")
    ax1.set_title("FY2029E EBIT vs. Management Plan", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(sc_names, sc_tgt, color=[RED, NAVY, GREEN], width=0.52, alpha=0.88)
    ax2.axhline(195.72, color="black", ls="--", lw=1.4, label="Current Price (€195.72)")
    for br, v in zip(b2, sc_tgt):
        up = (v / 195.72 - 1) * 100
        ax2.text(br.get_x() + br.get_width()/2, v + 7, f"€{v:.0f}\n({up:+.1f}%)", ha="center", fontsize=8.8, fontweight="bold")
    ax2.set_ylim(0, 380)
    ax2.set_ylabel("Implied 12M Blended Value (EUR/sh)", fontweight="bold")
    ax2.set_title("Scenario Valuation Outcomes", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Operating & Valuation Outcomes", fontsize=12, fontweight="bold", y=0.99)
    finish_fig(fig, "chart_14_scenarios_comparison.png", "Airbus Jul 2026 Business Update; internal draft Scenarios & Valuation Summary tabs [ASSUMPTION].")
    chart_log.append(("chart_14_scenarios_comparison.png", "Scenario Analysis", "Scenarios & Valuation Summary tabs"))

    # -------------------------------------------------------------------------
    # CHART 15: Fortress Net Cash Balance Sheet & Liquidity Evolution
    # -------------------------------------------------------------------------
    g_cash = [v / 1e3 for v in get_row(ws_bs, 43)]
    g_debt = [v / 1e3 for v in get_row(ws_bs, 44)]
    n_cash = [v / 1e3 for v in get_row(ws_bs, 45)]
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    w = 0.28
    ax.bar(x - w, g_cash, w, label="Official Gross Cash & Securities (€B)", color=NAVY)
    ax.bar(x,     g_debt, w, label="Financing Liabilities / Gross Debt (€B)", color=ORANGE)
    ax.bar(x + w, n_cash, w, label="Consolidated Net Cash (€B)", color=GREEN)
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    for xi, v in zip(x + w, n_cash):
        ax.text(xi, v + 0.8, f"€{v:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=GREEN)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontweight="bold")
    ax.set_ylim(0, max(g_cash) * 1.15)
    ax.set_ylabel("EUR Billions", fontweight="bold")
    ax.set_title("Figure 15 - Official Gross Cash, Financing Liabilities & Net Cash Fortress (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_15_net_cash_balance_sheet.png", "Airbus FY22–FY25 Releases (Sep 2026 interim Net Cash €7.0B); internal draft Balance Sheet [ASSUMPTION].")
    chart_log.append(("chart_15_net_cash_balance_sheet.png", "Balance Sheet & Liquidity", "Balance Sheet tab (Treasury Reconciliation)"))

    # -------------------------------------------------------------------------
    # CHART 16: R&D Investment & Capital Intensity (CapEx & R&D % of Revenue)
    # -------------------------------------------------------------------------
    rd_pct = [ws_is.cell(10, c).value / ws_is.cell(5, c).value * 100 for c in ann_cols]
    cap_pct = [-ws_cf.cell(16, c).value / ws_is.cell(5, c).value * 100 for c in ann_cols]
    rd_amt = [ws_is.cell(10, c).value / 1e3 for c in ann_cols]
    cap_amt = [-ws_cf.cell(16, c).value / 1e3 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    w = 0.34
    ax.bar(x - w/2, rd_amt, w, label="Self-Financed R&D (€B)", color=NAVY, alpha=0.88)
    ax.bar(x + w/2, cap_amt, w, label="Industrial CapEx (€B)", color=SKY, alpha=0.88)
    ax2 = ax.twinx()
    ax2.plot(x, rd_pct, color=ORANGE, marker="o", lw=1.8, label="R&D % of Revenue")
    ax2.plot(x, cap_pct, color=GREEN, marker="s", lw=1.8, ls="--", label="CapEx % of Revenue")
    ax2.set_ylim(2, 7.5)
    ax2.set_ylabel("% of Consolidated Revenue", fontweight="bold")
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontweight="bold")
    ax.set_ylabel("EUR Billions", fontweight="bold")
    ax.set_title("Figure 16 - Self-Financed R&D & Industrial CapEx Intensity (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=False, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    finish_fig(fig, "chart_16_rd_and_capex_intensity.png", "Airbus IFRS Filings; internal draft Income & Cash Flow Statements [ASSUMPTION].")
    chart_log.append(("chart_16_rd_and_capex_intensity.png", "Investment & CapEx", "Income Statement & Cash Flow Statement tabs"))

    # -------------------------------------------------------------------------
    # CHART 17: Working Capital Efficiency (DSO, DIO, DPO Evolution)
    # -------------------------------------------------------------------------
    dso = get_row(ws_bs, 48)
    dio = get_row(ws_bs, 49)
    dpo = get_row(ws_bs, 50)
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x, dio, color=NAVY, marker="o", lw=2.2, label="Inventory Days (DIO)")
    ax.plot(x, dpo, color=GREEN, marker="s", lw=2.0, label="Accounts Payable Days (DPO)")
    ax.plot(x, dso, color=ORANGE, marker="^", lw=1.8, label="Accounts Receivable Days (DSO)")
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    for xi, v in zip(x, dio):
        ax.text(xi, v + 5, f"{v:.0f}d", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
    ax.set_ylim(0, 250)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontweight="bold")
    ax.set_ylabel("Days", fontweight="bold")
    ax.set_title("Figure 17 - Working Capital Cycle: Inventory Buffer Normalization (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="center right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_17_working_capital_days.png", "Airbus IFRS Balance Sheets; internal draft Balance Sheet working capital drivers [ASSUMPTION].")
    chart_log.append(("chart_17_working_capital_days.png", "Working Capital Analysis", "Balance Sheet tab (DSO/DIO/DPO)"))

    # -------------------------------------------------------------------------
    # CHART 27: Ownership & Sovereign Shareholding Structure
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.5))
    own_lbls = ["Public Free Float\n(74.3%)", "French State — SOGEPA\n(10.8%)", "German State — GZBV\n(10.8%)", "Spanish State — SEPI\n(4.1%)"]
    own_vals = [74.3, 10.8, 10.8, 4.1]
    wedges, texts = ax.pie(own_vals, labels=own_lbls, colors=[NAVY, BLUE, SKY, ORANGE], startangle=130, wedgeprops={"edgecolor": "white", "linewidth": 1.6})
    for t in texts:
        t.set_fontsize(9.5)
        t.set_fontweight("bold")
    ax.set_title("Figure 18 - Airbus SE Shareholding Structure (Institutional Free Float vs. Sovereign Blocks)", fontsize=11.5, fontweight="bold", pad=10)
    finish_fig(fig, "chart_27_shareholding_structure.png", "Airbus SE FY2025 Board Report (2026-02-19) & Share Capital Disclosures (2026-10-31).")
    chart_log.append(("chart_27_shareholding_structure.png", "Corporate Governance", "Airbus FY2025 Board Report & IR Disclosures"))

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY): DCF Sensitivity 5×5 Heatmap (Float-Formatted!)
    # -------------------------------------------------------------------------
    g_ax = [ws_dcf.cell(62, c).value * 100 for c in range(3, 8)]
    w_ax = [ws_dcf.cell(r, 2).value * 100 for r in range(63, 68)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(63, 68)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_ax], columns=[f"{g:.2f}%" for g in g_ax])
    fig, ax = plt.subplots(figsize=(8.2, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=195.72, linewidths=0.8, linecolor="white",
                cbar_kws={"label": "Implied Share Price (EUR)"}, annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 - DCF Perpetuity Sensitivity Matrix: Implied Share Price (EUR/sh)", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal draft DCF model (DCF!B62:G67, live SUMPRODUCT formulas); centered at Current Price €195.72.")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core Priority)", "DCF tab (5x5 Live SUMPRODUCT Sensitivity)"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = ws_dcf["C43"].value / 1e3
    pv_tv = ws_dcf["C46"].value / 1e3
    ev_v = ws_dcf["C47"].value / 1e3
    debt_v = -ws_dcf["C13"].value / 1e3
    cash_v = ws_dcf["C16"].value / 1e3
    nci_v = -ws_dcf["C15"].value / 1e3
    eq_v = ws_dcf["C55"].value / 1e3

    wf_lbls = ["PV of 5Y\nUFCFs", "PV of\nTerminal Value", "Implied\nEnterprise Val.", "Less:\nGross Debt", "Plus:\nGross Cash*", "Less:\nNCI", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_v, debt_v, cash_v, nci_v, eq_v]
    wf_bots = [0, pv_ufcf, 0, ev_v + debt_v, ev_v + debt_v, ev_v + debt_v + cash_v + nci_v, 0]
    wf_hts  = [pv_ufcf, pv_tv, ev_v, abs(debt_v), cash_v, abs(nci_v), eq_v]
    wf_cols = [BLUE, SKY, NAVY, RED, GREEN, RED, NAVY]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    wx = np.arange(len(wf_lbls))
    ax.bar(wx, wf_hts, bottom=wf_bots, color=wf_cols, width=0.58, alpha=0.90)
    for xi, bot, ht, raw in zip(wx, wf_bots, wf_hts, wf_vals):
        y_txt = bot + ht + 4.0
        sign_str = f"€{raw:+.1f}B" if xi in (3, 4, 5) else f"€{raw:.1f}B"
        ax.text(xi, y_txt, sign_str, ha="center", fontsize=8.8, fontweight="bold")
    ax.set_xticks(wx)
    ax.set_xticklabels(wf_lbls, fontsize=8.6, fontweight="bold")
    ax.set_ylim(0, max(ev_v, eq_v) * 1.18)
    ax.set_ylabel("EUR Billions", fontweight="bold")
    ax.set_title("Figure 20 - DCF Enterprise-to-Equity Value Bridge (Base Case: €248.41/share)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_29_dcf_value_bridge.png", "Internal draft DCF tab (WACC 8.03%, g 2.50%); *Gross Cash includes €13.8B ST & Non-Current Treasury Securities.")
    chart_log.append(("chart_29_dcf_value_bridge.png", "Valuation Analysis", "DCF tab (Equity Value Bridge)"))

    # -------------------------------------------------------------------------
    # CHART 30: Peer Benchmarking — EBITDA Margin vs. EV/EBITDA Scatter
    # -------------------------------------------------------------------------
    p_names, p_em, p_mult, p_is_air = [], [], [], []
    for r in list(range(8, 16)) + [23]:
        nm = ws_comp.cell(r, 1).value.split("(")[0].strip()
        em = ws_comp.cell(r, 8).value
        ml = ws_comp.cell(r, 11).value
        if isinstance(em, (int, float)) and isinstance(ml, (int, float)):
            p_names.append("Airbus (LTM)" if r == 23 else nm)
            p_em.append(em * 100)
            p_mult.append(ml)
            p_is_air.append(r == 23)
    # Add Airbus FY27E point too!
    p_names.append("Airbus (FY27E)")
    p_em.append(ws_comp.cell(24, 8).value * 100)
    p_mult.append(ws_comp.cell(24, 11).value)
    p_is_air.append(True)

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    for nm, em, ml, is_a in zip(p_names, p_em, p_mult, p_is_air):
        c = RED if "FY27E" in nm else (NAVY if is_a else SKY)
        s = 140 if is_a else 85
        ax.scatter(em, ml, color=c, s=s, zorder=4, edgecolors="black", linewidths=0.8)
        dy = 0.65 if "Rolls" not in nm else -1.1
        ax.text(em + 0.25, ml + dy, f"{nm}\n({ml:.1f}x)", fontsize=8.2, fontweight="bold" if is_a else "normal", color=c if is_a else "#333333")
    # Regression line through non-Airbus peers
    pe_x = [em for em, a in zip(p_em, p_is_air) if not a]
    pe_y = [ml for ml, a in zip(p_mult, p_is_air) if not a]
    m_sl, b_int = np.polyfit(pe_x, pe_y, 1)
    xs_line = np.linspace(min(p_em) - 1, max(p_em) + 1, 50)
    ax.plot(xs_line, m_sl * xs_line + b_int, color=GRAY, ls="--", lw=1.2, label="Peer Regression Line")
    ax.set_xlabel("EBITDA Margin (%)", fontweight="bold")
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontweight="bold")
    ax.set_title("Figure 21 - Aerospace & Defence Peers: Profitability vs. EV/EBITDA Valuation", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_30_comps_margin_vs_multiple.png", "Yahoo Finance (2026-11-27), Comparable Companies tab (Boeing excluded as NM due to recovery EBITDA).")
    chart_log.append(("chart_30_comps_margin_vs_multiple.png", "Valuation Analysis", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer EV/EBITDA & Forward P/E Bar Comparison
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.7))
    # Sort EV/EBITDA
    ev_pairs = [(ws_comp.cell(r, 1).value.split("—")[0].strip(), ws_comp.cell(r, 11).value, r in (23, 24))
                for r in list(range(8, 16)) + [23, 24] if isinstance(ws_comp.cell(r, 11).value, (int, float))]
    ev_pairs.sort(key=lambda t: t[1])
    y1 = np.arange(len(ev_pairs))
    cols1 = [RED if "FY2027E" in t[0] else (NAVY if t[2] else SKY) for t in ev_pairs]
    ax1.barh(y1, [t[1] for t in ev_pairs], color=cols1, height=0.62)
    ax1.axvline(ws_comp["K19"].value, color=ORANGE, ls="--", lw=1.3, label=f"Peer Median: {ws_comp['K19'].value:.1f}x")
    for yi, t in enumerate(ev_pairs):
        ax1.text(t[1] + 0.4, yi, f"{t[1]:.1f}x", va="center", fontsize=8.2, fontweight="bold" if t[2] else "normal")
    ax1.set_yticks(y1)
    ax1.set_yticklabels([t[0].replace("Airbus SE (AIR.PA)", "Airbus").replace("Forward Basis", "FY27E") for t in ev_pairs], fontsize=8.2)
    ax1.set_xlim(0, 34)
    ax1.set_xlabel("EV / EBITDA (x)", fontweight="bold")
    ax1.set_title("EV / EBITDA vs. Peers", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower right", frameon=False, fontsize=8.2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    pe_pairs = [(ws_comp.cell(r, 1).value.split("—")[0].strip(), ws_comp.cell(r, 13).value, r == 23)
                for r in list(range(8, 16)) + [23] if isinstance(ws_comp.cell(r, 13).value, (int, float))]
    pe_pairs.sort(key=lambda t: t[1])
    y2 = np.arange(len(pe_pairs))
    cols2 = [NAVY if t[2] else SKY for t in pe_pairs]
    ax2.barh(y2, [t[1] for t in pe_pairs], color=cols2, height=0.62)
    ax2.axvline(ws_comp["M19"].value, color=ORANGE, ls="--", lw=1.3, label=f"Peer Median: {ws_comp['M19'].value:.1f}x")
    for yi, t in enumerate(pe_pairs):
        ax2.text(t[1] + 0.5, yi, f"{t[1]:.1f}x", va="center", fontsize=8.2, fontweight="bold" if t[2] else "normal")
    ax2.set_yticks(y2)
    ax2.set_yticklabels([t[0].replace("Airbus SE (AIR.PA)", "Airbus (FY27E)") for t in pe_pairs], fontsize=8.2)
    ax2.set_xlim(0, 40)
    ax2.set_xlabel("Forward P/E (x)", fontweight="bold")
    ax2.set_title("Forward P/E vs. Peers", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", frameon=False, fontsize=8.2)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 22 - Trading Multiples Benchmarking: Airbus Trades at a 20%–34% Discount to A&D Peers", fontsize=11.8, fontweight="bold", y=0.99)
    finish_fig(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance (2026-11-27), Comparable Companies tab (Boeing NM omitted).")
    chart_log.append(("chart_31_peer_multiples_comparison.png", "Valuation Analysis", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "DCF — Perpetuity Growth\n(WACC ±50bps / g ±50bps)",
        "DCF — Exit EV/EBITDA\n(12.5x – 14.5x FY30E)",
        "Trading Comps — EV/EBITDA\n(13.5x – 16.5x FY27E)",
        "Trading Comps — P/E\n(19.5x – 24.5x FY27E)",
        "52-Week Trading Range\n(Euronext Paris)",
    ]
    ff_lows = [float(ws_sum.cell(r, 2).value) for r in range(6, 11)]
    ff_bases = [float(ws_sum.cell(r, 3).value) for r in range(6, 11)]
    ff_highs = [float(ws_sum.cell(r, 4).value) for r in range(6, 11)]
    cur_px = float(ws_sum["C14"].value)
    tgt_px = float(ws_sum["C15"].value)

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    yp = np.arange(len(ff_methods))[::-1]
    bar_c = [NAVY, BLUE, GREEN, SKY, GRAY]
    for i, (yi, lo, base, hi, c) in enumerate(zip(yp, ff_lows, ff_bases, ff_highs, bar_c)):
        ax.barh(yi, hi - lo, left=lo, height=0.52, color=c, alpha=0.84)
        ax.plot(base, yi, "D", color="white", markeredgecolor="black", markersize=6, zorder=5)
        ax.text(lo - 3.5, yi, f"€{lo:.0f}", va="center", ha="right", fontsize=9.0, fontweight="bold")
        ax.text(hi + 3.5, yi, f"€{hi:.0f}", va="center", ha="left", fontsize=9.0, fontweight="bold")

    ax.axvline(cur_px, color=RED, ls="--", lw=1.9, label=f"Current Price (2026-11-27): €{cur_px:.2f}")
    ax.axvline(tgt_px, color="black", ls="-", lw=2.0, label=f"12M Blended Target Price: €{tgt_px:.0f} (+25.7%)")
    ax.set_xlim(130, 325)
    ax.set_yticks(yp)
    ax.set_yticklabels(ff_methods, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Implied Share Price (EUR)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 23 - Airbus SE (AIR.PA) Valuation Football Field (EUR / Share)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9.0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    finish_fig(fig, "chart_32_valuation_football_field.png", "Internal draft Valuation Summary tab (AIR_Financial_Model_2026-11-28.xlsx); Yahoo Finance 52W range.")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation Analysis (Core Priority)", "Valuation Summary tab (Football Field)"))

    # Verify all generated PNGs via Pillow and write chart_index.txt
    idx_lines = [
        "AIRBUS SE (AIR.PA) — INITIATING COVERAGE CHART INDEX (2026-11-28)",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        f"Total Generated Charts: {len(chart_log)} (all 300 DPI PNGs)",
        "=" * 78,
        "",
        "GENERATED CHARTS:",
    ]
    for fn, sec, src in chart_log:
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        idx_lines.append(f"- {fn} | Section: {sec} | Source: {src} | Size: {w_px}x{h_px}px ({kb:.0f} KB)")

    idx_lines += [
        "",
        "DOCUMENTED OMISSIONS (NO-FABRICATION COMPLIANCE):",
        "- SaaS / Customer Cohort & LTV/CAC charts (catalog chart_19, chart_20): Omitted — Airbus is an industrial aerospace/defence OEM selling multi-year aircraft & defence contracts rather than subscription cohorts.",
        "- S&M Efficiency chart (catalog chart_24): Omitted — Direct consultative OEM salesforce; S&M is ~1.1% of revenue.",
        "- Private Funding / Venture Cap Table charts: Omitted — Airbus SE is a mature public European issuer (listed 2000).",
        "- Consensus Street Target Distribution (catalog chart_35): Omitted — Paid sell-side consensus feed (FactSet/Bloomberg) not connected; avoided fabricating broker target distributions.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(chart_log)} charts and chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
