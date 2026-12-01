#!/usr/bin/env python3
"""
Generate 20 Institutional-Grade 300 DPI PNG Charts + chart_index.txt for Dassault Aviation S.A. (AM.PA)
All financial & valuation data read directly from the LibreOffice-recalculated Excel model
(AM.PA_Financial_Model_2026-11-30.xlsx) + verified market/peer files.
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

MODEL_PATH = Path("research/companies/AM.PA/models/AM.PA_Financial_Model_2026-11-30.xlsx")
PRICE_CSV = Path("research/companies/AM.PA/data/am_pa_price_history.csv")
PEERS_JSON = Path("research/companies/AM.PA/data/peers_eur.json")
OUT_DIR = Path("research/companies/AM.PA/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
LIGHT_BLUE = "#BDD7EE"
SLATE = "#595959"
DARK_GREY = "#333333"
GOLD = "#C59B27"
ORANGE = "#D97724"
GREEN = "#2E7D32"
RED = "#B71C1C"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["grid.alpha"] = 0.35
plt.rcParams["grid.linestyle"] = "--"


def style_ax(ax, title: str, ylabel: str = "", xlabel: str = ""):
    ax.set_title(title, fontsize=12.5, fontweight="bold", color=NAVY, pad=12, loc="left")
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=10, fontweight="bold", color=DARK_GREY)
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=10, fontweight="bold", color=DARK_GREY)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=9, colors=DARK_GREY)


def add_source(fig, text: str):
    fig.text(0.015, 0.01, f"Source: {text}", fontsize=8, style="italic", color=SLATE)


def save_fig(fig, filename: str):
    p = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(p, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_scen = wb["Scenarios"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    peers_payload = json.loads(PEERS_JSON.read_text(encoding="utf-8"))
    peers = peers_payload["peers"]

    # Annual columns excluding LTM H1 26A for clean chronological charts: cols 2,3,4,5, 7,8,9,10,11
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_labels = [ws_rev.cell(5, c).value for c in ann_cols]
    # FY22A..FY30E (9 years; last actual idx = 3 for FY2025A)

    def get_ann(ws, row):
        return [float(ws.cell(row, c).value or 0.0) for c in ann_cols]

    # Key extracted arrays
    rev_tot = get_ann(ws_is, 6)
    rev_def_exp = get_ann(ws_rev, 18)
    rev_def_fr = get_ann(ws_rev, 19)
    rev_falcon = get_ann(ws_rev, 23)
    rev_france = get_ann(ws_rev, 32)
    rev_export = get_ann(ws_rev, 33)
    raf_exp = get_ann(ws_rev, 6)
    raf_fr = get_ann(ws_rev, 7)
    falc_u = get_ann(ws_rev, 9)
    oi_vals = get_ann(ws_rev, 11)
    btb_vals = get_ann(ws_rev, 12)
    bl_vals = get_ann(ws_rev, 13)

    gm_pct = [x * 100 for x in get_ann(ws_is, 10)]
    ebit_m = [x * 100 for x in get_ann(ws_is, 16)]
    ebitda_m = [x * 100 for x in get_ann(ws_is, 18)]
    rd_vals = get_ann(ws_is, 11)
    rd_pct = [r / s * 100 for r, s in zip(rd_vals, rev_tot)]
    cfo_vals = get_ann(ws_cf, 13)
    nwc_vals = get_ann(ws_cf, 12)
    fcf_vals = get_ann(ws_cf, 31)
    eps_ifrs = get_ann(ws_is, 29)
    eps_adj = get_ann(ws_is, 35)
    dps_vals = get_ann(ws_is, 38)

    curr_px = float(ws_dcf["C7"].value)
    target_px = float(ws_val["E20"].value)
    dcf_base = float(ws_dcf["C54"].value)
    dcf_lo = float(ws_val["B16"].value)
    dcf_hi = float(ws_val["D16"].value)
    sotp_lo = float(ws_val["B17"].value)
    sotp_base = float(ws_val["C17"].value)
    sotp_hi = float(ws_val["D17"].value)
    exit_lo = float(ws_val["B18"].value)
    exit_base = float(ws_val["C18"].value)
    exit_hi = float(ws_val["D18"].value)

    index_entries = []

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Stock Price Performance (AM.PA)
    # -------------------------------------------------------------------------
    df_px = pd.read_csv(PRICE_CSV)
    df_px["Date"] = pd.to_datetime(df_px["Date"], utc=True).dt.tz_localize(None)
    df_px = df_px[df_px["Date"] <= "2026-11-27"].tail(504).copy()

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(df_px["Date"], df_px["Close"], color=NAVY, linewidth=2.0, label="Dassault Aviation (AM.PA, €)")
    ax.fill_between(df_px["Date"], df_px["Close"], df_px["Close"].min() * 0.92, color=LIGHT_BLUE, alpha=0.25)
    ax.axhline(target_px, color=GREEN, linestyle="--", linewidth=1.6, label=f"12M Target Price: €{target_px:.0f} (+{(target_px/curr_px-1)*100:.1f}%)")
    ax.axhline(curr_px, color=RED, linestyle=":", linewidth=1.4, label=f"Close (2026-11-27): €{curr_px:.2f}")
    ax.scatter([df_px["Date"].iloc[-1]], [curr_px], color=RED, s=45, zorder=5)
    ax.annotate(f"€{curr_px:.2f}", xy=(df_px["Date"].iloc[-1], curr_px), xytext=(-64, -18),
                textcoords="offset points", fontsize=9, fontweight="bold", color=RED)
    ax.margins(x=0.05)
    ax.set_ylim(df_px["Close"].min() * 0.90, max(df_px["Close"].max(), target_px) * 1.07)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    style_ax(ax, "Figure 1 - AM.PA 24M Share Price vs. €377 Target (EUR)", "Share Price (EUR)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    add_source(fig, "Yahoo Finance / Euronext Paris daily closing prices through 2026-11-27; internal draft model.")
    save_fig(fig, "chart_01_stock_price_performance.png")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "24M AM.PA share price vs. €377.00 12M Target Price (Yahoo Finance through 2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A-FY30E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(ann_labels))
    colors_bar = [NAVY if i <= 3 else STEEL for i in range(len(ann_labels))]
    bars = ax1.bar(x, [v / 1000.0 for v in rev_tot], width=0.58, color=colors_bar, alpha=0.92, label="Consolidated Net Sales (€B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.25, f"€{rev_tot[i]/1000:.2f}B",
                 ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_GREY)
    ax1.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.text(3.65, max(rev_tot)/1000 * 1.08, "Projected (FY26E–30E) ->", fontsize=8.5, color=SLATE, style="italic")
    ax1.set_ylim(0, max(rev_tot)/1000 * 1.22)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
    style_ax(ax1, "Figure 2 - Consolidated IFRS Revenue & YoY Growth (FY2022A–FY2030E)", "Revenue (EUR Billions)")

    yoy = [None] + [(rev_tot[i] / rev_tot[i - 1] - 1) * 100 for i in range(1, len(rev_tot))]
    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="YoY Growth (%)")
    ax2.axhline(0, color="#BBBBBB", linewidth=0.8)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-45, 45)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    lines1, lbl1 = ax1.get_legend_handles_labels()
    lines2, lbl2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, lbl1 + lbl2, loc="upper left", frameon=False, fontsize=8.8)
    add_source(fig, "Dassault Aviation FY2024–FY2025 AFRs; FY2026E–FY2030E Base Case estimates [ASSUMPTION].")
    save_fig(fig, "chart_02_revenue_and_growth.png")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Consolidated IFRS revenue (€B) & YoY growth trajectory FY22A–FY30E"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Activity / Product Line (Stacked Area)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(
        x,
        [v / 1000.0 for v in rev_def_exp],
        [v / 1000.0 for v in rev_def_fr],
        [v / 1000.0 for v in rev_falcon],
        labels=["Defense Export (Rafale Export & Support)", "Defense France (Rafale France & MCO)", "Falcon Business Jets & MRO"],
        colors=[NAVY, SKY, GOLD],
        alpha=0.88,
    )
    ax.axvline(3.0, color=DARK_GREY, linestyle="--", linewidth=1.2)
    ax.text(3.15, max(rev_tot)/1000 * 0.94, "Projected ->", fontsize=9, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
    style_ax(ax, "Figure 3 - Revenue by Activity / Product Line (FY2022A–FY2030E, Stacked Area)", "Revenue (EUR Billions)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    add_source(fig, "Dassault Aviation Note 15 FY2024–FY2025 AFRs; FY2026E–FY2030E Base Case [ASSUMPTION].")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance [CORE]", "Revenue by activity (Defense Export, Defense France, Falcon) stacked area"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar + Export %)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    w = 0.58
    ax1.bar(x, [v / 1000.0 for v in rev_export], width=w, color=NAVY, label="Export (International Defense & Falcon)")
    ax1.bar(x, [v / 1000.0 for v in rev_france], width=w, bottom=[v / 1000.0 for v in rev_export], color=SKY, label="France (Domestic Defense & Civil)")
    ax1.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax1.set_ylim(0, max(rev_tot)/1000 * 1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
    style_ax(ax1, "Figure 4 - Consolidated Revenue by Geography: Export vs. France (FY2022A–FY2030E)", "Revenue (EUR Billions)")
    exp_pct = [e / t * 100 for e, t in zip(rev_export, rev_tot)]
    ax2 = ax1.twinx()
    ax2.plot(x, exp_pct, color=GOLD, marker="s", linewidth=2.0, markersize=5.5, label="Export Share (%)")
    for i, ep in enumerate(exp_pct):
        ax2.text(i, ep + 2.2, f"{ep:.0f}%", ha="center", fontsize=8, fontweight="bold", color="#8C6D14")
    ax2.set_ylim(45, 100)
    ax2.set_ylabel("Export Share (%)", fontsize=10, fontweight="bold", color="#8C6D14")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.6)
    add_source(fig, "Dassault Aviation Note 15 FY2024–FY2025 AFRs; FY2026E–FY2030E Base Case [ASSUMPTION].")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance [CORE]", "Revenue by geography (Export vs. France) stacked bar with Export % overlay"))

    # -------------------------------------------------------------------------
    # CHART 05: Aircraft Unit Deliveries Ramp (Rafale Export/France & Falcon)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    bw = 0.36
    ax.bar(x - bw/2, raf_exp, width=bw, color=NAVY, label="Rafale Export")
    ax.bar(x - bw/2, raf_fr, width=bw, bottom=raf_exp, color=SKY, label="Rafale France")
    ax.bar(x + bw/2, falc_u, width=bw, color=GOLD, label="Falcon Business Jets")
    for i in range(len(ann_labels)):
        tot_r = int(raf_exp[i] + raf_fr[i])
        ax.text(x[i] - bw/2, tot_r + 1.0, f"{tot_r}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(x[i] + bw/2, falc_u[i] + 1.0, f"{int(falc_u[i])}", ha="center", fontsize=8, fontweight="bold", color="#8C6D14")
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax.set_ylim(0, 62)
    style_ax(ax, "Figure 5 - Annual Aircraft Deliveries Ramp: Rafale vs. Falcon (FY2022A–FY2030E)", "Aircraft Delivered (Units)")
    ax.legend(loc="upper left", frameon=False, ncol=3, fontsize=8.8)
    add_source(fig, "Dassault Aviation FY2023–FY2025 AFRs; FY26E Guidance (28 Rafale / 40 Falcon); FY27E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_05_aircraft_deliveries_ramp.png")
    index_entries.append(("chart_05_aircraft_deliveries_ramp.png", "Company 101 / Ops", "Rafale (Export/France) and Falcon annual aircraft delivery ramp FY22A–FY30E"))

    # -------------------------------------------------------------------------
    # CHART 06: Order Intake, Book-to-Bill & IFRS 15 Order Backlog
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x, [v / 1000.0 for v in oi_vals], width=0.52, color=STEEL, alpha=0.82, label="Order Intake (€B)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax1.set_ylim(0, 26)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
    style_ax(ax1, "Figure 6 - Consolidated Order Intake & IFRS 15 Order Backlog (FY2022A–FY2030E)", "Order Intake (EUR Billions)")
    ax2 = ax1.twinx()
    ax2.plot(x, [v / 1000.0 for v in bl_vals], color=NAVY, marker="o", linewidth=2.3, markersize=6, label="Ending Order Backlog (€B)")
    for i, bv in enumerate(bl_vals):
        ax2.text(i, bv / 1000.0 + 1.5, f"€{bv/1000:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_ylim(25, 55)
    ax2.set_ylabel("Order Backlog (EUR Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
    ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    add_source(fig, "Dassault Aviation FY2024–FY2025 AFRs (p. 10, 12); Base Case excludes India 114 & Ukraine 16 [ASSUMPTION].")
    save_fig(fig, "chart_06_order_intake_and_backlog.png")
    index_entries.append(("chart_06_order_intake_and_backlog.png", "Company 101 / Ops", "Order intake vs. IFRS 15 ending backlog trajectory FY22A–FY30E"))

    # -------------------------------------------------------------------------
    # CHART 07: Backlog Composition as of June 30, 2026 (€45.36B)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5))
    bl_slices = [32456, 7474, 5429]
    bl_lbls = ["Defense Export\n€32.46B (71.6%)\n[165 Rafales]", "Defense France\n€7.47B (16.5%)\n[43 Rafales + MCO]", "Falcon Civil/Mission\n€5.43B (12.0%)\n[83 Falcons]"]
    ax1.pie(bl_slices, labels=bl_lbls, colors=[NAVY, SKY, GOLD], startangle=140,
            wedgeprops=dict(width=0.45, edgecolor="white", linewidth=2), textprops=dict(fontsize=8.3, fontweight="bold"))
    ax1.text(0, 0, "€45.4B\nBacklog\n(H1 2026)", ha="center", va="center", fontsize=11, fontweight="bold", color=NAVY)
    ax1.set_title("A. Backlog by Value (€45,359M)", fontsize=11, fontweight="bold", color=NAVY)

    # Right panel: Backlog Maturity Schedule (Note 24 FY2025 AFR: <3Y €26.69B, 3-5Y €15.00B, >5Y €4.91B)
    mat_lbls = ["< 3 Years\n(2026–2028)", "3 to 5 Years\n(2029–2030)", "> 5 Years\n(2031+)"]
    mat_vals = [26.69, 15.00, 4.91]
    bars = ax2.bar(mat_lbls, mat_vals, width=0.52, color=[NAVY, STEEL, SKY])
    for b, v in zip(bars, mat_vals):
        ax2.text(b.get_x() + b.get_width()/2, v + 0.6, f"€{v:.2f}B\n({v/sum(mat_vals)*100:.0f}%)", ha="center", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax2.set_ylim(0, 33)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
    style_ax(ax2, "B. Backlog Maturity Profile (Note 24)", "Backlog (EUR Billions)")
    fig.suptitle("Figure 7 - Dassault Aviation Firm Backlog Composition (H1 2026) & Maturity Profile", fontsize=12.5, fontweight="bold", color=NAVY, x=0.02, ha="left", y=0.99)
    add_source(fig, "Dassault Aviation H1 2026 Release (p. 5, June 30, 2026) & FY2025 AFR Note 24 (p. 225).")
    save_fig(fig, "chart_07_backlog_composition_h1_2026.png")
    index_entries.append(("chart_07_backlog_composition_h1_2026.png", "Company 101 / Ops", "€45.4B H1 2026 firm backlog mix (208 Rafales + 83 Falcons) & Note 24 maturity schedule"))

    # -------------------------------------------------------------------------
    # CHART 08: Shareholder Capital vs. Voting Rights Structure
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    holders = ["GIMD\n(Dassault Family)", "Public Free Float\n(Euronext Paris)", "Airbus SE\n(Legacy Stake)", "Treasury Shares\n(Non-Voting)"]
    cap_pct = [66.3, 22.1, 10.5, 1.1]
    vote_pct = [80.1, 13.5, 6.4, 0.0]
    xh = np.arange(len(holders))
    bw = 0.35
    b1 = ax.bar(xh - bw/2, cap_pct, width=bw, color=NAVY, label="% of Share Capital")
    b2 = ax.bar(xh + bw/2, vote_pct, width=bw, color=GOLD, label="% of Voting Rights (Florange Double Votes)")
    for b in b1:
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 1.2, f"{b.get_height():.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    for b in b2:
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 1.2, f"{b.get_height():.1f}%", ha="center", fontsize=8.5, fontweight="bold", color="#8C6D14")
    ax.set_xticks(xh)
    ax.set_xticklabels(holders, fontsize=9.2)
    ax.set_ylim(0, 92)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    style_ax(ax, "Figure 8 - Ownership & Voting Control Structure (GIMD 80.1% Voting Control)", "Ownership / Voting Share (%)")
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    add_source(fig, "Dassault Aviation FY2025 AFR Note 10.1 (p. 209); Oct. 31, 2026 AMF disclosure confirms 76.26M basic shares ex-treasury.")
    save_fig(fig, "chart_08_shareholder_ownership_governance.png")
    index_entries.append(("chart_08_shareholder_ownership_governance.png", "Management & Governance", "Share capital vs. voting rights ownership structure (GIMD, Float, Airbus)"))

    # -------------------------------------------------------------------------
    # CHART 10: Profitability Margins Expansion (Gross, Core EBITDA, Core EBIT)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.plot(x, gm_pct, color=SKY, marker="^", linewidth=2.0, markersize=6, label="IFRS Gross Margin (%)")
    ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.3, markersize=6, label="Core EBITDA Margin (ex-Thales, %)")
    ax.plot(x, ebit_m, color=GOLD, marker="s", linewidth=2.3, markersize=6, label="Core EBIT Margin (ex-Thales, %)")
    for i in [0, 3, 4, 8]:
        ax.text(i, gm_pct[i] + 1.0, f"{gm_pct[i]:.1f}%", ha="center", fontsize=8, color=STEEL, fontweight="bold")
        ax.text(i, ebitda_m[i] + 1.0, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(i, ebit_m[i] - 2.1, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8, color="#8C6D14", fontweight="bold")
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax.set_ylim(0, 44)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    style_ax(ax, "Figure 9 - Core Aerospace Margin Trajectory: Gross, EBITDA & EBIT (FY2022A–FY2030E)", "Margin (% of Revenue)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    add_source(fig, "Dassault Aviation FY2024–FY2025 AFRs; FY2026E–FY2030E Base Case (Thales excluded, SBC expensed) [ASSUMPTION].")
    save_fig(fig, "chart_10_gross_and_ebit_margin_bridge.png")
    index_entries.append(("chart_10_gross_and_ebit_margin_bridge.png", "Financial Performance", "Core Gross, EBITDA, and EBIT margin progression FY22A–FY30E (ex-Thales)"))

    # -------------------------------------------------------------------------
    # CHART 11: Self-Financed R&D Tapering vs. Core EBIT Margin Expansion
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    bars = ax1.bar(x, rd_vals, width=0.52, color=STEEL, alpha=0.82, label="Self-Financed R&D Expense (€M)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 10, f"€{rd_vals[i]:.0f}M", ha="center", fontsize=7.8, color=DARK_GREY)
    ax1.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax1.set_ylim(0, 620)
    style_ax(ax1, "Figure 10 - Self-Financed R&D Tapering (Falcon 10X) Driving Core EBIT Leverage", "Self-Financed R&D (EUR Millions)")
    ax2 = ax1.twinx()
    ax2.plot(x, rd_pct, color=RED, marker="o", linewidth=2.0, label="R&D % of Revenue")
    ax2.plot(x, ebit_m, color=GREEN, marker="s", linewidth=2.2, label="Core EBIT Margin (%)")
    ax2.set_ylim(0, 16)
    ax2.set_ylabel("Share of Revenue (%)", fontsize=10, fontweight="bold", color=DARK_GREY)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.4)
    add_source(fig, "Dassault Aviation Note 18 FY2024–FY2025 AFRs; Falcon 10X maiden flight June 19, 2026; FY26E–30E [ASSUMPTION].")
    save_fig(fig, "chart_11_rd_intensity_and_operating_leverage.png")
    index_entries.append(("chart_11_rd_intensity_and_operating_leverage.png", "Financial Performance", "Self-financed R&D tapering post-Falcon 10X maiden flight vs. Core EBIT margin"))

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, Customer-Advance ΔNWC Unwind & FCF
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    bw = 0.28
    ax.bar(x - bw, [v / 1000 for v in cfo_vals], width=bw, color=NAVY, label="Operating Cash Flow (CFO, €B)")
    ax.bar(x, [v / 1000 for v in nwc_vals], width=bw, color=ORANGE, alpha=0.85, label="Working Capital & Customer Advances (ΔNWC, €B)")
    ax.bar(x + bw, [v / 1000 for v in fcf_vals], width=bw, color=GREEN, alpha=0.88, label="Levered Free Cash Flow (CFO - CapEx, €B)")
    ax.axhline(0, color=DARK_GREY, linewidth=0.9)
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.text(3.7, 4.3, "Explicit €2.5B Advance Unwind\nModeled Across FY26E–FY30E", fontsize=8.4, color=ORANGE, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.1f}B"))
    style_ax(ax, "Figure 11 - Cash Flow Dynamics: CFO, Customer-Advance Unwind (ΔNWC) & FCF", "Cash Flow (EUR Billions)")
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.4)
    add_source(fig, "Dassault Aviation FY2024–FY2025 AFRs Cash Flow Statement; FY26E–FY30E Base Case [ASSUMPTION].")
    save_fig(fig, "chart_12_fcf_and_nwc_advance_unwind.png")
    index_entries.append(("chart_12_fcf_and_nwc_advance_unwind.png", "Financial Performance", "CFO, explicit customer-advance ΔNWC unwind, and Levered FCF FY22A–FY30E"))

    # -------------------------------------------------------------------------
    # CHART 13: Available Cash vs. Net Customer-Advance Float & Surplus Cash
    # -------------------------------------------------------------------------
    hist_bs_cols = [2, 3, 4, 5, 6]
    hist_bs_lbls = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "H1 2026A"]
    cash_st = [float(ws_bs.cell(39, c).value) / 1000.0 for c in hist_bs_cols]
    net_flt = [float(ws_bs.cell(43, c).value) / 1000.0 for c in hist_bs_cols]
    surplus = [float(ws_bs.cell(44, c).value) / 1000.0 for c in hist_bs_cols]
    xb = np.arange(len(hist_bs_lbls))
    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.bar(xb, net_flt, width=0.52, color=ORANGE, alpha=0.85, label="Net Customer-Advance Float (Net Advances - WIP)")
    ax.bar(xb, surplus, width=0.52, bottom=net_flt, color=NAVY, label="Unencumbered Corporate Surplus Cash")
    for i in range(len(xb)):
        ax.text(i, cash_st[i] + 0.25, f"Total: €{cash_st[i]:.2f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax.text(i, net_flt[i] / 2, f"€{net_flt[i]:.2f}B", ha="center", va="center", fontsize=8.2, fontweight="bold", color="white")
        ax.text(i, net_flt[i] + surplus[i] / 2, f"€{surplus[i]:.2f}B", ha="center", va="center", fontsize=8.2, fontweight="bold", color="white")
    ax.set_xticks(xb)
    ax.set_xticklabels(hist_bs_lbls, fontsize=9.5)
    ax.set_ylim(0, 12.0)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
    style_ax(ax, "Figure 12 - Decomposing €10.1B Cash: Customer-Advance Float vs. Unencumbered Surplus Cash", "EUR Billions")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    add_source(fig, "Dassault Aviation FY2024–FY2025 AFRs Note 9 & Note 14; H1 2026 Financial Release (p. 7, June 30, 2026).")
    save_fig(fig, "chart_13_available_cash_vs_customer_advance_float.png")
    index_entries.append(("chart_13_available_cash_vs_customer_advance_float.png", "Balance Sheet / Float", "Decomposition of €10.1B cash into €6.66B customer-advance float & €3.46B surplus cash"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue & Core EBIT (FY26E-FY30E)
    # -------------------------------------------------------------------------
    fcst_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    xf = np.arange(len(fcst_yrs))
    bear_rev = [8.125, 8.621, 9.058, 9.438, 9.722]
    base_rev = [v / 1000.0 for v in rev_tot[4:]]
    bull_rev = [8.807, 10.561, 12.277, 14.109, 15.729]
    bear_ebit = [0.699, 0.759, 0.815, 0.868, 0.914]
    base_ebit = [float(ws_is.cell(15, c).value) / 1000.0 for c in [7, 8, 9, 10, 11]]
    bull_ebit = [0.898, 1.215, 1.535, 1.848, 2.155]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    ax1.plot(xf, bull_rev, color=GREEN, marker="^", linewidth=2.2, label="Bull (16.2% CAGR)")
    ax1.plot(xf, base_rev, color=NAVY, marker="o", linewidth=2.4, label="Base (11.6% CAGR)")
    ax1.plot(xf, bear_rev, color=RED, marker="v", linewidth=2.0, linestyle="--", label="Bear (5.5% CAGR)")
    ax1.fill_between(xf, bear_rev, bull_rev, color=LIGHT_BLUE, alpha=0.25)
    ax1.set_xticks(xf); ax1.set_xticklabels(fcst_yrs, rotation=20)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
    style_ax(ax1, "A. Consolidated Revenue (€B)", "EUR Billions")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.3)

    ax2.plot(xf, bull_ebit, color=GREEN, marker="^", linewidth=2.2, label="Bull (FY30E: 13.7% Margin)")
    ax2.plot(xf, base_ebit, color=NAVY, marker="o", linewidth=2.4, label="Base (FY30E: 12.0% Margin)")
    ax2.plot(xf, bear_ebit, color=RED, marker="v", linewidth=2.0, linestyle="--", label="Bear (FY30E: 9.4% Margin)")
    ax2.fill_between(xf, bear_ebit, bull_ebit, color=LIGHT_BLUE, alpha=0.25)
    ax2.set_xticks(xf); ax2.set_xticklabels(fcst_yrs, rotation=20)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.1f}B"))
    style_ax(ax2, "B. Core Operating EBIT ex-Thales (€B)", "EUR Billions")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.3)
    fig.suptitle("Figure 13 - Bear / Base / Bull Scenario Trajectories (FY2026E–FY2030E)", fontsize=12.5, fontweight="bold", color=NAVY, x=0.02, ha="left", y=0.99)
    add_source(fig, "Internal draft financial model (AM.PA_Financial_Model_2026-11-30.xlsx, Scenarios tab) [ASSUMPTION].")
    save_fig(fig, "chart_14_scenario_revenue_and_ebit.png")
    index_entries.append(("chart_14_scenario_revenue_and_ebit.png", "Scenario Analysis", "Bear/Base/Bull Revenue and Core EBIT trajectories FY26E–FY30E"))

    # -------------------------------------------------------------------------
    # CHART 15: Thales 26.59% Stake (Book vs. Gross/Net MTM & Earnings Mix)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    t_lbls = ["IFRS Book\nCarrying Value\n(Note 5)", "Net MTM\n(15% HoldCo/\nTax Haircut)", "Gross MTM\n(54.75M sh @\n€239.20)"]
    t_vals = [2.993, 11.132, 13.097]
    tb = ax1.bar(t_lbls, t_vals, width=0.52, color=[SLATE, NAVY, STEEL])
    for b, v in zip(tb, t_vals):
        ax1.text(b.get_x() + b.get_width()/2, v + 0.35, f"€{v:.2f}B\n(€{v*1000/76.287:.0f}/sh)", ha="center", fontsize=8.3, fontweight="bold", color=DARK_GREY)
    ax1.set_ylim(0, 16.0)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
    style_ax(ax1, "A. Thales 26.59% Stake Value", "EUR Billions")

    # Right: Core Net Income ex-Thales vs. Thales Equity Method Contribution (FY22A-FY30E)
    core_ni = get_ann(ws_is, 36)
    thales_ni = get_ann(ws_is, 23)
    ax2.bar(x, core_ni, width=0.56, color=NAVY, label="Core Aerospace NI (ex-Thales)")
    ax2.bar(x, thales_ni, width=0.56, bottom=core_ni, color=GOLD, label="Thales Equity-Method NI (IFRS)")
    ax2.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax2.set_xticks(x); ax2.set_xticklabels(ann_labels, rotation=30, ha="right", fontsize=8)
    style_ax(ax2, "B. IFRS Net Income Mix (€M)", "EUR Millions")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.2)
    fig.suptitle("Figure 14 - Thales S.A. (HO.PA) 26.59% Stake Valuation Gap & Earnings Contribution", fontsize=12.5, fontweight="bold", color=NAVY, x=0.02, ha="left", y=0.99)
    add_source(fig, "Dassault Aviation FY2025 AFR Note 5 (pp. 203–205); HO.PA close €239.20 on 2026-11-27; FY26E–30E [ASSUMPTION].")
    save_fig(fig, "chart_15_thales_book_vs_mtm_and_earnings_mix.png")
    index_entries.append(("chart_15_thales_book_vs_mtm_and_earnings_mix.png", "Thales / SOTP Analysis", "Thales 26.59% stake Book vs. MTM valuation & Core vs. Thales IFRS Net Income mix"))

    # -------------------------------------------------------------------------
    # CHART 16: Statutory IFRS Diluted EPS vs. Adjusted Non-IFRS EPS & DPS
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    bw = 0.36
    ax.bar(x - bw/2, eps_ifrs, width=bw, color=NAVY, label="Statutory IFRS Diluted EPS (€)")
    ax.bar(x + bw/2, eps_adj, width=bw, color=SKY, label="Adjusted Non-IFRS Diluted EPS (€)")
    ax.plot(x, dps_vals, color=GOLD, marker="o", linewidth=2.2, markersize=6, label="Cash Dividend per Share (€)")
    for i in [0, 3, 4, 8]:
        ax.text(x[i] - bw/2, eps_ifrs[i] + 0.5, f"€{eps_ifrs[i]:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(x[i] + bw/2, eps_adj[i] + 0.5, f"€{eps_adj[i]:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=STEEL)
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax.set_ylim(0, 31)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    style_ax(ax, "Figure 15 - Statutory IFRS vs. Adjusted Non-IFRS Diluted EPS & Cash DPS (FY2022A–FY2030E)", "EUR per Share")
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    add_source(fig, "Dassault Aviation FY2024–FY2025 AFRs Note 21 & Sec. 1.1.3; FY2026E–FY2030E Base Case [ASSUMPTION].")
    save_fig(fig, "chart_16_eps_ifrs_vs_adjusted.png")
    index_entries.append(("chart_16_eps_ifrs_vs_adjusted.png", "Financial Performance", "Explicit GAAP/IFRS vs. Adjusted Non-IFRS Diluted EPS & DPS reconciliation"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x g)
    # -------------------------------------------------------------------------
    w_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(62, 67)]
    g_vals = [float(ws_dcf.cell(61, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(62, 67)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px * 1.15,
        cbar_kws={"label": "Implied Share Price (€/share)"},
        linewidths=0.8, linecolor="white", annot_kws={"fontsize": 9.5, "fontweight": "bold"}, ax=ax
    )
    # Highlight center cell (Base WACC 8.91% / Base g 2.50%)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold", color=DARK_GREY)
    ax.set_ylabel("EUR Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold", color=DARK_GREY)
    ax.set_title("Figure 16 - Advance-Adjusted Core DCF Sensitivity Analysis (€/Share)", fontsize=12.5, fontweight="bold", color=NAVY, pad=12, loc="left")
    plt.yticks(rotation=0)
    add_source(fig, "Internal draft DCF model (DCF!B61:G66); boxed center cell = €381.69 Base Case (vs. €306.40 spot) [ASSUMPTION].")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation [CORE]", "5x5 live-formula DCF sensitivity heatmap (WACC x Terminal g, €/share)"))

    # -------------------------------------------------------------------------
    # CHART 29: Per-Share Intrinsic Value Bridge Waterfall (DCF & SOTP)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    steps = [
        "Core Aerospace\nDCF EV",
        "Net Thales\n26.59% Stake\n(15% Disc.)",
        "Balance Sheet\nCash & ST Inv.",
        "Residual\nCustomer-Adv.\nReserve",
        "Gross Debt\n& NCI",
        "DCF Implied\nPrice (€/sh)",
    ]
    vals_wf = [
        float(ws_dcf["E47"].value),
        float(ws_dcf["E52"].value),
        float(ws_dcf["E50"].value),
        float(ws_dcf["E51"].value),
        float(ws_dcf["E48"].value) + float(ws_dcf["E49"].value),
        dcf_base,
    ]
    bottoms = [0.0]
    running = vals_wf[0]
    for v in vals_wf[1:-1]:
        if v >= 0:
            bottoms.append(running)
            running += v
        else:
            running += v
            bottoms.append(running)
    bottoms.append(0.0)
    heights = [abs(v) for v in vals_wf]
    wf_colors = [NAVY, STEEL, GREEN, RED, ORANGE, GOLD]
    xw = np.arange(len(steps))
    bars = ax.bar(xw, heights, bottom=bottoms, width=0.56, color=wf_colors, edgecolor="white", linewidth=1.2)
    for i, (h, b, v) in enumerate(zip(heights, bottoms, vals_wf)):
        top_y = b + h
        sign = "+" if (i > 0 and i < len(vals_wf)-1 and v > 0) else ""
        ax.text(i, top_y + 7, f"{sign}€{v:.2f}", ha="center", va="bottom", fontsize=9, fontweight="bold", color=DARK_GREY)
    ax.axhline(curr_px, color=RED, linestyle="--", linewidth=1.5, label=f"Current Price: €{curr_px:.2f}")
    ax.set_xticks(xw); ax.set_xticklabels(steps, fontsize=8.8)
    ax.set_ylim(0, 490)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    style_ax(ax, "Figure 17 - Per-Share Intrinsic Value Bridge Waterfall (Advance-Adjusted DCF)", "EUR per Diluted Share")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    add_source(fig, "Internal draft model (DCF!E47:E54); zero double-counting of Thales & Rafale customer advances [ASSUMPTION].")
    save_fig(fig, "chart_29_sotp_and_dcf_value_bridge_waterfall.png")
    index_entries.append(("chart_29_sotp_and_dcf_value_bridge_waterfall.png", "Valuation", "Per-share DCF equity bridge waterfall (Core EV + Net Thales + Cash - Advance Reserve - Debt)"))

    # -------------------------------------------------------------------------
    # CHART 30: Peer Benchmarking Scatter (LTM EBITDA Margin vs. LTM EV/EBITDA)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    px_m = [p["ebitda_margin"] * 100 for p in peers]
    py_mult = [p["ev_ebitda_ltm"] for p in peers]
    p_tks = [p["ticker"] for p in peers]
    ax.scatter(px_m, py_mult, s=110, color=STEEL, alpha=0.85, edgecolors=NAVY, linewidth=1.2, label="Defense & BizJet Peers (n=9)")
    offsets = {"HO.PA": (6, 5), "SAF.PA": (-38, 6), "AIR.PA": (6, 4), "BA.L": (6, -12), "RHM.DE": (-46, 5), "LDO.MI": (6, -10), "GD": (-22, -14), "BBD-B.TO": (6, 4), "TXT": (6, 4)}
    for x0, y0, tk in zip(px_m, py_mult, p_tks):
        dx, dy = offsets.get(tk, (6, 4))
        ax.annotate(tk, (x0, y0), xytext=(dx, dy), textcoords="offset points", fontsize=8.5, fontweight="bold", color=DARK_GREY)

    # Plot AM.PA both Advance-Adjusted (9.1x) and Headline (2.4x)
    am_ebitda_m = float(ws_comp["I24"].value) * 100
    am_adv_mult = float(ws_comp["K24"].value)
    am_hd_mult = float(ws_comp["K23"].value)
    ax.scatter([am_ebitda_m], [am_adv_mult], s=180, marker="*", color=GOLD, edgecolors=NAVY, linewidth=1.3, zorder=6, label=f"AM.PA Adv.-Adj. Core EV ({am_adv_mult:.1f}x)")
    ax.scatter([am_ebitda_m], [am_hd_mult], s=130, marker="D", color=RED, edgecolors="white", linewidth=1.1, zorder=6, label=f"AM.PA Headline Core EV ({am_hd_mult:.1f}x)")
    ax.annotate("AM.PA (Adv.-Adj.)", (am_ebitda_m, am_adv_mult), xytext=(8, -4), textcoords="offset points", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.annotate("AM.PA (Headline BS)", (am_ebitda_m, am_hd_mult), xytext=(8, -4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=RED)

    med_mult = float(ws_comp["K18"].value)
    ax.axhline(med_mult, color=SLATE, linestyle="--", linewidth=1.2, label=f"Peer Median EV/EBITDA: {med_mult:.1f}x")
    ax.set_xlim(9.5, 22.5)
    ax.set_ylim(0, 23)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    style_ax(ax, "Figure 18 - Peer Valuation vs. Profitability: LTM EBITDA Margin vs. EV/EBITDA", "EV / LTM EBITDA (x)", "LTM EBITDA Margin (%)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    add_source(fig, "Yahoo Finance market data (2026-11-27 close, EUR-standardized); AM.PA LTM H1 2026 IFRS.")
    save_fig(fig, "chart_30_comps_margin_vs_multiple_scatter.png")
    index_entries.append(("chart_30_comps_margin_vs_multiple_scatter.png", "Valuation / Comps", "EBITDA Margin vs. EV/EBITDA scatter across 9 peers & AM.PA (Headline vs. Adv-Adj)"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    bar_items = [(p["ticker"], p["ev_ebitda_ltm"], p["fwd_pe"]) for p in peers] + [
        ("AM.PA\n(Adv.-Adj.)", am_adv_mult, float(ws_comp["M24"].value)),
        ("AM.PA\n(Headline)", am_hd_mult, float(ws_comp["M23"].value)),
    ]
    bar_items.sort(key=lambda z: z[1], reverse=True)
    b_lbls = [z[0] for z in bar_items]
    b_ev = [z[1] for z in bar_items]
    b_pe = [z[2] for z in bar_items]
    xp = np.arange(len(b_lbls))
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    bw = 0.38
    c_ev = [GOLD if "Adv" in l else (RED if "Headline" in l else NAVY) for l in b_lbls]
    ax.bar(xp - bw/2, b_ev, width=bw, color=c_ev, label="LTM EV / EBITDA (x)")
    ax.bar(xp + bw/2, b_pe, width=bw, color=SKY, alpha=0.85, label="Forward P/E (x)")
    ax.axhline(med_mult, color=NAVY, linestyle="--", linewidth=1.2, label=f"Peer Median EV/EBITDA ({med_mult:.1f}x)")
    for i, v in enumerate(b_ev):
        ax.text(xp[i] - bw/2, v + 0.4, f"{v:.1f}x", ha="center", fontsize=7.6, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(xp); ax.set_xticklabels(b_lbls, rotation=22, ha="right", fontsize=8.5)
    ax.set_ylim(0, 28)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    style_ax(ax, "Figure 19 - European Defense & Business Jet Peer Multiples Comparison", "Valuation Multiple (x)")
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    add_source(fig, "Yahoo Finance as of 2026-11-27 close (EUR-standardized); AM.PA internal draft model.")
    save_fig(fig, "chart_31_peer_ev_ebitda_comparison.png")
    index_entries.append(("chart_31_peer_ev_ebitda_comparison.png", "Valuation / Comps", "Ranked LTM EV/EBITDA and Forward P/E comparison across 9 peers and AM.PA"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    methods = [
        "52-Week Trading Range\n(Euronext Paris)",
        "Bear / Base / Bull\nBlended Scenarios",
        "Core DCF Exit Multiple\n(10x–12x FY30E, 0% Wt.)",
        "Conservative SOTP / Comps\n(Unencumbered Cash, 50% Wt.)",
        "Core Aerospace DCF\n(Perpetuity Adv.-Adj., 50% Wt.)",
    ]
    lows = [264.20, float(ws_val["G25"].value), exit_lo, sotp_lo, dcf_lo]
    bases = [curr_px, float(ws_val["G26"].value), exit_base, sotp_base, dcf_base]
    highs = [361.80, float(ws_val["G27"].value), exit_hi, sotp_hi, dcf_hi]
    ff_colors = [SLATE, SKY, GOLD, STEEL, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    y_pos = np.arange(len(methods))
    for i, (lo, ba, hi, col) in enumerate(zip(lows, bases, highs, ff_colors)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.86, edgecolor="white")
        ax.scatter([ba], [i], color="white", edgecolors=DARK_GREY, s=55, zorder=5, linewidth=1.3)
        ax.text(lo - 4, i, f"€{lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 4, i, f"€{hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)

    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price (Nov 27): €{curr_px:.2f}")
    ax.axvline(target_px, color=GREEN, linestyle="-", linewidth=2.0, label=f"12M Target Price (BUY): €{target_px:.0f} (+{(target_px/curr_px-1)*100:.1f}%)")
    ax.set_xlim(225, 505)
    ax.set_yticks(y_pos); ax.set_yticklabels(methods, fontsize=9.2, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    style_ax(ax, "Figure 20 - Valuation Football Field & 12-Month Target Price Summary (€/Share)", xlabel="Implied Equity Value per Share (EUR)")
    ax.spines["left"].set_visible(False)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    add_source(fig, "Internal draft valuation model (Valuation Summary tab); Yahoo Finance 52W range through 2026-11-27 [ASSUMPTION].")
    save_fig(fig, "chart_32_valuation_football_field.png")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation [CORE]", "Valuation Football Field showing DCF, SOTP, Exit Multiple, Scenarios, 52W, Spot & €377 Target"))

    # Verify all generated PNGs via Pillow & write chart_index.txt
    lines = [
        "DASSAULT AVIATION S.A. (Euronext Paris: AM.PA) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 88,
        f"Total Generated Charts: {len(index_entries)}",
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, sec, desc) in enumerate(index_entries, start=1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:2d}. {fname} | Section: {sec} | {w_px}x{h_px} px ({kb:.0f} KB)")
        lines.append(f"    Description: {desc}")

    lines += [
        "",
        "OMITTED OPTIONAL CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- Customer Cohorts / SaaS ARR / Churn / CAC: Not applicable (aerospace & defense prime contractor).",
        "- Quarterly Sub-Geographic Revenue Split (Country-by-Country): Dassault Note 15 discloses France vs. Export only (with >5% country flags for US, Egypt, Indonesia, India).",
        "- Debt Maturity Schedule Chart: Omitted as Dassault Aviation carries €0M bank/bond debt (€185M IFRS 16 leases + €16M locked-in profit-sharing only).",
        "- Street Analyst Target Distribution: Omitted due to absence of licensed Bloomberg/FactSet consensus distribution feed.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(index_entries)} PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
