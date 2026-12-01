#!/usr/bin/env python3
"""
Generate 22 Institutional 300 DPI Charts + chart_index.txt for Saab AB (SAABb.ST).
Reads all model numbers directly from LibreOffice-recalculated SAABb.ST_Financial_Model_2026-11-30.xlsx (data_only=True).
"""

from __future__ import annotations

import json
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/SAABb.ST")
XLSX_PATH = BASE_DIR / "models" / "SAABb.ST_Financial_Model_2026-11-30.xlsx"
PRICES_JSON = BASE_DIR / "data" / "price_history_24m.json"
SCEN_JSON = BASE_DIR / "data" / "scenario_audit_summary.json"
OUT_DIR = BASE_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Liberation Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
TEAL = "#2F8F9D"
GREEN = "#4E9A51"
ORANGE = "#D97724"
RED = "#C00000"
GREY = "#7F7F7F"
LIGHT_GREY = "#D9D9D9"
DARK = "#262626"

PALETTE = [NAVY, BLUE, TEAL, ORANGE, GREEN, "#8E6C88", "#A5A5A5", "#C55A11"]


def save_fig(fig, fname: str, source: str):
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def style_ax(ax, grid_axis="y"):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis=grid_axis, alpha=0.35, linestyle="--")
    if grid_axis == "y":
        ax.grid(axis="x", visible=False)
    elif grid_axis == "x":
        ax.grid(axis="y", visible=False)


def main():
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    prices = json.loads(PRICES_JSON.read_text())
    scen = json.loads(SCEN_JSON.read_text())

    curr_px = float(ws_dcf["C8"].value)        # 643.10
    target_px = float(ws_val["C11"].value)     # 525.00
    dil_shares = float(ws_dcf["C9"].value)     # 541.47M

    catalog = []

    # ------------------------------------------------------------------
    # 1. chart_01: 24M Stock Price Performance (SAAB-B.ST vs OMXS30 & EU Defense)
    # ------------------------------------------------------------------
    saab_s = pd.Series({k: v["close"] for k, v in prices["SAAB-B.ST"].items()})
    saab_s.index = pd.to_datetime(saab_s.index)
    omx_s = pd.Series({k: v["close"] for k, v in prices["^OMX"].items()})
    omx_s.index = pd.to_datetime(omx_s.index)
    rhm_s = pd.Series({k: v["close"] for k, v in prices["RHM.DE"].items()})
    rhm_s.index = pd.to_datetime(rhm_s.index)
    df_p = pd.DataFrame({"SAAB": saab_s, "OMX": omx_s, "RHM": rhm_s}).ffill().dropna()
    idx_df = df_p / df_p.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3.2, 1.0]}, sharex=True)
    ax1.plot(df_p.index, df_p["SAAB"], color=NAVY, lw=2.2, label=f"Saab AB (SAAB-B.ST): SEK {curr_px:.2f}")
    ax1.axhline(target_px, color=RED, ls="--", lw=1.4, label=f"12M Price Target: SEK {target_px:.0f} (Sell, {(target_px/curr_px-1)*100:+.1f}%)")
    ax1.fill_between(df_p.index, df_p["SAAB"], df_p["SAAB"].min() * 0.92, color=LIGHT_BLUE, alpha=0.14)
    ax1.set_ylabel("Share Price (SEK)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 1 — Saab AB (SAAB-B.ST) 24-Month Share Price vs. 12M Target & OMXS30", fontweight="bold", fontsize=12, pad=10)
    style_ax(ax1)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)

    ax2.plot(idx_df.index, idx_df["SAAB"], color=NAVY, lw=1.6, label=f"SAAB-B.ST ({idx_df['SAAB'].iloc[-1]-100:+.0f}%)")
    ax2.plot(idx_df.index, idx_df["OMX"], color=GREY, lw=1.4, ls="--", label=f"OMXS30 ({idx_df['OMX'].iloc[-1]-100:+.0f}%)")
    ax2.set_ylabel("Indexed (100)", fontweight="bold", fontsize=9)
    style_ax(ax2)
    ax2.legend(loc="upper left", frameon=False, fontsize=8.2, ncol=2)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (SAAB-B.ST, ^OMX) as of 2026-11-27 close; internal draft model.")
    catalog.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "24M Stock Price vs. OMXS30 & 12M Target", "Yahoo Finance (2026-11-27)"))

    # ------------------------------------------------------------------
    # 2. chart_02: Consolidated Revenue & YoY Growth (FY22A-FY30E)
    # ------------------------------------------------------------------
    yrs_is = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    revs = [ws_is.cell(6, c).value / 1000.0 for c in is_cols]
    grs = [ws_is.cell(7, c).value * 100.0 for c in is_cols]

    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(yrs_is))
    bar_colors = [NAVY] * 4 + [LIGHT_BLUE] * 5
    bars = ax1.bar(x, revs, width=0.58, color=bar_colors, edgecolor="none", zorder=3)
    for bar, v in zip(bars, revs):
        ax1.text(bar.get_x() + bar.get_width() / 2, v + 3.0, f"{v:.1f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax1.text(3.65, max(revs) * 0.96, "Projected [ASSUMPTION] →", fontsize=8.8, color="#595959")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs_is, fontsize=9.5)
    ax1.set_ylabel("Consolidated Sales (SEK Billions)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, grs, color=ORANGE, marker="o", lw=2.2, ms=6, label="YoY Revenue Growth (%)", zorder=4)
    for xi, g in zip(x, grs):
        ax2.text(xi, g + 1.4, f"{g:.1f}%", ha="center", va="bottom", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Sales Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(0, 36)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E, Base Case)", fontweight="bold", fontsize=12, pad=12)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Saab FY2022-FY2025 Annual Reports; Base Case projections [ASSUMPTION] from Financial Model.")
    catalog.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Consolidated Revenue & YoY Growth (FY22A-FY30E)", "Saab AR 2023-2025 & Model"))

    # ------------------------------------------------------------------
    # 3. chart_03 (CORE): Revenue by Operating Segment (Stacked Area)
    # ------------------------------------------------------------------
    yrs_rev = ["FY23A*", "FY24A*", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_cols_idx = [2, 3, 4, 6, 7, 8, 9, 10]
    seg_names = ["Aeronautics", "Dynamics", "Surveillance", "Naval (ex-Kockums)", "Combitech"]
    seg_series = [[ws_rev.cell(6 + i, c).value / 1000.0 for c in rev_cols_idx] for i in range(5)]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    x = np.arange(len(yrs_rev))
    ax.stackplot(x, *seg_series, labels=seg_names, colors=[NAVY, ORANGE, BLUE, TEAL, GREEN], alpha=0.88)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.2)
    ax.text(2.65, sum(s[-1] for s in seg_series) * 0.94, "Projected [ASSUMPTION] →", fontsize=9, color="#333333")
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_rev, fontsize=9.5)
    ax.set_ylabel("Gross Segment Revenue (SEK Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 3 — Revenue by Operating Segment (FY2023A–FY2030E, Base Case)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.8)
    style_ax(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Saab YE24 p. 23 (*pre-Naval reorg), Q3 2026 Interim Report p. 24 (FY25A restated), Base Model [ASSUMPTION].")
    catalog.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (CORE)", "Revenue by Operating Segment (Stacked Area)", "Revenue Model Tab"))

    # ------------------------------------------------------------------
    # 4. chart_04 (CORE): Revenue by Geography (Stacked Bar)
    # ------------------------------------------------------------------
    geo_labels = ["Sweden", "Rest of Europe", "North America", "Asia", "Latin America", "Other & Undisclosed"]
    geo_vals = []
    # Rows 32..39: 32 Sweden, 33 Rest of Europe, 34 NA, 35 LatAm, 36 Asia, 37 Aus, 38 Africa, 39 Undisclosed
    geo_vals.append([ws_rev.cell(32, c).value / 1000.0 for c in rev_cols_idx])
    geo_vals.append([ws_rev.cell(33, c).value / 1000.0 for c in rev_cols_idx])
    geo_vals.append([ws_rev.cell(34, c).value / 1000.0 for c in rev_cols_idx])
    geo_vals.append([ws_rev.cell(36, c).value / 1000.0 for c in rev_cols_idx])
    geo_vals.append([ws_rev.cell(35, c).value / 1000.0 for c in rev_cols_idx])
    geo_vals.append([(ws_rev.cell(37, c).value + ws_rev.cell(38, c).value + ws_rev.cell(39, c).value) / 1000.0 for c in rev_cols_idx])

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    x = np.arange(len(yrs_rev))
    bottom = np.zeros(len(yrs_rev))
    g_colors = [NAVY, BLUE, TEAL, GREEN, ORANGE, GREY]
    for lbl, arr, colr in zip(geo_labels, geo_vals, g_colors):
        a = np.array(arr)
        ax.bar(x, a, width=0.58, bottom=bottom, label=lbl, color=colr, zorder=3)
        bottom += a
    for xi, tot in zip(x, bottom):
        ax.text(xi, tot + 2.5, f"{tot:.1f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels([y.replace("*", "") for y in yrs_rev], fontsize=9.5)
    ax.set_ylabel("Consolidated Sales (SEK Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(bottom) * 1.15)
    ax.set_title("Figure 4 — Consolidated Revenue by Geographic Region (FY2023A–FY2030E, Base Case)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5, ncol=2)
    style_ax(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Saab FY2024 YE Report p. 23, FY2025 AR p. 152, Q3 2026 Interim Report p. 24, Base Model [ASSUMPTION].")
    catalog.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (CORE)", "Revenue by Geography (Stacked Bar)", "Revenue Model Tab"))

    # ------------------------------------------------------------------
    # 5. chart_05: Order Bookings, Order Backlog & Book-to-Bill
    # ------------------------------------------------------------------
    yrs_bk = ["FY23A", "FY24A", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bk_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    bk_intake = [ws_rev.cell(24, c).value / 1000.0 for c in bk_cols]
    bk_end = [ws_rev.cell(26, c).value / 1000.0 for c in bk_cols]
    btb = [ws_rev.cell(27, c).value for c in bk_cols]

    fig, ax1 = plt.subplots(figsize=(9.2, 5.2))
    x = np.arange(len(yrs_bk))
    w = 0.36
    ax1.bar(x - w / 2, bk_end, w, color=NAVY, label="Ending Order Backlog (SEK B)", zorder=3)
    ax1.bar(x + w / 2, bk_intake, w, color=LIGHT_BLUE, label="Annual Order Intake (SEK B)", zorder=3)
    for xi, v in zip(x, bk_end):
        ax1.text(xi - w / 2, v + 8, f"{v:.0f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs_bk, fontsize=9.0)
    ax1.set_ylabel("SEK Billions", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, max(bk_end) * 1.20)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, btb, color=ORANGE, marker="D", lw=2.2, ms=6, label="Book-to-Bill Ratio (x)", zorder=4)
    ax2.axhline(1.0, color=RED, ls=":", lw=1.2)
    for xi, b in zip(x, btb):
        ax2.text(xi, b + 0.08, f"{b:.2f}x", ha="center", va="bottom", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("Book-to-Bill Ratio (x)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(0, 3.2)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 5 — Order Backlog, Annual Order Intake & Book-to-Bill Normalization (FY23A–FY30E)", fontweight="bold", fontsize=12, pad=12)
    save_fig(fig, "chart_05_order_backlog_and_book_to_bill.png", "Saab Q3 2026 Interim Report p. 21, 23; Base Model projections [ASSUMPTION].")
    catalog.append(("chart_05_order_backlog_and_book_to_bill.png", "Company & Demand", "Order Backlog & Book-to-Bill Normalization", "Revenue Model Tab"))

    # ------------------------------------------------------------------
    # 6. chart_06: Q3 2026 SEK 364.2B Order Backlog Duration Schedule
    # ------------------------------------------------------------------
    dur_lbls = ["Q4 2026E", "FY2027E", "FY2028E", "FY2029E", "After 2029"]
    dur_vals = [27.9, 102.1, 89.2, 62.0, 83.0]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    bars = ax.bar(dur_lbls, dur_vals, color=[NAVY, BLUE, TEAL, LIGHT_BLUE, GREY], width=0.55, zorder=3)
    for b, v in zip(bars, dur_vals):
        ax.text(b.get_x() + b.get_width() / 2, v + 2.0, f"SEK {v:.1f}B\n({v/364.2*100:.1f}%)", ha="center", va="bottom", fontsize=9.0, fontweight="bold")
    ax.set_ylabel("Scheduled Backlog Delivery (SEK Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 122)
    ax.set_title("Figure 6 — Q3 2026 Order Backlog Delivery Schedule (Total: SEK 364.2B, 85% FY27E Coverage)", fontweight="bold", fontsize=11.5, pad=12)
    style_ax(ax)
    save_fig(fig, "chart_06_backlog_duration_profile.png", "Saab Q3 2026 Interim Report (p. 4, Order backlog duration as of 30 Sep 2026).")
    catalog.append(("chart_06_backlog_duration_profile.png", "Company & Demand", "Q3 2026 Backlog Delivery Duration Profile", "Q3 2026 Interim Report p. 4"))

    # ------------------------------------------------------------------
    # 7. chart_07: LTM Q3 2026 Segment Sales vs. Adjusted EBIT Margin
    # ------------------------------------------------------------------
    s_lbls = ["Surveillance*", "Dynamics", "Aeronautics", "Naval", "Combitech"]
    s_sales = [27.403, 23.558, 21.602, 18.145, 5.199]
    s_ebit_m = [13.13, 17.48, 6.23, 4.97, 10.79]  # Surveillance adj ex-336M TransponderTech gain
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(s_lbls))
    bars = ax1.bar(x, s_sales, width=0.52, color=NAVY, alpha=0.88, label="LTM Q3 2026 Sales (SEK B)", zorder=3)
    for b, v in zip(bars, s_sales):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.6, f"{v:.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(s_lbls, fontsize=9.8)
    ax1.set_ylabel("LTM Sales (SEK Billions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 33)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, s_ebit_m, color=ORANGE, marker="o", lw=2.4, ms=8, label="LTM Adj. EBIT Margin (%)", zorder=4)
    for xi, m in zip(x, s_ebit_m):
        ax2.text(xi, m + 0.8, f"{m:.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("LTM Adj. EBIT Margin (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 22)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 7 — LTM Q3 2026 Segment Scale vs. Profitability (*Surveillance Ex-Divestment Gain)", fontweight="bold", fontsize=11.5, pad=12)
    save_fig(fig, "chart_07_segment_ebit_margin_comparison.png", "Saab Q3 2026 Interim Report (p. 24; Surveillance LTM EBIT adjusted for SEK 336M TransponderTech gain).")
    catalog.append(("chart_07_segment_ebit_margin_comparison.png", "Company 101", "LTM Q3 2026 Segment Scale vs. EBIT Margin", "Q3 2026 Interim Report p. 24"))

    # ------------------------------------------------------------------
    # 8. chart_08: Workforce Scaling (FY2021A-Q3 2026A FTEs)
    # ------------------------------------------------------------------
    fte_yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A"]
    fte_vals = [18011, 19121, 21610, 24523, 27865, 30649]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    bars = ax.bar(fte_yrs, [v / 1000.0 for v in fte_vals], color=[GREY, GREY, BLUE, BLUE, NAVY, NAVY], width=0.52, zorder=3)
    for b, v in zip(bars, fte_vals):
        ax.text(b.get_x() + b.get_width() / 2, v / 1000.0 + 0.6, f"{v:,}", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_ylabel("Full-Time Equivalents (Thousands)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 35.5)
    ax.set_title("Figure 8 — Rapid Workforce Scaling: +12,638 FTEs Added Since FY2021 (+70.2%)", fontweight="bold", fontsize=11.5, pad=12)
    style_ax(ax)
    save_fig(fig, "chart_08_fte_headcount_growth.png", "Saab FY2025 Annual Report p. 226; Q3 2026 Interim Report p. 2, 24.")
    catalog.append(("chart_08_fte_headcount_growth.png", "Company 101", "Workforce Scaling (FY21A-Q3 26A FTEs)", "AR25 p. 226 & Q3 26 p. 24"))

    # ------------------------------------------------------------------
    # 9. chart_09: Dual-Class Ownership & Voting Power (30 Sep 2026)
    # ------------------------------------------------------------------
    own_lbls = ["Investor AB", "Wallenberg Inv.", "BlackRock", "Vanguard", "Swedbank Robur", "Other Inst. & Retail"]
    cap_pct = [30.2, 8.7, 3.7, 2.6, 2.4, 52.4]
    vote_pct = [39.9, 7.6, 3.2, 2.2, 2.1, 45.0]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    y = np.arange(len(own_lbls))
    h = 0.36
    ax.barh(y + h / 2, cap_pct, h, color=LIGHT_BLUE, label="% of Capital (Economic Ownership)", zorder=3)
    ax.barh(y - h / 2, vote_pct, h, color=NAVY, label="% of Voting Rights (Class A = 10 Votes)", zorder=3)
    for yi, c_v, v_v in zip(y, cap_pct, vote_pct):
        ax.text(c_v + 0.8, yi + h / 2, f"{c_v:.1f}%", va="center", fontsize=8.5, color=BLUE, fontweight="bold")
        ax.text(v_v + 0.8, yi - h / 2, f"{v_v:.1f}%", va="center", fontsize=8.5, color=NAVY, fontweight="bold")
    ax.set_yticks(y)
    ax.set_yticklabels(own_lbls, fontsize=9.5)
    ax.invert_yaxis()
    ax.set_xlabel("Shareholding (%)", fontweight="bold", fontsize=10)
    ax.set_xlim(0, 62)
    ax.set_title("Figure 9 — Shareholder & Dual-Class Governance Structure (Wallenberg Sphere: 47.5% Votes)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax, grid_axis="x")
    save_fig(fig, "chart_09_ownership_and_voting_structure.png", "Saab Q3 2026 Interim Report (p. 11, Modular Finance as of 30 Sep 2026; ex-treasury shares).")
    catalog.append(("chart_09_ownership_and_voting_structure.png", "Management & Governance", "Dual-Class Ownership & Voting Structure", "Q3 2026 Interim Report p. 11"))

    # ------------------------------------------------------------------
    # 10. chart_10: Gross Margin, EBITDA Margin & EBIT Margin Trajectory
    # ------------------------------------------------------------------
    gm = [ws_is.cell(10, c).value * 100.0 for c in is_cols]
    ebitda_m = [ws_is.cell(21, c).value * 100.0 for c in is_cols]
    ebit_m = [ws_is.cell(17, c).value * 100.0 for c in is_cols]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(yrs_is))
    ax.plot(x, gm, color=NAVY, marker="s", lw=2.2, ms=6, label="Gross Margin (%)")
    ax.plot(x, ebitda_m, color=TEAL, marker="^", lw=2.2, ms=6, label="EBITDA Margin (%)")
    ax.plot(x, ebit_m, color=ORANGE, marker="o", lw=2.4, ms=6.5, label="EBIT Margin (%) — SBC Expensed")
    for xi, g, ed, eb in zip(x, gm, ebitda_m, ebit_m):
        ax.text(xi, g + 0.6, f"{g:.1f}%", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
        ax.text(xi, ed + 0.6, f"{ed:.1f}%", ha="center", fontsize=8.0, color=TEAL, fontweight="bold")
        ax.text(xi, eb - 1.3, f"{eb:.1f}%", ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_is, fontsize=9.5)
    ax.set_ylabel("Margin (% of Sales)", fontweight="bold", fontsize=10)
    ax.set_ylim(5, 28)
    ax.set_title("Figure 10 — Margin Expansion Trajectory: Gross, EBITDA & EBIT Margins (FY22A–FY30E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    save_fig(fig, "chart_10_gross_and_ebit_margin_trajectory.png", "Saab IFRS Statements (FY22A-FY25A); Base Case model [ASSUMPTION].")
    catalog.append(("chart_10_gross_and_ebit_margin_trajectory.png", "Financial Performance", "Gross, EBITDA & EBIT Margin Trajectory", "Income Statement Tab"))

    # ------------------------------------------------------------------
    # 11. chart_11: Operating Expense & R&D Intensity (% of Sales)
    # ------------------------------------------------------------------
    mkt_pct = [-ws_is.cell(11, c).value / ws_is.cell(6, c).value * 100.0 for c in is_cols]
    ga_pct = [-ws_is.cell(12, c).value / ws_is.cell(6, c).value * 100.0 for c in is_cols]
    rd_pct = [-ws_is.cell(13, c).value / ws_is.cell(6, c).value * 100.0 for c in is_cols]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(yrs_is))
    ax.plot(x, rd_pct, color=RED, marker="o", lw=2.3, ms=6, label="Internally Funded R&D (% of Sales)")
    ax.plot(x, mkt_pct, color=NAVY, marker="s", lw=2.0, ms=5.5, label="Marketing Expenses (% of Sales)")
    ax.plot(x, ga_pct, color=TEAL, marker="^", lw=2.0, ms=5.5, label="Administrative Expenses (% of Sales)")
    for xi, r_v, m_v in zip(x, rd_pct, mkt_pct):
        ax.text(xi, r_v + 0.25, f"{r_v:.1f}%", ha="center", fontsize=8.0, color=RED, fontweight="bold")
        ax.text(xi, m_v - 0.45, f"{m_v:.1f}%", ha="center", fontsize=8.0, color=NAVY)
    ax.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_is, fontsize=9.5)
    ax.set_ylabel("% of Consolidated Sales", fontweight="bold", fontsize=10)
    ax.set_ylim(1.5, 7.2)
    ax.set_title("Figure 11 — OpEx Leverage vs. Elevated R&D Reinvestment (FY22A–FY30E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    save_fig(fig, "chart_11_opex_and_rd_leverage.png", "Saab IFRS Statements (FY22A-FY25A); Base Case model [ASSUMPTION].")
    catalog.append(("chart_11_opex_and_rd_leverage.png", "Financial Performance", "SG&A Operating Leverage & R&D Intensity", "Income Statement Tab"))

    # ------------------------------------------------------------------
    # 12. chart_12: Cash Flow Quality — Levered FCF vs. FCF ex-Advances
    # ------------------------------------------------------------------
    lfcf = [ws_cf.cell(20, c).value / 1000.0 for c in is_cols]
    rec_fcf = [ws_cf.cell(31, c).value / 1000.0 for c in is_cols]
    adv_wc = [ws_cf.cell(10, c).value / 1000.0 for c in is_cols]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(yrs_is))
    w = 0.28
    ax.bar(x - w, lfcf, w, color=NAVY, label="Headline Levered FCF (CFO - CapEx)", zorder=3)
    ax.bar(x, rec_fcf, w, color=TEAL, label="Underlying FCF ex-Net Customer Advances", zorder=3)
    ax.bar(x + w, adv_wc, w, color=ORANGE, alpha=0.85, label="Net Customer Advance ΔWC (Contract Liab/Assets)", zorder=3)
    ax.axhline(0, color=DARK, lw=1.0)
    ax.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_is, fontsize=9.5)
    ax.set_ylabel("SEK Billions", fontweight="bold", fontsize=10)
    ax.set_title("Figure 12 — Cash Flow Quality: Headline Levered FCF vs. Customer Advance Working Capital", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    save_fig(fig, "chart_12_fcf_vs_capex_and_advances.png", "Saab Cash Flow Statements (FY22A-FY25A); Base Case projections [ASSUMPTION].")
    catalog.append(("chart_12_fcf_vs_capex_and_advances.png", "Financial Performance", "Headline FCF vs. Customer Advance ΔWC", "Cash Flow Statement Tab"))

    # ------------------------------------------------------------------
    # 13. chart_13: Contract Liabilities (Advances) vs. CapEx Intensity
    # ------------------------------------------------------------------
    cl_vals = [ws_bs.cell(28, c).value / 1000.0 for c in is_cols]
    capex_pct = [ws_cf.cell(19, c).value / ws_is.cell(6, c).value * 100.0 for c in is_cols]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(yrs_is))
    bars = ax1.bar(x, cl_vals, width=0.52, color=BLUE, alpha=0.85, label="Contract Liabilities / Customer Advances (SEK B)", zorder=3)
    for b, v in zip(bars, cl_vals):
        ax1.text(b.get_x() + b.get_width() / 2, v + 1.2, f"{v:.1f}", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs_is, fontsize=9.5)
    ax1.set_ylabel("Contract Liabilities (SEK Billions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(cl_vals) * 1.22)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, capex_pct, color=RED, marker="D", lw=2.3, ms=6, label="Total CapEx Intensity (% of Sales)", zorder=4)
    for xi, cp in zip(x, capex_pct):
        ax2.text(xi, cp + 0.35, f"{cp:.1f}%", ha="center", fontsize=8.2, color=RED, fontweight="bold")
    ax2.set_ylabel("Total CapEx (% of Sales)", fontweight="bold", color=RED)
    ax2.set_ylim(0, 12.5)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 13 — Customer Advance Balance (Contract Liabilities) vs. Peak CapEx Buildout", fontweight="bold", fontsize=11.5, pad=12)
    save_fig(fig, "chart_13_contract_liabilities_vs_capex.png", "Saab Balance Sheet & Cash Flow Statement (FY22A-FY25A); Base Model [ASSUMPTION].")
    catalog.append(("chart_13_contract_liabilities_vs_capex.png", "Financial Performance", "Contract Liabilities vs. CapEx Intensity", "BS & CF Tabs"))

    # ------------------------------------------------------------------
    # 14. chart_14: Bear / Base / Bull Scenario Revenue & Valuation Comparison
    # ------------------------------------------------------------------
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(55% Prob.)", "Bull Case\n(25% Prob.)"]
    sc_rev30 = [scen["Bear"]["rev_30"] / 1000.0, scen["Base"]["rev_30"] / 1000.0, scen["Bull"]["rev_30"] / 1000.0]
    sc_ebit30 = [scen["Bear"]["ebit_m_30"] * 100.0, scen["Base"]["ebit_m_30"] * 100.0, scen["Bull"]["ebit_m_30"] * 100.0]
    sc_pt = [scen["Bear"]["blended_rounded"], scen["Base"]["blended_rounded"], scen["Bull"]["blended_rounded"]]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    x = np.arange(3)
    b1 = ax1.bar(x, sc_rev30, width=0.5, color=[RED, NAVY, GREEN], alpha=0.86, zorder=3)
    for b, r_v, em in zip(b1, sc_rev30, sc_ebit30):
        ax1.text(b.get_x() + b.get_width() / 2, r_v + 4, f"SEK {r_v:.1f}B\n({em:.1f}% EBIT)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(sc_names, fontsize=9)
    ax1.set_ylabel("FY2030E Revenue (SEK B)", fontweight="bold")
    ax1.set_ylim(0, 245)
    ax1.set_title("FY2030E Revenue & EBIT Margin", fontweight="bold", fontsize=10.5)
    style_ax(ax1)

    b2 = ax2.bar(x, sc_pt, width=0.5, color=[RED, NAVY, GREEN], alpha=0.86, zorder=3)
    ax2.axhline(curr_px, color=DARK, ls="--", lw=1.6, label=f"Current: SEK {curr_px:.1f}")
    for b, p_v in zip(b2, sc_pt):
        ret = (p_v / curr_px - 1) * 100
        ax2.text(b.get_x() + b.get_width() / 2, p_v + 15, f"SEK {p_v:.0f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax2.set_xticks(x)
    ax2.set_xticklabels(sc_names, fontsize=9)
    ax2.set_ylabel("Blended Target Price (SEK / Share)", fontweight="bold")
    ax2.set_ylim(0, 860)
    ax2.set_title("Implied Share Price vs. Current (Asymmetric Risk)", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating & Valuation Summary [ASSUMPTION]", fontweight="bold", fontsize=12, y=1.01)
    save_fig(fig, "chart_14_scenario_revenue_ebit_comparison.png", "Internal draft Financial Model (Scenarios tab; Case 1/2/3 audited with BS Check = 0.00).")
    catalog.append(("chart_14_scenario_revenue_ebit_comparison.png", "Scenario Analysis", "Bear / Base / Bull FY30E Revenue & Implied Price", "Scenarios Tab"))

    # ------------------------------------------------------------------
    # 15. chart_15: Defense TAM / SAM / Saab SOM Evolution (2025-2030E)
    # ------------------------------------------------------------------
    t_yrs = ["2025A", "2026E", "2027E", "2028E", "2029E", "2030E"]
    sam_vals = [875, 950, 1060, 1180, 1310, 1450]  # SEK B [ASSUMPTION]
    som_vals = [79.1, 99.4, 120.2, 138.9, 155.6, 171.1]
    share_pct = [s / m * 100 for s, m in zip(som_vals, sam_vals)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(t_yrs))
    ax1.bar(x, sam_vals, width=0.52, color=LIGHT_BLUE, alpha=0.75, label="Saab Serviceable Addressable Market — SAM (SEK B)", zorder=3)
    ax1.bar(x, som_vals, width=0.52, color=NAVY, label="Saab Consolidated Revenue — SOM (SEK B)", zorder=4)
    ax1.set_xticks(x)
    ax1.set_xticklabels(t_yrs, fontsize=9.5)
    ax1.set_ylabel("Market Size / Revenue (SEK Billions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 1750)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, share_pct, color=ORANGE, marker="o", lw=2.3, ms=6.5, label="Saab Share of SAM (%)", zorder=5)
    for xi, sp in zip(x, share_pct):
        ax2.text(xi, sp + 0.35, f"{sp:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("Saab Share of SAM (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(5, 15)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 15 — NATO & Allied Defense SAM Expansion vs. Saab Revenue Share (2025–2030E)", fontweight="bold", fontsize=11.5, pad=12)
    save_fig(fig, "chart_15_defense_tam_evolution.png", "SIPRI Military Expenditure Database (Apr 2026), NATO reports, internal SAM/SOM estimates [ASSUMPTION].")
    catalog.append(("chart_15_defense_tam_evolution.png", "Industry & TAM", "Serviceable Addressable Market (SAM) vs. Saab SOM", "SIPRI/NATO & Model"))

    # ------------------------------------------------------------------
    # 16. chart_16: Competitive Positioning Matrix (Growth vs. EBITDA Margin)
    # ------------------------------------------------------------------
    p_names, p_gr, p_mg, p_ev = [], [], [], []
    for r in range(6, 18):
        lbl = ws_comp.cell(r, 1).value.split(" (")[0].replace(" Corp.", "").replace(" AG", "").replace(" plc", "").replace(" S.A.", "").replace(" S.p.A.", "").replace(" SA", "").replace(" ASA", "")
        p_names.append(lbl)
        p_gr.append(ws_comp.cell(r, 6).value * 100.0)
        p_mg.append(ws_comp.cell(r, 7).value * 100.0)
        p_ev.append(ws_comp.cell(r, 4).value)
    saab_gr = ws_comp["F29"].value * 100.0
    saab_mg = ws_comp["G29"].value * 100.0

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    sizes = [max(70, min(500, e * 0.25)) for e in p_ev]
    ax.scatter(p_gr[:8], p_mg[:8], s=sizes[:8], color=BLUE, alpha=0.72, edgecolors=NAVY, lw=1.1, label="European Defense Primes", zorder=3)
    ax.scatter(p_gr[8:], p_mg[8:], s=sizes[8:], color=GREY, alpha=0.65, edgecolors=DARK, lw=1.1, label="U.S. Defense Primes", zorder=3)
    ax.scatter([saab_gr], [saab_mg], s=260, color=RED, marker="*", edgecolors="black", lw=1.0, label="Saab AB (SAAB-B.ST)", zorder=5)
    offsets = {
        "Rheinmetall": (-3, 0.7), "BAE Systems": (1.2, -0.7), "Thales": (1.2, 0.5),
        "Safran": (1.2, 0.5), "Dassault Aviation": (-5, 0.7), "Leonardo": (1.2, -0.8),
        "Kongsberg Gruppen": (-8, 0.7), "Hensoldt": (1.2, 0.4),
        "Lockheed Martin": (1.2, -0.8), "Northrop Grumman": (1.2, 0.5),
        "General Dynamics": (1.2, -0.8), "RTX Corporation": (1.2, 0.5),
    }
    for nm, gx, my in zip(p_names, p_gr, p_mg):
        dx, dy = offsets.get(nm, (1.0, 0.4))
        ax.annotate(nm, (gx, my), xytext=(gx + dx, my + dy), fontsize=8.2, color=DARK)
    ax.annotate("Saab AB", (saab_gr, saab_mg), xytext=(saab_gr + 1.5, saab_mg + 0.5), fontsize=9.5, fontweight="bold", color=RED)
    ax.axvline(np.median(p_gr), color=GREY, ls="--", lw=0.9)
    ax.axhline(np.median(p_mg), color=GREY, ls="--", lw=0.9)
    ax.set_xlabel("YoY Revenue Growth (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10)
    ax.set_xlim(2, 55)
    ax.set_ylim(9, 23)
    ax.set_title("Figure 16 — Global Defense Competitive Positioning: Growth vs. EBITDA Margin (Bubble = EV)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax, grid_axis="both")
    save_fig(fig, "chart_16_competitive_positioning_matrix.png", "Yahoo Finance (2026-11-27 close) & Saab Q3 2026 Interim Report (Comparable Companies tab).")
    catalog.append(("chart_16_competitive_positioning_matrix.png", "Competitive Landscape", "Growth vs. EBITDA Margin Matrix (12 Primes + Saab)", "Comparable Companies Tab"))

    # ------------------------------------------------------------------
    # 17. chart_18: ROCE, ROE & Net Liquidity Transformation (FY21A-Q3 26A)
    # ------------------------------------------------------------------
    c_yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A"]
    roce = [8.1, 8.8, 11.9, 13.6, 16.5, 16.7]
    roe = [9.0, 8.6, 11.1, 12.4, 16.0, 16.3]
    net_liq = [-2.125, 2.432, 2.343, 2.211, 3.989, 8.679]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(c_yrs))
    bar_c = [RED if v < 0 else LIGHT_BLUE for v in net_liq]
    bars = ax1.bar(x, net_liq, width=0.48, color=bar_c, alpha=0.82, label="Headline Net Liquidity / (Debt) (SEK B)", zorder=3)
    for b, v in zip(bars, net_liq):
        ax1.text(b.get_x() + b.get_width() / 2, v + (0.3 if v >= 0 else -0.7), f"{v:+.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY if v >= 0 else RED)
    ax1.axhline(0, color=DARK, lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(c_yrs, fontsize=9.5)
    ax1.set_ylabel("Net Liquidity / (Net Debt) (SEK B)", fontweight="bold", color=NAVY)
    ax1.set_ylim(-4, 11.5)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, roce, color=NAVY, marker="o", lw=2.3, ms=6.5, label="ROCE (%)")
    ax2.plot(x, roe, color=ORANGE, marker="s", lw=2.1, ms=6, ls="--", label="ROE (%)")
    for xi, rc in zip(x, roce):
        ax2.text(xi, rc + 0.5, f"{rc:.1f}%", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
    ax2.set_ylabel("Return on Capital / Equity (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(4, 21)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 18 — Capital Returns (ROCE / ROE) & Fortress Balance Sheet Inflection (FY21A–Q3 26A)", fontweight="bold", fontsize=11.5, pad=12)
    save_fig(fig, "chart_18_roce_roe_net_liquidity.png", "Saab FY2025 Annual Report p. 226; Q3 2026 Interim Report p. 6, 20.")
    catalog.append(("chart_18_roce_roe_net_liquidity.png", "Financial Performance", "ROCE, ROE & Net Liquidity Inflection", "AR25 p. 226 & Q3 26 p. 6"))

    # ------------------------------------------------------------------
    # 18. chart_28 (CORE): DCF 5x5 Sensitivity Heatmap (WACC x g)
    # ------------------------------------------------------------------
    wacc_lbls = [f"{ws_dcf.cell(r, 1).value*100:.2f}%" for r in range(51, 56)]
    g_lbls = [f"{ws_dcf.cell(50, c).value*100:.2f}%" for c in range(2, 7)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(51, 56)], dtype=float)
    df_hm = pd.DataFrame(mat, index=wacc_lbls, columns=g_lbls)

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".1f", cmap="RdYlGn", center=curr_px,
        cbar_kws={"label": "Implied Share Price (SEK)"}, linewidths=0.8, linecolor="white", ax=ax,
        annot_kws={"size": 9.8, "weight": "bold"}
    )
    # Highlight Base center cell (2, 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title(f"Figure 28 — Perpetuity DCF 5x5 Sensitivity (SEK/sh; Center = SEK {mat[2,2]:.1f} vs. Current SEK {curr_px:.1f})", fontweight="bold", fontsize=11, pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal draft Financial Model (DCF tab, live SUMPRODUCT 5x5 grid; Base WACC 7.78%, g 3.00%).")
    catalog.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation (CORE)", "DCF 5x5 Sensitivity Heatmap (WACC x g)", "DCF Tab"))

    # ------------------------------------------------------------------
    # 19. chart_29: DCF Value Bridge Waterfall (Enterprise to Equity / Share)
    # ------------------------------------------------------------------
    pv_ufcf = ws_dcf["C38"].value / dil_shares
    pv_tv = ws_dcf["C40"].value / dil_shares
    net_cash_ps = (ws_dcf["F8"].value - ws_dcf["C11"].value) / dil_shares
    eq_inv_ps = ws_dcf["F9"].value / dil_shares
    nci_ps = -ws_dcf["F10"].value / dil_shares
    tot_ps = ws_dcf["C46"].value

    wf_lbls = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (EOY)", "Net Cash\n(ex-Helsing)", "Helsing GmbH\n& Assoc. Stake", "Less:\nNCI", "Perpetuity\nDCF Value"]
    wf_vals = [pv_ufcf, pv_tv, net_cash_ps, eq_inv_ps, nci_ps, tot_ps]
    bottoms = [0, pv_ufcf, pv_ufcf + pv_tv, pv_ufcf + pv_tv + net_cash_ps, pv_ufcf + pv_tv + net_cash_ps + eq_inv_ps, 0]
    wf_colors = [BLUE, NAVY, GREEN, TEAL, RED, ORANGE]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    x = np.arange(len(wf_lbls))
    for i in range(len(wf_lbls)):
        val = wf_vals[i]
        bot = bottoms[i]
        ax.bar(x[i], abs(val), bottom=bot if val >= 0 else bot + val, width=0.52, color=wf_colors[i], alpha=0.88, zorder=3)
        y_txt = (bot + val) + 10 if val >= 0 else bot + 10
        ax.text(x[i], y_txt, f"SEK {val:+.1f}" if 0 < i < 5 else f"SEK {val:.1f}", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.axhline(curr_px, color=RED, ls="--", lw=1.6, label=f"Current Price: SEK {curr_px:.1f}")
    ax.set_xticks(x)
    ax.set_xticklabels(wf_lbls, fontsize=9.0)
    ax.set_ylabel("Value per Diluted Share (SEK)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 710)
    ax.set_title("Figure 29 — Base Case Perpetuity DCF Value Bridge (Incl. SEK 17.8/sh Helsing & Assoc. Stake)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    style_ax(ax)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Internal draft Financial Model (DCF tab; 541.47M Q3 2026 diluted shares).")
    catalog.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation", "DCF Enterprise-to-Equity Value Bridge Waterfall", "DCF Tab"))

    # ------------------------------------------------------------------
    # 20. chart_30: Trading Comps Scatter — Growth vs. FY+1 EV/EBITDA
    # ------------------------------------------------------------------
    p_mult = [ws_comp.cell(r, 12).value for r in range(6, 18)]
    saab_mult = ws_comp["L29"].value
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    ax.scatter(p_gr[:8], p_mult[:8], s=95, color=BLUE, edgecolors=NAVY, lw=1.1, label="European Defense Primes (n=8)", zorder=3)
    ax.scatter(p_gr[8:], p_mult[8:], s=95, color=GREY, edgecolors=DARK, lw=1.1, label="U.S. Defense Primes (n=4)", zorder=3)
    ax.scatter([saab_gr], [saab_mult], s=260, color=RED, marker="*", edgecolors="black", lw=1.0, label=f"Saab AB ({saab_mult:.1f}x FY27E)", zorder=5)
    # Trendline across 12 peers
    coef = np.polyfit(p_gr, p_mult, 1)
    xs = np.linspace(5, 50, 100)
    ax.plot(xs, np.polyval(coef, xs), color=NAVY, ls="--", lw=1.3, alpha=0.75, label="Peer Regression Line")
    for nm, gx, my in zip(p_names, p_gr, p_mult):
        dy = 0.6 if nm not in ("Leonardo", "Rheinmetall", "General Dynamics") else -1.1
        dx = -4.0 if nm in ("Kongsberg Gruppen", "Dassault Aviation") else 0.9
        ax.annotate(nm, (gx, my), xytext=(gx + dx, my + dy), fontsize=8.2, color=DARK)
    ax.annotate("Saab AB (Rich vs. Trend)", (saab_gr, saab_mult), xytext=(saab_gr + 1.5, saab_mult + 0.5), fontsize=9.2, fontweight="bold", color=RED)
    ax.set_xlabel("YoY Revenue Growth (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("FY+1 EV / EBITDA (x)", fontweight="bold", fontsize=10)
    ax.set_xlim(2, 54)
    ax.set_ylim(8, 26.5)
    ax.set_title("Figure 30 — Defense Prime Valuation vs. Growth: FY+1 EV/EBITDA Regression", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
    style_ax(ax, grid_axis="both")
    save_fig(fig, "chart_30_comps_growth_vs_multiple_scatter.png", "Yahoo Finance (2026-11-27 close) & internal draft model (Comparable Companies tab).")
    catalog.append(("chart_30_comps_growth_vs_multiple_scatter.png", "Valuation", "Growth vs. FY+1 EV/EBITDA Regression Scatter", "Comparable Companies Tab"))

    # ------------------------------------------------------------------
    # 21. chart_31: Peer Multiples Comparison (FY+1 EV/EBITDA & FY+1 P/E)
    # ------------------------------------------------------------------
    all_lbls = p_names + ["Saab AB"]
    all_ev_eb = p_mult + [saab_mult]
    all_pe = [ws_comp.cell(r, 13).value for r in range(6, 18)] + [ws_comp["M29"].value]
    order = np.argsort(all_ev_eb)[::-1]
    s_lbls_o = [all_lbls[i] for i in order]
    s_ev_o = [all_ev_eb[i] for i in order]
    s_pe_o = [all_pe[i] for i in order]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 5.2), sharey=True)
    y = np.arange(len(s_lbls_o))
    c1 = [RED if l == "Saab AB" else NAVY for l in s_lbls_o]
    ax1.barh(y, s_ev_o, color=c1, height=0.62, alpha=0.88, zorder=3)
    ax1.axvline(ws_comp["L26"].value, color=ORANGE, ls="--", lw=1.6, label=f"EU Median: {ws_comp['L26'].value:.1f}x")
    for yi, v in zip(y, s_ev_o):
        ax1.text(v + 0.35, yi, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold" if s_lbls_o[yi] == "Saab AB" else "normal")
    ax1.set_yticks(y)
    ax1.set_yticklabels(s_lbls_o, fontsize=9.0)
    ax1.invert_yaxis()
    ax1.set_xlim(0, 28)
    ax1.set_xlabel("FY+1 EV / EBITDA (x)", fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax1, grid_axis="x")

    c2 = [RED if l == "Saab AB" else TEAL for l in s_lbls_o]
    ax2.barh(y, s_pe_o, color=c2, height=0.62, alpha=0.88, zorder=3)
    ax2.axvline(ws_comp["M26"].value, color=ORANGE, ls="--", lw=1.6, label=f"EU Median: {ws_comp['M26'].value:.1f}x")
    for yi, v in zip(y, s_pe_o):
        ax2.text(v + 0.5, yi, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold" if s_lbls_o[yi] == "Saab AB" else "normal")
    ax2.set_xlim(0, 39)
    ax2.set_xlabel("FY+1 P / E (x)", fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax2, grid_axis="x")
    fig.suptitle("Figure 31 — Saab AB Trades at Steep Premium to European & U.S. Defense Peers", fontweight="bold", fontsize=12, y=0.99)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance (2026-11-27 close) & internal draft model (Comparable Companies tab).")
    catalog.append(("chart_31_peer_multiples_comparison.png", "Valuation", "Peer FY+1 EV/EBITDA & P/E Multiple Comparison", "Comparable Companies Tab"))

    # ------------------------------------------------------------------
    # 22. chart_32 (CORE): Valuation Football Field
    # ------------------------------------------------------------------
    ff_methods = [
        "DCF Perpetuity Growth\n(50% Wt | ±50bps WACC/g)",
        "DCF Exit Multiple\n(25% Wt | ±50bps / ±1.5x)",
        "EU Defense Comps\n(25% Wt | 25th–75th FY+1)",
        "Blended 12M Target Range\n(50% / 25% / 25%)",
        "Bear / Base / Bull\nScenario Range",
        "52-Week Trading Range\n(Nasdaq Stockholm)",
    ]
    ff_lows = [
        ws_val["B6"].value,
        ws_val["B7"].value,
        ws_val["B8"].value,
        ws_val["B10"].value,
        scen["Bear"]["blended_rounded"],
        ws_val["B9"].value,
    ]
    ff_highs = [
        ws_val["D6"].value,
        ws_val["D7"].value,
        ws_val["D8"].value,
        ws_val["D10"].value,
        scen["Bull"]["blended_rounded"],
        ws_val["D9"].value,
    ]
    ff_mids = [
        ws_val["C6"].value,
        ws_val["C7"].value,
        ws_val["C8"].value,
        ws_val["C11"].value,
        scen["Base"]["blended_rounded"],
        curr_px,
    ]
    ff_colors = [NAVY, BLUE, TEAL, ORANGE, GREEN, GREY]

    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    y = np.arange(len(ff_methods))
    lbl_bbox = dict(boxstyle="round,pad=0.14", facecolor="white", edgecolor="none", alpha=0.88)
    for i in range(len(ff_methods)):
        lo, hi, mid = ff_lows[i], ff_highs[i], ff_mids[i]
        ax.barh(i, hi - lo, left=lo, height=0.52, color=ff_colors[i], alpha=0.84, zorder=3)
        ax.plot(mid, i, marker="D", color="white", markeredgecolor=DARK, ms=6.5, zorder=5)
        ax.text(lo - 9, i, f"SEK {lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", bbox=lbl_bbox, zorder=6)
        ax.text(hi + 9, i, f"SEK {hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", bbox=lbl_bbox, zorder=6)
    ax.axvline(curr_px, color=RED, ls="--", lw=1.9, label=f"Current Close (2026-11-27): SEK {curr_px:.2f}", zorder=4)
    ax.axvline(target_px, color=DARK, ls="-", lw=1.9, label=f"12M Target Price (Sell): SEK {target_px:.0f} (-18.4%)", zorder=4)
    ax.set_yticks(y)
    ax.set_yticklabels(ff_methods, fontsize=9.0)
    ax.invert_yaxis()
    ax.set_xlim(215, 875)
    ax.set_xlabel("Implied Share Price (SEK per Share)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 32 — Saab AB Valuation Football Field (SEK per Share)", fontweight="bold", fontsize=12, pad=30)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
    style_ax(ax, grid_axis="x")
    save_fig(fig, "chart_32_valuation_football_field.png", "Internal draft Financial Model (Valuation Summary & Scenarios tabs); Yahoo Finance (2026-11-27).")
    catalog.append(("chart_32_valuation_football_field.png", "Valuation (CORE)", "Valuation Football Field (SEK/share)", "Valuation Summary Tab"))

    # Verify every PNG via PIL and write chart_index.txt
    lines = [
        "SAAB AB (SAABb.ST / STO: SAAB-B.ST) — CHART INDEX (300 DPI PNGs)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 (SEK 643.10) | Rating: Sell | 12M Target: SEK 525.00 (-18.4%)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 95,
        f"Total Generated Charts: {len(catalog)} (including all 4 core priority charts: chart_03, chart_04, chart_28, chart_32)",
        "",
    ]
    for idx, (fn, sec, desc, src) in enumerate(catalog, 1):
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w, h = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fn} | Section: {sec} | {desc} | Source: {src} | {w}x{h}px ({kb:.0f} KB)")

    lines += [
        "",
        "Omitted Supplemental Catalog Charts (Per No-Fabrication Guardrail):",
        "- SaaS/Cohort charts (chart_19, chart_20): Not applicable — sovereign defense prime does not report SaaS ARR or customer cohorts.",
        "- Precedent M&A chart: Omitted — Investor AB 47.5% Wallenberg voting control & Swedish sovereign mandate preclude hostile M&A (0% target weight).",
        "- Street Target Price Distribution (chart_35): Omitted — individual sell-side broker target table not freely available via primary filings.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(catalog)} charts @ 300 DPI + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
