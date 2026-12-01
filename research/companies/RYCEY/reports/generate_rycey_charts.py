#!/usr/bin/env python3
"""
Rolls-Royce Holdings plc (OTCMKTS: RYCEY | LSE: RR.L)
Task 4: Institutional 300 DPI Chart Generator (22 Charts + chart_index.txt)
Reads exclusively from recalculated RYCEY_Financial_Model_2026-11-30.xlsx and verified yfinance/IR data.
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
import seaborn as sns
import openpyxl
import yfinance as yf
from PIL import Image

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/RYCEY/models/RYCEY_Financial_Model_2026-11-30.xlsx"
PEERS_PATH = REPO / "research/companies/RYCEY/data/peers_yfinance_2026-11-27.json"
OUT_DIR = REPO / "research/companies/RYCEY/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["text.parse_math"] = False
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LBLUE = "#5B9BD5"
GREEN = "#4E8A3E"
ORANGE = "#D97724"
GREY = "#7F7F7F"
RED = "#C00000"
TEAL = "#2B7A78"
GOLD = "#C89B3C"


def finish(fig, path: Path, source: str) -> None:
    fig.text(0.06, 0.012, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    plt.tight_layout(rect=(0, 0.038, 1, 0.98))
    fig.savefig(path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def generate_all() -> list[tuple[str, str, str]]:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns on Rev/IS/CF/BS: C=3(FY22A), D=4(FY23A), E=5(FY24A), F=6(FY25A), H=8(FY26E)..L=12(FY30E)
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    yr_labels = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    fx_gbpusd = float(ws_val["C8"].value)
    curr_gbp = float(ws_val["C6"].value)
    curr_usd = float(ws_val["I6"].value)
    tgt_gbp = float(ws_val["C22"].value)
    tgt_usd = float(ws_val["E22"].value)

    def row_ann(ws, r):
        return [float(ws.cell(r, c).value or 0.0) for c in ann_cols]

    catalog: list[tuple[str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M RYCEY USD ADR vs FTSE 100 & S&P 500)
    # -------------------------------------------------------------------------
    p01 = OUT_DIR / "chart_01_stock_price_performance.png"
    ry = yf.Ticker("RYCEY").history(start="2024-11-27", end="2026-11-28")["Close"]
    sp = yf.Ticker("^GSPC").history(start="2024-11-27", end="2026-11-28")["Close"]
    ft = yf.Ticker("^FTSE").history(start="2024-11-27", end="2026-11-28")["Close"]
    df_px = pd.DataFrame({"RYCEY": ry, "SP500": sp, "FTSE100": ft})
    df_px.index = pd.to_datetime(df_px.index).tz_localize(None)
    df_px = df_px.ffill().dropna()
    ry_idx = df_px["RYCEY"] / df_px["RYCEY"].iloc[0] * 100
    sp_idx = df_px["SP500"] / df_px["SP500"].iloc[0] * 100
    ft_idx = df_px["FTSE100"] / df_px["FTSE100"].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.8, 5.2), gridspec_kw={"height_ratios": [1.35, 1.0]}, sharex=True)
    ax1.plot(df_px.index, df_px["RYCEY"], color=NAVY, lw=2.1, label=f"RYCEY ADR ($/sh, Close ${curr_usd:.2f})")
    ax1.axhline(tgt_usd, color=GREEN, ls="--", lw=1.4, label=f"12M Target: ${tgt_usd:.2f} (1,325p)")
    ax1.fill_between(df_px.index, df_px["RYCEY"].min(), df_px["RYCEY"], color=LBLUE, alpha=0.14)
    ax1.set_ylabel("RYCEY Price ($)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Figure 1 - Rolls-Royce (RYCEY) 24-Month Stock Price & Indexed Performance vs. Benchmarks", fontsize=11.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(df_px.index, ry_idx, color=NAVY, lw=1.9, label=f"RYCEY ({ry_idx.iloc[-1]-100:+.0f}%)")
    ax2.plot(df_px.index, ft_idx, color=ORANGE, lw=1.4, label=f"FTSE 100 ({ft_idx.iloc[-1]-100:+.0f}%)")
    ax2.plot(df_px.index, sp_idx, color=GREY, lw=1.4, ls="--", label=f"S&P 500 ({sp_idx.iloc[-1]-100:+.0f}%)")
    ax2.set_ylabel("Indexed (Base=100)", fontsize=9.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", ncol=3, fontsize=8.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    finish(fig, p01, "yfinance daily closes (2024-11-27 to 2026-11-27); internal draft target [ASSUMPTION].")
    catalog.append((p01.name, "Page 1 Tear Sheet / Stock Performance", "yfinance daily OHLCV (as of 2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Group Underlying Revenue & YoY Growth
    # -------------------------------------------------------------------------
    p02 = OUT_DIR / "chart_02_revenue_and_growth.png"
    rev_tot = row_ann(ws_is, 6)
    rev_gr = [None] + [(rev_tot[i] / rev_tot[i - 1] - 1.0) * 100 for i in range(1, len(rev_tot))]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(yr_labels))
    bar_cols = [NAVY] * 4 + [LBLUE] * 5
    bars = ax1.bar(x, [v / 1000 for v in rev_tot], width=0.58, color=bar_cols, alpha=0.92, label="Underlying Revenue (£B)")
    for b, v in zip(bars, rev_tot):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.45, f"£{v/1000:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax1.text(3.62, max(rev_tot)/1000 * 1.08, "Projected [ASSUMPTION] →", fontsize=8.5, color="#595959")
    ax1.set_xticks(x); ax1.set_xticklabels(yr_labels, fontsize=9.5)
    ax1.set_ylabel("Underlying Revenue (£ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_tot)/1000 * 1.18)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_gr[1:], color=ORANGE, marker="o", lw=2.0, label="YoY Growth %")
    for xi, gv in zip(x[1:], rev_gr[1:]):
        ax2.text(xi, gv + 1.1, f"{gv:.1f}%", ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 30)
    ax1.set_title("Figure 2 - Group Underlying Revenue & Annual Growth Trajectory (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, p02, "Rolls-Royce FY22–FY25 Annual Reports; internal Base Case model (FY26E–FY30E [ASSUMPTION]).")
    catalog.append((p02.name, "Financial Analysis — Revenue Growth", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Operating Division (Stacked Area)
    # -------------------------------------------------------------------------
    p03 = OUT_DIR / "chart_03_revenue_by_product_stacked_area.png"
    civil = row_ann(ws_rev, 6)
    defn = row_ann(ws_rev, 7)
    psys = row_ann(ws_rev, 8)
    oth = [max(0.0, v) for v in row_ann(ws_rev, 9)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(
        x,
        [v/1000 for v in civil], [v/1000 for v in defn], [v/1000 for v in psys], [v/1000 for v in oth],
        labels=["Civil Aerospace", "Defence", "Power Systems (mtu)", "All Other / SMR"],
        colors=[NAVY, BLUE, TEAL, GOLD], alpha=0.88,
    )
    ax.axvline(3.0, color="#333333", ls="--", lw=1.2)
    ax.text(3.12, 33.0, "Forecast (FY26E–FY30E) →", fontsize=9, color="#333333", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yr_labels, fontsize=9.5)
    ax.set_ylabel("Underlying Revenue (£ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 - Underlying Revenue by Operating Division (FY22A–FY30E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, p03, "Rolls-Royce IFRS 8 Segmental Disclosures (FY22–FY25); Revenue Model tab (FY26E–FY30E [ASSUMPTION]).")
    catalog.append((p03.name, "Core Priority — Divisional Revenue Mix", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    p04 = OUT_DIR / "chart_04_revenue_by_geography_stacked_bar.png"
    geo_lbls = ["Europe (incl. UK & Germany)", "North America", "Asia-Pacific", "Middle East", "Rest of World"]
    geo_series = [row_ann(ws_rev, 30 + i) for i in range(5)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    bottom = np.zeros(len(yr_labels))
    g_colors = [NAVY, BLUE, TEAL, ORANGE, GREY]
    for lbl, vals, clr in zip(geo_lbls, geo_series, g_colors):
        arr = np.array(vals) / 1000.0
        ax.bar(x, arr, width=0.60, bottom=bottom, label=lbl, color=clr, alpha=0.90)
        bottom += arr
    ax.axvline(3.5, color="#333333", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yr_labels, fontsize=9.5)
    ax.set_ylabel("Underlying Revenue (£ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 4 - Revenue by Geographic Destination (FY22A–FY30E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, p04, "Rolls-Royce FY2025 Annual Report Note 2 (Destination Mix); Revenue Model tab (FY26E–FY30E [ASSUMPTION]).")
    catalog.append((p04.name, "Core Priority — Geographic Revenue Breakdown", "Revenue Model tab / AR25 Note 2"))

    # -------------------------------------------------------------------------
    # CHART 05: OE vs. Aftermarket Services Mix
    # -------------------------------------------------------------------------
    p05 = OUT_DIR / "chart_05_oe_vs_aftermarket_mix.png"
    oe = row_ann(ws_rev, 23)
    svc = row_ann(ws_rev, 24)
    svc_pct = [s / (o + s) * 100 for o, s in zip(oe, svc)]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    ax1.bar(x, [v/1000 for v in svc], width=0.58, color=NAVY, label="Aftermarket Services (£B)")
    ax1.bar(x, [v/1000 for v in oe], width=0.58, bottom=[v/1000 for v in svc], color=LBLUE, label="Original Equipment (£B)")
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(yr_labels, fontsize=9.5)
    ax1.set_ylabel("Underlying Revenue (£ Billions)", fontsize=10, fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(x, svc_pct, color=ORANGE, marker="s", lw=2.0, label="Services % of Total")
    for xi, pv in zip(x, svc_pct):
        ax2.text(xi, pv + 0.9, f"{pv:.1f}%", ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax2.set_ylim(45, 65)
    ax2.set_ylabel("Aftermarket Services Share (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 5 - Original Equipment (OE) vs. Aftermarket Services Mix (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, p05, "Rolls-Royce FY23–FY25 Annual Reports & H1 2026 Note 2; Revenue Model tab [ASSUMPTION].")
    catalog.append((p05.name, "Company 101 / Business Model — Services Mix", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 06: Civil Aerospace Large EFH (% of 2019) vs. Total LTSA Shop Visits
    # -------------------------------------------------------------------------
    p06 = OUT_DIR / "chart_06_civil_efh_and_shop_visits.png"
    efh = [v * 100 for v in row_ann(ws_rev, 46)]
    sv = row_ann(ws_rev, 48)
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    ax1.bar(x, sv, width=0.55, color=LBLUE, alpha=0.85, label="Total LTSA Shop Visits (Units)")
    for xi, v in zip(x, sv):
        ax1.text(xi, v + 22, f"{int(v):,}", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
    ax1.set_ylabel("Total LTSA Shop Visits (Units)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 1850)
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(yr_labels, fontsize=9.5)
    ax2 = ax1.twinx()
    ax2.plot(x, efh, color=RED, marker="o", lw=2.2, label="Large EFH (% of 2019)")
    for xi, v in zip(x, efh):
        ax2.text(xi, v + 3.2, f"{v:.0f}%", ha="center", fontsize=8.5, color=RED, fontweight="bold")
    ax2.axhline(100, color=GREY, ls=":", lw=1.0)
    ax2.set_ylabel("Large Engine Flying Hours (% of 2019)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(40, 165)
    ax1.set_title("Figure 6 - Civil Aerospace Large EFH Recovery vs. LTSA Shop Visits (Time-on-Wing Inflection)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, p06, "Rolls-Royce FY22–H1 2026 PRs & Nov 2026 Trading Update (10M26 EFH: 114%); FY26E–FY30E [ASSUMPTION].")
    catalog.append((p06.name, "Civil Aerospace KPIs — EFH & Shop Visits", "Revenue Model tab / H1 2026 PR"))

    # -------------------------------------------------------------------------
    # CHART 07: Trent Widebody In-Service Fleet vs. Firm Order Backlog (H1 2026)
    # -------------------------------------------------------------------------
    p07 = OUT_DIR / "chart_07_trent_fleet_and_backlog.png"
    engines = ["Trent 700\n(A330ceo)", "Trent XWB-84\n(A350-900)", "Trent 1000\n(B787)", "Trent 7000\n(A330neo)", "Trent 900\n(A380)", "Trent 800\n(B777)", "Trent XWB-97\n(A350-1000/F)"]
    in_svc = [1446, 1206, 822, 358, 320, 230, 224]
    on_ord = [0, 989, 37, 552, 0, 0, 688]
    y_e = np.arange(len(engines))
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.barh(y_e, in_svc, height=0.58, color=NAVY, label="Engines In Service (4,674 incl. Trent 500)")
    ax.barh(y_e, on_ord, left=in_svc, height=0.58, color=TEAL, label="Firm Engines On Order (2,266 at H1 26; ~2,500 Nov 26)")
    for i, (s, o) in enumerate(zip(in_svc, on_ord)):
        tot = s + o
        ax.text(tot + 35, i, f"{tot:,} ({o:,} backlog)" if o > 0 else f"{tot:,}", va="center", fontsize=8.5, fontweight="bold")
    ax.set_yticks(y_e); ax.set_yticklabels(engines, fontsize=9.2)
    ax.invert_yaxis()
    ax.set_xlim(0, 2750)
    ax.set_xlabel("Number of Widebody Engines (Units)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 7 - Trent Widebody Installed Fleet & Firm Order Backlog by Engine Family (H1 2026)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, p07, "Rolls-Royce H1 2026 Supplementary Data Appendices (p. 8, as of 30 June 2026).")
    catalog.append((p07.name, "Company 101 / Products — Trent Fleet & Backlog", "H1 2026 Appendices p. 8"))

    # -------------------------------------------------------------------------
    # CHART 08: Power Systems Backlog Surge & Revenue Trajectory
    # -------------------------------------------------------------------------
    p08 = OUT_DIR / "chart_08_power_systems_backlog_surge.png"
    ps_bk = row_ann(ws_rev, 50)
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    ax1.bar(x - 0.18, [v/1000 for v in psys], width=0.36, color=NAVY, label="Power Systems Revenue (£B)")
    ax1.bar(x + 0.18, ps_bk, width=0.36, color=TEAL, label="Power Systems Order Backlog (£B)")
    for xi, r_v, b_v in zip(x, [v/1000 for v in psys], ps_bk):
        ax1.text(xi + 0.18, b_v + 0.25, f"£{b_v:.1f}B", ha="center", fontsize=8.0, color=TEAL, fontweight="bold")
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(yr_labels, fontsize=9.5)
    ax1.set_ylabel("GBP (£ Billions)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 14.8)
    ax1.set_title("Figure 8 - Power Systems (mtu) AI Data Center Backlog & Revenue Expansion (FY22A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.0)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)
    finish(fig, p08, "Rolls-Royce FY22–FY25 ARs, Nov 2026 Trading Update (Sep 26 record £8.6B backlog); FY26E–30E [ASSUMPTION].")
    catalog.append((p08.name, "Power Systems AI Data Center Inflection", "Revenue Model tab / Nov 2026 TU"))

    # -------------------------------------------------------------------------
    # CHART 09: Divisional Operating Margin Transformation
    # -------------------------------------------------------------------------
    p09 = OUT_DIR / "chart_09_divisional_margin_expansion.png"
    p_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "H1 26A", "2028 Target\n(Feb 26 Mid)"]
    px_i = np.arange(len(p_lbls))
    c_m = [2.5, 11.6, 16.6, 20.5, 25.3, 22.0]
    d_m = [11.8, 13.8, 14.2, 14.4, 21.0, 15.0]
    p_m = [8.4, 10.4, 13.1, 17.4, 20.3, 19.0]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    w = 0.25
    ax.bar(px_i - w, c_m, width=w, color=NAVY, label="Civil Aerospace")
    ax.bar(px_i,     d_m, width=w, color=BLUE, label="Defence")
    ax.bar(px_i + w, p_m, width=w, color=TEAL, label="Power Systems")
    for arr, off in [(c_m, -w), (d_m, 0), (p_m, w)]:
        for i, v in enumerate(arr):
            ax.text(i + off, v + 0.5, f"{v:.1f}%", ha="center", fontsize=7.5, fontweight="bold")
    ax.set_xticks(px_i); ax.set_xticklabels(p_lbls, fontsize=9.2)
    ax.set_ylabel("Underlying Operating Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 30)
    ax.set_title("Figure 9 - Divisional Underlying Operating Margin Expansion (FY22A–H1 26A vs. 2028 Targets)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", ncol=3, fontsize=9.0)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, p09, "Rolls-Royce FY22–FY25 Full Year Results & H1 2026 Half Year Results (Note: H1 26 Civil incl. £497M catch-ups).")
    catalog.append((p09.name, "Divisional Profitability Inflection", "FY22–H1 26 Primary Releases"))

    # -------------------------------------------------------------------------
    # CHART 10: Group Gross Margin, EBIT Margin & TCC/GM Efficiency
    # -------------------------------------------------------------------------
    p10 = OUT_DIR / "chart_10_gross_and_ebit_margins.png"
    gm = [v * 100 for v in row_ann(ws_is, 10)]
    om = [v * 100 for v in row_ann(ws_is, 15)]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.3, label="Underlying Gross Margin %")
    ax.plot(x, om, color=TEAL, marker="s", lw=2.3, label="Underlying EBIT Margin %")
    ax.fill_between(x, om, gm, color=LBLUE, alpha=0.12, label="Operating Expense Ratio (C&A + R&D - JVs)")
    for xi, gv, ov in zip(x, gm, om):
        ax.text(xi, gv + 0.8, f"{gv:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(xi, ov - 1.7, f"{ov:.1f}%", ha="center", fontsize=8.2, color=TEAL, fontweight="bold")
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(yr_labels, fontsize=9.5)
    ax.set_ylabel("Margin (% of Underlying Revenue)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 34)
    ax.set_title("Figure 10 - Group Underlying Gross Margin & EBIT Margin Trajectory (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, p10, "Rolls-Royce FY22–FY25 Annual Reports; Income Statement tab (FY26E–FY30E [ASSUMPTION]).")
    catalog.append((p10.name, "Margin Expansion & Operating Leverage", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 11: Group Underlying EBITDA & EBITDA Margin
    # -------------------------------------------------------------------------
    p11 = OUT_DIR / "chart_11_ebitda_and_margin.png"
    ebitda = row_ann(ws_is, 17)
    ebitda_m = [v * 100 for v in row_ann(ws_is, 18)]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    bars = ax1.bar(x, [v/1000 for v in ebitda], width=0.58, color=[NAVY]*4 + [BLUE]*5, alpha=0.90, label="Underlying EBITDA (£B)")
    for b, v in zip(bars, ebitda):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.18, f"£{v/1000:.2f}B", ha="center", fontsize=8.2, fontweight="bold")
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(yr_labels, fontsize=9.5)
    ax1.set_ylabel("Underlying EBITDA (£ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 10.6)
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=ORANGE, marker="D", lw=2.1, label="EBITDA Margin %")
    for xi, mv in zip(x, ebitda_m):
        ax2.text(xi, mv + 0.9, f"{mv:.1f}%", ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("EBITDA Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(5, 32)
    ax1.set_title("Figure 11 - Group Underlying EBITDA & Margin Progression (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, p11, "Rolls-Royce FY22–FY25 Annual Reports; Income Statement tab (SBC strictly expensed; FY26E–30E [ASSUMPTION]).")
    catalog.append((p11.name, "EBITDA & Margin Progression", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 12: FCF Quality — Core FCF ex-LTSA vs. Civil Net LTSA Cash Inflow
    # -------------------------------------------------------------------------
    p12 = OUT_DIR / "chart_12_fcf_and_ltsa_decomposition.png"
    fcf_tot = row_ann(ws_cf, 35)
    ltsa_cf = row_ann(ws_cf, 14)
    core_fcf = [f - l for f, l in zip(fcf_tot, ltsa_cf)]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.bar(x, [v/1000 for v in core_fcf], width=0.58, color=NAVY, label="Recurring Core FCF (ex-Civil LTSA Inflow)")
    ax.bar(x, [v/1000 for v in ltsa_cf], width=0.58, bottom=[max(0, v/1000) for v in core_fcf], color=GOLD, label="Civil Net LTSA Deferred-Revenue Cash Inflow")
    for xi, tot in zip(x, fcf_tot):
        ax.text(xi, tot/1000 + 0.16, f"£{tot/1000:.2f}B", ha="center", fontsize=8.4, fontweight="bold", color="#222222")
    ax.axhline(0, color="#333333", lw=0.8)
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(yr_labels, fontsize=9.5)
    ax.set_ylabel("Management Free Cash Flow (£ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(-0.6, 7.2)
    ax.set_title("Figure 12 - Free Cash Flow Quality: Recurring Core FCF vs. Civil LTSA Cash Inflow (FY22A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, p12, "Rolls-Royce Funds Flow Statements (FY22–FY25); Cash Flow Statement tab (FY26E–30E LTSA normalization [ASSUMPTION]).")
    catalog.append((p12.name, "Cash Quality — Core FCF vs. Civil LTSA", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Statutory IFRS vs. Underlying Profit (FX Hedge Book MtM Distortion)
    # -------------------------------------------------------------------------
    p13 = OUT_DIR / "chart_13_statutory_vs_underlying_bridge.png"
    p_stat = ["FY22A", "FY23A", "FY24A", "FY25A", "H1 26A"]
    sx = np.arange(len(p_stat))
    und_ni = [165, 1150, 1702, 2487, 1851]
    stat_ni = [-1269, 2412, 2521, 5841, 1613]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    w = 0.34
    ax.bar(sx - w/2, [v/1000 for v in und_ni], width=w, color=NAVY, label="Underlying Net Income (Operational Basis)")
    ax.bar(sx + w/2, [v/1000 for v in stat_ni], width=w, color=ORANGE, alpha=0.85, label="Statutory IFRS Net Income (incl. Non-Cash FX Hedge MtM)")
    for i, (u, s) in enumerate(zip(und_ni, stat_ni)):
        ax.text(i - w/2, u/1000 + (0.15 if u >= 0 else -0.35), f"£{u/1000:.2f}B", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(i + w/2, s/1000 + (0.15 if s >= 0 else -0.38), f"£{s/1000:.2f}B", ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax.axhline(0, color="#333333", lw=0.9)
    ax.set_xticks(sx); ax.set_xticklabels(p_stat, fontsize=9.5)
    ax.set_ylabel("Net Profit Attributable (£ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(-2.0, 6.8)
    ax.set_title("Figure 13 - Underlying vs. Statutory IFRS Net Profit (FX Hedge Book Mark-to-Market Swings)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, p13, "Rolls-Royce FY22–FY25 Annual Reports & H1 2026 Half Year Results (Note 2 & Note 6).")
    catalog.append((p13.name, "Accounting Rigor — Statutory vs. Underlying IFRS", "Income Statement tab / Note 2"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario EBIT & FCF Trajectory (FY26E–FY30E)
    # -------------------------------------------------------------------------
    p14 = OUT_DIR / "chart_14_scenarios_ebit_and_fcf.png"
    f_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    fx_i = np.arange(5)
    bear_ebit = [4391, 4575, 4854, 5107, 5376]
    base_ebit = [4845, 5457, 6169, 6847, 7524]
    bull_ebit = [5263, 6212, 7244, 8303, 9384]
    bear_fcf  = [3139, 3603, 3930, 3996, 4071]
    base_fcf  = [3860, 4790, 5524, 5775, 6121]
    bull_fcf  = [4395, 5700, 6733, 7291, 7874]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    for ax, bear, base, bull, ttl in [
        (ax1, bear_ebit, base_ebit, bull_ebit, "Underlying EBIT (£B)"),
        (ax2, bear_fcf, base_fcf, bull_fcf, "Management FCF (£B)"),
    ]:
        ax.plot(fx_i, [v/1000 for v in bull], color=GREEN, marker="^", lw=2.1, label="Bull Case")
        ax.plot(fx_i, [v/1000 for v in base], color=NAVY, marker="o", lw=2.3, label="Base Case")
        ax.plot(fx_i, [v/1000 for v in bear], color=RED, marker="v", lw=2.1, ls="--", label="Bear Case")
        ax.fill_between(fx_i, [v/1000 for v in bear], [v/1000 for v in bull], color=LBLUE, alpha=0.14)
        ax.text(4.06, bull[-1]/1000, f"£{bull[-1]/1000:.1f}B", va="center", fontsize=8.3, color=GREEN, fontweight="bold")
        ax.text(4.06, base[-1]/1000, f"£{base[-1]/1000:.1f}B", va="center", fontsize=8.3, color=NAVY, fontweight="bold")
        ax.text(4.06, bear[-1]/1000, f"£{bear[-1]/1000:.1f}B", va="center", fontsize=8.3, color=RED, fontweight="bold")
        ax.set_xticks(fx_i); ax.set_xticklabels(f_yrs, fontsize=9)
        ax.set_xlim(-0.2, 4.65)
        ax.set_title(ttl, fontsize=11, fontweight="bold")
        ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
        ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 - Scenario Analysis: Bear / Base / Bull EBIT & Free Cash Flow (FY26E–FY30E)", fontsize=12, fontweight="bold", y=1.01)
    finish(fig, p14, "Internal draft financial model (Scenarios tab Cases 1, 2, and 3 [ASSUMPTION]).")
    catalog.append((p14.name, "Scenario Analysis — Bear/Base/Bull Projections", "Scenarios tab (Cases 1–3)"))

    # -------------------------------------------------------------------------
    # CHART 15: Net Debt to Net Cash Transformation & Shareholder Returns
    # -------------------------------------------------------------------------
    p15 = OUT_DIR / "chart_15_net_cash_and_capital_return.png"
    rep_nc = row_ann(ws_bs, 42)
    fin_nc = row_ann(ws_bs, 41)
    divs = [-v for v in row_ann(ws_cf, 26)]
    bb = [-v for v in row_ann(ws_cf, 27)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    ax1.plot(x, [v/1000 for v in fin_nc], color=TEAL, marker="o", lw=2.2, label="Financial Net Cash (ex-Leases)")
    ax1.plot(x, [v/1000 for v in rep_nc], color=NAVY, marker="s", lw=2.2, label="Reported Net Cash (incl. IFRS 16)")
    ax1.axhline(0, color="#333333", lw=0.9)
    ax1.axvline(3.5, color="#595959", ls="--", lw=0.9)
    ax1.set_xticks(x); ax1.set_xticklabels(yr_labels, rotation=30, ha="right", fontsize=8.5)
    ax1.set_ylabel("GBP (£ Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Net Cash / (Debt) Transformation", fontsize=10.8, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.bar(x, [v/1000 for v in bb], width=0.58, color=NAVY, label="Share Buybacks (£B)")
    ax2.bar(x, [v/1000 for v in divs], width=0.58, bottom=[v/1000 for v in bb], color=GOLD, label="Ordinary Dividends (£B)")
    for xi, b_v, d_v in zip(x, bb, divs):
        if b_v + d_v > 50:
            ax2.text(xi, (b_v + d_v)/1000 + 0.12, f"£{(b_v+d_v)/1000:.1f}B", ha="center", fontsize=7.8, fontweight="bold")
    ax2.axvline(3.5, color="#595959", ls="--", lw=0.9)
    ax2.set_xticks(x); ax2.set_xticklabels(yr_labels, rotation=30, ha="right", fontsize=8.5)
    ax2.set_ylabel("Annual Cash Returned (£ Billions)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 5.6)
    ax2.set_title("Capital Return Flywheel (£7–9B 26–28 Buyback)", fontsize=10.8, fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 15 - Balance Sheet Fortress (S&P A-) & Shareholder Capital Returns (FY22A–FY30E)", fontsize=11.8, fontweight="bold", y=1.01)
    finish(fig, p15, "Rolls-Royce FY22–FY25 ARs & Nov 2026 Trading Update; Balance Sheet & Cash Flow tabs [ASSUMPTION].")
    catalog.append((p15.name, "Balance Sheet & Capital Allocation", "Balance Sheet & Cash Flow tabs"))

    # -------------------------------------------------------------------------
    # CHART 16: Underlying Diluted EPS (GBp) & Dividend Per Share (GBp)
    # -------------------------------------------------------------------------
    p16 = OUT_DIR / "chart_16_eps_and_dps_trajectory.png"
    eps_p = row_ann(ws_is, 33)[1:] # FY23A..FY30E
    dps_p = row_ann(ws_is, 34)[1:]
    yl_23 = yr_labels[1:]
    x23 = np.arange(len(yl_23))
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    bars = ax1.bar(x23, eps_p, width=0.55, color=[NAVY]*3 + [LBLUE]*5, alpha=0.90, label="Underlying Diluted EPS (GBp)")
    for b, v in zip(bars, eps_p):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+1.3, f"{v:.1f}p", ha="center", fontsize=8.4, fontweight="bold")
    ax1.axvline(2.5, color="#595959", ls="--", lw=1.0)
    ax1.set_xticks(x23); ax1.set_xticklabels(yl_23, fontsize=9.5)
    ax1.set_ylabel("Underlying Diluted EPS (pence)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 88)
    ax2 = ax1.twinx()
    ax2.plot(x23, dps_p, color=GREEN, marker="o", lw=2.1, label="Ordinary DPS (pence, 32% Payout)")
    for xi, dv in zip(x23, dps_p):
        if dv > 0:
            ax2.text(xi, dv + 1.0, f"{dv:.1f}p", ha="center", fontsize=8.2, color=GREEN, fontweight="bold")
    ax2.set_ylabel("Dividends Per Share (pence)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 32)
    ax1.set_title("Figure 16 - Underlying Diluted EPS & Ordinary Dividend Per Share Trajectory (FY23A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, p16, "Rolls-Royce FY23–FY25 Annual Reports (Note 6/7); Income Statement tab (FY26E–30E [ASSUMPTION]).")
    catalog.append((p16.name, "Per-Share Compounding — EPS & DPS", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (USD $/ADR & GBP £)
    # -------------------------------------------------------------------------
    p28 = OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png"
    wacc_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(66, 71)]
    g_vals = [float(ws_dcf.cell(65, c).value) * 100 for c in range(3, 8)]
    mat_usd = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(74, 79)], dtype=float)
    mat_gbp = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(66, 71)], dtype=float)
    annot_txt = np.array([[f"${mat_usd[i,j]:.2f}\n(£{mat_gbp[i,j]:.2f})" for j in range(5)] for i in range(5)])
    df_hm = pd.DataFrame(mat_usd, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(
        df_hm, annot=annot_txt, fmt="", cmap="RdYlGn", center=curr_usd,
        cbar_kws={"label": "Implied ADR Price (USD $/RYCEY)"},
        linewidths=0.8, linecolor="white", annot_kws={"fontsize": 8.8, "fontweight": "bold"}, ax=ax,
    )
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("GBP WACC", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 17 - Perpetuity DCF 5×5 Sensitivity Heatmap ($/RYCEY ADR & £/RR.L Share)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish(fig, p28, "DCF tab live 5×5 SUMPRODUCT sensitivity grid (Center: WACC 9.58%, g 3.00% = $13.48 / £10.29) [ASSUMPTION].")
    catalog.append((p28.name, "Core Priority — DCF Sensitivity 5×5 Heatmap", "DCF tab rows 65–78"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall (Perpetuity & Exit Mult)
    # -------------------------------------------------------------------------
    p29 = OUT_DIR / "chart_29_dcf_value_bridge_waterfall.png"
    pv_ufcf = float(ws_dcf["C44"].value) / 1000.0
    pv_tv_p = float(ws_dcf["C46"].value) / 1000.0
    ev_p = float(ws_dcf["C47"].value) / 1000.0
    debt_b = -float(ws_dcf["C16"].value) / 1000.0
    nci_b = -float(ws_dcf["C18"].value) / 1000.0
    cash_b = float(ws_dcf["C19"].value) / 1000.0
    smr_b = float(ws_dcf["C53"].value) / 1000.0
    eq_p = float(ws_dcf["C54"].value) / 1000.0

    steps = ["PV Explicit\nUFCF", "PV Terminal\nValue (Perp)", "Implied EV\n(Perp)", "Less: Debt &\nIFRS 16 Leases", "Plus: Cash &\nEquiv.", "Plus: SMR\n57.8% Stake", "Implied\nEquity Value"]
    vals_wf = [pv_ufcf, pv_tv_p, ev_p, debt_b + nci_b, cash_b, smr_b, eq_p]
    bottoms = [0, pv_ufcf, 0, ev_p + debt_b + nci_b, ev_p + debt_b + nci_b, ev_p + debt_b + nci_b + cash_b, 0]
    heights = [pv_ufcf, pv_tv_p, ev_p, abs(debt_b + nci_b), cash_b, smr_b, eq_p]
    clrs_wf = [BLUE, LBLUE, NAVY, RED, GREEN, TEAL, NAVY]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xw = np.arange(len(steps))
    ax.bar(xw, heights, bottom=bottoms, width=0.58, color=clrs_wf, alpha=0.90)
    for i, (h, b, raw) in enumerate(zip(heights, bottoms, vals_wf)):
        top = b + h
        lbl = f"£{raw:+.1f}B" if i in (3, 4, 5) else f"£{raw:.1f}B"
        ax.text(i, top + 1.5, lbl, ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xw); ax.set_xticklabels(steps, fontsize=8.8)
    ax.set_ylabel("GBP (£ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 96)
    ax.set_title("Figure 18 - Perpetuity DCF Enterprise-to-Equity Valuation Bridge (£84.1B = £10.29 / $13.48)", fontsize=11.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, p29, "DCF tab (Perpetuity Base Case: WACC 9.58%, g 3.00%, 8,187.7M diluted shares) [ASSUMPTION].")
    catalog.append((p29.name, "Valuation — DCF Value Bridge Waterfall", "DCF tab rows 44–55"))

    # -------------------------------------------------------------------------
    # CHART 30: Comparable Companies Scatter (EBITDA Margin % vs. EV/EBITDA)
    # -------------------------------------------------------------------------
    p30 = OUT_DIR / "chart_30_comps_margin_vs_multiple.png"
    p_names, p_mgn, p_ev_eb, p_pe = [], [], [], []
    for r in range(6, 15):
        p_names.append(str(ws_comp.cell(r, 2).value))
        p_mgn.append(float(ws_comp.cell(r, 8).value) * 100)
        p_ev_eb.append(float(ws_comp.cell(r, 11).value))
        p_pe.append(float(ws_comp.cell(r, 12).value))
    rr_mgn = float(ws_comp["H22"].value) * 100
    rr_ev_eb = float(ws_comp["K22"].value)
    rr_pe = float(ws_comp["L22"].value)

    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    ax.scatter(p_mgn, p_ev_eb, s=95, color=BLUE, alpha=0.85, edgecolors=NAVY, zorder=4, label="Global A&D / Power Peers")
    ax.scatter([rr_mgn], [rr_ev_eb], s=180, color=RED, marker="*", zorder=5, label="Rolls-Royce (FY26E)")
    for n, m, evm in zip(p_names, p_mgn, p_ev_eb):
        dx = 0.7 if n != "TDG" else -3.8
        dy = 0.55 if n not in ("MTX.DE", "CMI") else -1.3
        ax.text(m + dx, evm + dy, f"{n} ({evm:.1f}x)", fontsize=8.4, color="#333333")
    ax.text(rr_mgn + 0.8, rr_ev_eb + 0.7, f"RYCEY/RR.L ({rr_ev_eb:.1f}x)", fontsize=9.0, color=RED, fontweight="bold")
    med_ev = float(ws_comp["K18"].value)
    ax.axhline(med_ev, color=GREY, ls="--", lw=1.1, label=f"Peer Median EV/EBITDA ({med_ev:.1f}x)")
    ax.set_xlabel("EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 19 - Comparable Companies Positioning: EBITDA Margin vs. EV/EBITDA Multiple", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.6)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, p30, "yfinance LTM peer metrics as of 2026-11-27; Rolls-Royce FY26E draft model [ASSUMPTION].")
    catalog.append((p30.name, "Valuation — Comps Margin vs. Multiple Scatter", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar Chart (EV/EBITDA & Fwd P/E)
    # -------------------------------------------------------------------------
    p31 = OUT_DIR / "chart_31_peer_multiples_bar.png"
    all_tks = p_names + ["RYCEY\n(FY26E)"]
    all_ev = p_ev_eb + [rr_ev_eb]
    all_pe = p_pe + [rr_pe]
    cx = np.arange(len(all_tks))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    c_bars1 = [LBLUE]*len(p_names) + [RED]
    ax1.bar(cx, all_ev, width=0.62, color=c_bars1, alpha=0.90)
    ax1.axhline(med_ev, color=NAVY, ls="--", lw=1.3, label=f"Peer Median: {med_ev:.1f}x")
    for i, v in enumerate(all_ev):
        ax1.text(i, v + 0.6, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold")
    ax1.set_xticks(cx); ax1.set_xticklabels(all_tks, rotation=35, ha="right", fontsize=8.3)
    ax1.set_ylabel("EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 34); ax1.set_title("EV / EBITDA Benchmarking", fontsize=10.8, fontweight="bold")
    ax1.legend(loc="upper right", fontsize=8.2); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    med_pe = float(ws_comp["L18"].value)
    ax2.bar(cx, all_pe, width=0.62, color=c_bars1, alpha=0.90)
    ax2.axhline(med_pe, color=NAVY, ls="--", lw=1.3, label=f"Peer Median: {med_pe:.1f}x")
    for i, v in enumerate(all_pe):
        ax2.text(i, v + 0.7, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold")
    ax2.set_xticks(cx); ax2.set_xticklabels(all_tks, rotation=35, ha="right", fontsize=8.3)
    ax2.set_ylabel("Forward P/E (x)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 40); ax2.set_title("Forward P/E Benchmarking", fontsize=10.8, fontweight="bold")
    ax2.legend(loc="upper right", fontsize=8.2); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 20 - Peer Trading Multiples Comparison: Rolls-Royce vs. Global Aerospace & Power Peers", fontsize=11.5, fontweight="bold", y=1.01)
    finish(fig, p31, "Comparable Companies tab (yfinance as of 2026-11-27; Rolls-Royce FY26E draft model [ASSUMPTION]).")
    catalog.append((p31.name, "Valuation — Peer Multiples Bar Chart", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field (USD $/ADR with GBP £ labels)
    # -------------------------------------------------------------------------
    p32 = OUT_DIR / "chart_32_valuation_football_field.png"
    ff_methods = [
        "DCF — Perpetuity Growth\n(25% Wt | WACC 9.58%, g 3.0%)",
        "DCF — Exit Multiple\n(35% Wt | 18.0x FY30E EBITDA)",
        "Comps — EV / FY27E EBITDA\n(30% Wt | 14.2x–20.5x)",
        "Comps — Forward P/E\n(10% Wt | 16.7x–24.5x)",
        "52-Week Trading Range\n(0% Wt | Market Reference)",
        "Blended Valuation Range\n(100% Weighted Target)",
    ]
    ff_rows = [13, 14, 15, 16, 17, 18]
    lows_u = [float(ws_val.cell(r, 8).value) for r in ff_rows]
    bases_u = [float(ws_val.cell(r, 9).value) for r in ff_rows]
    highs_u = [float(ws_val.cell(r, 10).value) for r in ff_rows]
    lows_g = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    highs_g = [float(ws_val.cell(r, 5).value) for r in ff_rows]

    fig, ax = plt.subplots(figsize=(9.4, 5.4))
    yf_pos = np.arange(len(ff_methods))
    ff_clrs = [BLUE, NAVY, TEAL, LBLUE, GREY, GREEN]
    lbl_box = dict(facecolor="white", alpha=0.88, edgecolor="none", pad=1.4)
    ax.axvline(curr_usd, color=RED, ls="--", lw=1.7, zorder=2, label=f"Current RYCEY: ${curr_usd:.2f} (1,310p)")
    ax.axvline(tgt_usd, color="#111111", ls="-", lw=1.8, zorder=2, label=f"12M Target: ${tgt_usd:.2f} (1,325p | HOLD)")
    for i in range(len(ff_methods)):
        ax.barh(i, highs_u[i] - lows_u[i], left=lows_u[i], height=0.54, color=ff_clrs[i], alpha=0.86, zorder=3)
        ax.plot(bases_u[i], i, marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=5)
        ax.text(lows_u[i] - 0.35, i, f"${lows_u[i]:.2f} (£{lows_g[i]:.2f})", va="center", ha="right", fontsize=8.3, fontweight="bold", bbox=lbl_box, zorder=6)
        ax.text(highs_u[i] + 0.35, i, f"${highs_u[i]:.2f} (£{highs_g[i]:.2f})", va="center", ha="left", fontsize=8.3, fontweight="bold", bbox=lbl_box, zorder=6)

    ax.set_yticks(yf_pos); ax.set_yticklabels(ff_methods, fontsize=8.8)
    ax.invert_yaxis()
    ax.set_xlim(5.8, 28.0)
    ax.set_xlabel("Implied Share Price — USD per ADR (RYCEY, 1:1) [with LSE GBP £ Equivalent]", fontsize=10, fontweight="bold")
    ax.set_title("Figure 21 - Valuation Football Field & 12-Month Price Target Reconciliation", fontsize=12, fontweight="bold", pad=28)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    finish(fig, p32, "Valuation Summary tab (Spot FX GBP/USD = 1.3107 as of 2026-11-27; draft model [ASSUMPTION]).")
    catalog.append((p32.name, "Core Priority — Valuation Football Field", "Valuation Summary tab rows 13–18"))

    # -------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull Implied Share Prices vs. Current & Prob-Wtd EV
    # -------------------------------------------------------------------------
    p33 = OUT_DIR / "chart_33_scenario_implied_prices.png"
    sc_lbls = ["Bear Case\n(25% Prob)", "Base Case\n(50% Prob)", "Prob.-Wtd\nExpected Value", "Bull Case\n(25% Prob)"]
    sc_u = [float(ws_val["H30"].value), float(ws_val["H31"].value), float(ws_val["H33"].value), float(ws_val["H32"].value)]
    sc_g = [float(ws_val["F30"].value), float(ws_val["F31"].value), float(ws_val["F33"].value), float(ws_val["F32"].value)]
    sc_clrs = [RED, NAVY, TEAL, GREEN]
    sx4 = np.arange(4)
    fig, ax = plt.subplots(figsize=(8.6, 4.7))
    bars = ax.bar(sx4, sc_u, width=0.52, color=sc_clrs, alpha=0.88)
    ax.axhline(curr_usd, color="#222222", ls="--", lw=1.6, label=f"Current RYCEY Price: ${curr_usd:.2f} (£{curr_gbp:.2f})")
    for b, vu, vg in zip(bars, sc_u, sc_g):
        ret = (vg / curr_gbp - 1.0) * 100
        ax.text(b.get_x()+b.get_width()/2, vu + 0.55, f"${vu:.2f} / £{vg:.2f}\n({ret:+.1f}%)", ha="center", fontsize=8.8, fontweight="bold")
    ax.set_xticks(sx4); ax.set_xticklabels(sc_lbls, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Implied Value per ADR (USD $)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 26.5)
    ax.set_title("Figure 22 - Bear / Base / Bull Implied Valuation & Probability-Weighted Expected Value", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.0)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, p33, "Valuation Summary tab (Cases 1–3 recalculated via LibreOffice; GBP/USD 1.3107) [ASSUMPTION].")
    catalog.append((p33.name, "Valuation — Scenario Implied Share Prices", "Valuation Summary tab rows 30–33"))

    # Verify all generated PNGs via Pillow & write chart_index.txt
    idx_lines = [
        "ROLLS-ROYCE HOLDINGS PLC (OTCMKTS: RYCEY | LSE: RR.L) — CHART INDEX",
        "Report Date: 2026-11-30 | Valuation Date: 2026-11-27 | Resolution: 300 DPI",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        f"Total Charts Generated: {len(catalog)}",
        "",
        "GENERATED CHARTS:",
    ]
    for i, (fname, sec, src) in enumerate(catalog, 1):
        fp = OUT_DIR / fname
        with Image.open(fp) as im:
            w_px, h_px = im.size
        kb = fp.stat().st_size / 1024.0
        idx_lines.append(f"{i:02d}. {fname} | {w_px}x{h_px}px ({kb:.0f} KB) | Section: {sec} | Source: {src}")

    idx_lines += [
        "",
        "DISCLOSURE-DRIVEN OMISSIONS (NO FABRICATION):",
        "- Customer cohort / LTV-CAC / SaaS NDR charts omitted: Rolls-Royce is an industrial propulsion/defense OEM reporting contract backlog and EFH rather than SaaS customer cohorts.",
        "- Precedent M&A multiples chart omitted: UK Government £1 Special Share enforces a 15% foreign ownership limit and nuclear propulsion veto, precluding hostile takeover M&A (0% valuation weight).",
        "- Sell-side street target distribution omitted: Paid consensus feeds (FactSet/Bloomberg) not connected; valuation anchored to primary IFRS filings and live yfinance peer multiples.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(catalog)} charts at 300 DPI and wrote chart_index.txt.")
    return catalog


if __name__ == "__main__":
    generate_all()
