#!/usr/bin/env python3
"""Generate 23 institutional-grade 300 DPI PNG charts + chart_index.txt for Coupang, Inc. (NYSE: CPNG).

Reads reconciled cached values directly from CPNG_Financial_Model_2026-11-30.xlsx (data_only=True)
and verified CSV/JSON market feeds under research/companies/CPNG/data/.
"""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/CPNG/data"
MODEL_PATH = REPO_ROOT / "research/companies/CPNG/models/CPNG_Financial_Model_2026-11-30.xlsx"
OUT_DIR = REPO_ROOT / "research/companies/CPNG/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"


def save_fig(fig, filename: str, source: str) -> Path:
    fig.text(0.06, 0.012, f"Source: {source}", fontsize=8, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def clean_ax(ax) -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", linestyle="--", alpha=0.35)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual series excluding LTM col (cols: 2=22A, 3=23A, 4=24A, 5=25A, 7=26E, 8=27E, 9=28E, 10=29E, 11=30E, 12=31E)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
    ann_lbls = [ws_is.cell(5, c).value for c in ann_cols]  # FY2022A..FY2025A, FY2026E..FY2031E
    last_act_idx = 3  # FY2025A

    def get_series(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    pc_rev = get_series(ws_rev, 6)
    do_rev = get_series(ws_rev, 9)
    tot_rev = get_series(ws_is, 8)
    rev_gr = [None] + [float(ws_is.cell(9, c).value or 0.0) * 100 for c in ann_cols[1:]]
    kr_rev = get_series(ws_rev, 27)
    intl_rev = get_series(ws_rev, 28)
    gp = get_series(ws_is, 11)
    gm_pct = [x * 100 for x in get_series(ws_is, 12)]
    ebit = get_series(ws_is, 16)
    ebit_pct = [x * 100 for x in get_series(ws_is, 17)]
    gaap_ebitda = get_series(ws_is, 36)
    gaap_ebitda_pct = [x * 100 for x in get_series(ws_is, 37)]
    adj_ebitda = get_series(ws_is, 40)
    adj_ebitda_pct = [x * 100 for x in get_series(ws_is, 41)]
    pc_aeb = get_series(ws_is, 42)
    do_aeb = get_series(ws_is, 43)
    cfo = get_series(ws_cf, 13)
    capex = [-x for x in get_series(ws_cf, 17)]
    fcf = get_series(ws_cf, 31)
    dso = get_series(ws_bs, 42)
    dio = get_series(ws_bs, 43)
    dpo = get_series(ws_bs, 44)
    ccc = get_series(ws_bs, 45)
    cash_unres = get_series(ws_bs, 6)
    gross_debt = get_series(ws_bs, 47)
    net_cash = [-x for x in get_series(ws_bs, 48)]

    cur_px = float(ws_val["B7"].value)      # 16.33
    tgt_px = float(ws_val["B9"].value)      # 20.50

    index_entries: list[tuple[str, str, str, str]] = []

    # ── CHART 01: Stock Price Performance (24M CPNG vs S&P 500 Rebased) ──────
    df_c = pd.read_csv(DATA_DIR / "hist_CPNG.csv", parse_dates=["Date"])
    df_s = pd.read_csv(DATA_DIR / "hist_GSPC.csv", parse_dates=["Date"])
    df_c["Date"] = pd.to_datetime(df_c["Date"], utc=True).dt.tz_localize(None)
    df_s["Date"] = pd.to_datetime(df_s["Date"], utc=True).dt.tz_localize(None)
    df_c = df_c[df_c["Date"] <= "2026-11-27"].sort_values("Date")
    df_s = df_s[df_s["Date"] <= "2026-11-27"].sort_values("Date")
    m = pd.merge(df_c[["Date", "Close"]], df_s[["Date", "Close"]], on="Date", suffixes=("_cpng", "_spx"))
    m["spx_rebased"] = m["Close_spx"] / m["Close_spx"].iloc[0] * m["Close_cpng"].iloc[0]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(m["Date"], m["Close_cpng"], color=NAVY, lw=2.2, label=f"CPNG (Close: ${cur_px:.2f})")
    ax.plot(m["Date"], m["spx_rebased"], color=GREY, lw=1.4, ls="--", label="S&P 500 (Rebased to CPNG)")
    ax.axhline(tgt_px, color=GREEN, lw=1.5, ls=":", label=f"12M Target Price: ${tgt_px:.2f} (+25.5%)")
    # Annotate key 2025-2026 shock events
    events = [
        ("2025-11-28", "52W High $28.44\n(Nov '25 Incident)", (-55, 8)),
        ("2026-06-11", "PIPC $410M\nFines", (-55, -36)),
        ("2026-07-20", "Incheon FC\nFire ($248M)", (-25, 24)),
    ]
    for dt_str, txt, offset in events:
        sub = m[m["Date"] >= dt_str]
        if len(sub):
            dt_pt = sub["Date"].iloc[0]
            px_pt = sub["Close_cpng"].iloc[0]
            ax.scatter([dt_pt], [px_pt], color=RED, s=28, zorder=5)
            ax.annotate(txt, xy=(dt_pt, px_pt), xytext=offset, textcoords="offset points",
                        fontsize=7.8, color=RED, fontweight="bold",
                        arrowprops=dict(arrowstyle="->", color=RED, lw=0.8))
    ax.set_title("Figure 1 — Coupang, Inc. (NYSE: CPNG) 24-Month Share Price vs. S&P 500", fontsize=12, fontweight="bold", pad=12)
    ax.set_ylabel("Share Price ($ USD)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily close through 2026-11-27; SEC Form 8-K/10-Q event dates.")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "24M CPNG vs. S&P 500 Share Price & Shock Timeline", "Yahoo Finance (2026-11-27)"))

    # ── CHART 02: Consolidated Revenue & YoY Growth ──────────────────────────
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(ann_lbls))
    colors = [NAVY if i <= last_act_idx else LT_BLUE for i in range(len(ann_lbls))]
    bars = ax1.bar(x, [r / 1000 for r in tot_rev], width=0.58, color=colors, alpha=0.9, label="Total Net Revenues ($B)")
    for idx_b, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.8, f"${tot_rev[idx_b]/1000:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK_GREY)
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax1.text(last_act_idx + 0.65, max(tot_rev)/1000 * 1.06, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY)
    ax1.set_ylabel("Total Net Revenues ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(tot_rev)/1000 * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    clean_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_gr[1:], color=ORANGE, marker="o", lw=2.0, markersize=5, label="YoY Growth %")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 32)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 — Consolidated Net Revenues ($B) & YoY Growth (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_02_revenue_and_growth.png", "FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E [ASSUMPTION] Base Case.")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Consolidated Revenue & YoY Growth", "Income Statement tab"))

    # ── CHART 03 ⭐: Revenue by Segment Stacked Area ──────────────────────────
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.stackplot(x, [v / 1000 for v in pc_rev], [v / 1000 for v in do_rev],
                 labels=["Product Commerce (Core Korea 1P, 3P/FLC, Fresh, WOW, Ads)",
                         "Developing Offerings (Taiwan, Eats, Farfetch, Rocket Now, Play)"],
                 colors=[NAVY, ORANGE], alpha=0.88)
    ax.axvline(last_act_idx, color=DARK_GREY, ls="--", lw=1.2)
    ax.text(last_act_idx + 0.18, max(tot_rev)/1000 * 0.94, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 3 — Revenue by Reportable Segment (Stacked Area, FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2024/FY2025 Form 10-K Note 3; FY2026E–FY2031E [ASSUMPTION] Base Case.")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core)", "Revenue by Reportable Segment Stacked Area", "Revenue Model tab"))

    # ── CHART 04 ⭐: Revenue by Geography Stacked Bar ─────────────────────────
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    kr_b = np.array(kr_rev) / 1000.0
    in_b = np.array(intl_rev) / 1000.0
    ax.bar(x, kr_b, width=0.60, color=NAVY, label="South Korea (>90% Hist. per 10-K Note 3)")
    ax.bar(x, in_b, width=0.60, bottom=kr_b, color=LT_BLUE, label="International (Taiwan, UK/Farfetch, Japan, US & RoW) [ASSUMPTION]")
    for i in range(len(ann_lbls)):
        pct_i = intl_rev[i] / tot_rev[i] * 100
        ax.text(x[i], (kr_b[i] + in_b[i]) + 0.8, f"{pct_i:.0f}% Int'l", ha="center", va="bottom", fontsize=7.5, color=BLUE, fontweight="bold")
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(tot_rev)/1000 * 1.18)
    ax.set_title("Figure 4 — Revenue by Geography (South Korea vs. International, FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2025 Form 10-K Note 3 (>90% Korea); exact country split estimated [ASSUMPTION].")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core)", "Revenue by Geography Stacked Bar", "Revenue Model tab"))

    # ── CHART 06: Active Customers & Quarterly Rev / Active Customer ─────────
    q_lbls = ["Q1 '24", "Q2 '24", "Q3 '24", "Q4 '24", "Q1 '25", "Q2 '25", "Q3 '25", "Q4 '25", "Q1 '26", "Q2 '26", "Q3 '26"]
    q_ac   = [21.5, 21.7, 22.5, 22.8, 23.4, 23.9, 24.7, 24.6, 23.9, 24.7, 25.2]
    q_arpu = [315, 309, 318, 324, 294, 307, 323, 301, 300, 301, 332]
    qx = np.arange(len(q_lbls))
    fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
    b_cols = [NAVY if i < 7 else (RED if i in (7, 8) else GREEN) for i in range(len(q_lbls))]
    ax1.bar(qx, q_ac, width=0.58, color=b_cols, alpha=0.88, label="Product Commerce Active Customers (M)")
    for i, v in enumerate(q_ac):
        ax1.text(i, v + 0.25, f"{v:.1f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax1.set_ylim(18, 27.5)
    ax1.set_ylabel("Active Customers (Millions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_xticks(qx)
    ax1.set_xticklabels(q_lbls, fontsize=8.5)
    clean_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(qx, q_arpu, color=ORANGE, marker="s", lw=2.0, markersize=5.5, label="Quarterly Net Rev / Active Customer ($)")
    ax2.set_ylabel("Net Rev / Active Customer ($ USD)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(260, 360)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 5 — Product Commerce Active Customers & ARPU Rebound Post-Data Incident", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_06_active_customers_arpu.png", "FY2025 Form 10-K, Q1–Q3 2026 Form 10-Qs & Earnings Releases. Green = post-incident rebound.")
    index_entries.append(("chart_06_active_customers_arpu.png", "Company 101 / KPIs", "Product Commerce Active Customers & ARPU Trajectory", "FY25 10-K & Q1-Q3 2026 10-Qs"))

    # ── CHART 07: Segment Adjusted EBITDA (Core Profit vs DO Investment Drag) ─
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    w = 0.36
    ax.bar(x - w/2, pc_aeb, width=w, color=NAVY, label="Product Commerce Segment Adj. EBITDA ($M)")
    ax.bar(x + w/2, do_aeb, width=w, color=RED, alpha=0.82, label="Developing Offerings Segment Adj. EBITDA ($M)")
    ax.plot(x, adj_ebitda, color=GREEN, marker="o", lw=2.2, label="Consolidated Adjusted EBITDA ($M)")
    ax.axhline(0, color="black", lw=0.9)
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("Adjusted EBITDA ($ Millions)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 6 — Segment Adjusted EBITDA: Product Commerce Cash Cow vs. Developing Offerings Drag", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_07_segment_adjusted_ebitda.png", "FY2024/FY2025 Form 10-K Note 3; Q3 2026 10-Q; FY2026E–FY2031E [ASSUMPTION].")
    index_entries.append(("chart_07_segment_adjusted_ebitda.png", "Financial Analysis", "Segment Adjusted EBITDA: Product Commerce vs Developing Offerings", "Income Statement tab"))

    # ── CHART 08: 2025A -> 2026E Shock -> 2027E Recovery GAAP EBIT Bridge ────
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    steps = ["FY2025A\nGAAP EBIT", "Vouchers &\nMargin Hit", "PIPC Fines\n(Q2 '26)", "Incheon FC\nFire (Q3 '26)", "FY2026E\nGAAP EBIT",
             "Non-Recur.\nPIPC & Fire", "Post-Voucher\nGM Recovery", "Core Scale &\nDO Leverage", "FY2027E\nGAAP EBIT"]
    vals  = [473, -964, -410, -248, -1149, 658, 1020, 463, 992]
    is_tot = [True, False, False, False, True, False, False, False, True]
    bottoms, heights, cols_b = [], [], []
    running = 0.0
    for i, (v, tot) in enumerate(zip(vals, is_tot)):
        if tot:
            bottoms.append(0 if v >= 0 else v)
            heights.append(abs(v))
            cols_b.append(NAVY if v >= 0 else RED)
            running = v
        else:
            if v >= 0:
                bottoms.append(running)
                heights.append(v)
                cols_b.append(GREEN)
            else:
                bottoms.append(running + v)
                heights.append(abs(v))
                cols_b.append(ORANGE)
            running += v
    bx = np.arange(len(steps))
    ax.bar(bx, heights, bottom=bottoms, width=0.58, color=cols_b, edgecolor="white")
    for i, (v, tot) in enumerate(zip(vals, is_tot)):
        top_y = (bottoms[i] + heights[i]) if v >= 0 else bottoms[i]
        va = "bottom" if v >= 0 else "top"
        dy = 45 if v >= 0 else -50
        lbl_s = f"${v:+,.0f}M" if not tot else f"${v:,.0f}M"
        ax.text(i, top_y + dy, lbl_s, ha="center", va=va, fontsize=8, fontweight="bold", color=DARK_GREY)
    ax.axhline(0, color="black", lw=0.9)
    ax.set_xticks(bx)
    ax.set_xticklabels(steps, fontsize=8)
    ax.set_ylim(-1450, 1300)
    ax.set_ylabel("GAAP Operating Income / EBIT ($M)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 7 — GAAP Operating Income Bridge: FY2025A → FY2026E Triple Shock → FY2027E Recovery", fontsize=11.5, fontweight="bold", pad=12)
    clean_ax(ax)
    save_fig(fig, "chart_08_2026_shock_bridge.png", "FY2025 10-K, Q3 2026 10-Q Notes 8 & 10; FY2026E–FY2027E [ASSUMPTION] Base Case.")
    index_entries.append(("chart_08_2026_shock_bridge.png", "Investment Thesis / Financial Analysis", "FY25A-FY27E GAAP EBIT Shock & Recovery Bridge", "Income Statement & Q3 10-Q"))

    # ── CHART 10: Gross Profit & Gross Margin % ──────────────────────────────
    fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
    ax1.bar(x, [v / 1000 for v in gp], width=0.56, color=[NAVY if i <= last_act_idx else LT_BLUE for i in range(len(ann_lbls))], alpha=0.88, label="Gross Profit ($B)")
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax1.set_ylabel("Gross Profit ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    clean_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, gm_pct, color=GREEN, marker="o", lw=2.2, label="GAAP Gross Margin %")
    for i, v in enumerate(gm_pct):
        ax2.text(i, v + 0.65, f"{v:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Gross Margin (%)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(18, 37)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 8 — GAAP Gross Profit ($B) & Gross Margin Trajectory (FLC & Ads Mix Expansion)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_10_gross_margin_trajectory.png", "FY2024/FY2025 10-K; FY2026E–FY2031E [ASSUMPTION] Base Case.")
    index_entries.append(("chart_10_gross_margin_trajectory.png", "Financial Analysis", "GAAP Gross Profit & Margin Expansion", "Income Statement tab"))

    # ── CHART 11: GAAP EBIT, GAAP EBITDA & Adjusted EBITDA Margins ───────────
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    ax.plot(x, adj_ebitda_pct, color=GREEN, marker="o", lw=2.2, label="Management Adjusted EBITDA Margin % (Non-GAAP)")
    ax.plot(x, gaap_ebitda_pct, color=BLUE, marker="s", lw=2.2, label="GAAP EBITDA Margin % (SBC Strictly Expensed)")
    ax.plot(x, ebit_pct, color=NAVY, marker="^", lw=2.2, label="GAAP Operating (EBIT) Margin %")
    ax.axhline(0, color="black", lw=0.9)
    ax.axhline(10.0, color=GREY, ls=":", lw=1.1, label="Management Long-Term Adj. EBITDA Target (>10%)")
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 9 — GAAP vs. Non-GAAP Profitability Margins (Explicit SBC Reconciliation)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    clean_ax(ax)
    save_fig(fig, "chart_11_ebit_ebitda_margins.png", "FY2024/FY2025 10-K; FY2026E–FY2031E [ASSUMPTION]. SBC expensed in GAAP EBITDA & EBIT.")
    index_entries.append(("chart_11_ebit_ebitda_margins.png", "Financial Analysis", "GAAP EBIT, GAAP EBITDA & Non-GAAP Adjusted EBITDA Margins", "Income Statement tab"))

    # ── CHART 12: Operating Cash Flow, CapEx & Levered FCF ───────────────────
    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    w = 0.28
    ax.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax.bar(x, [-c for c in capex], width=w, color=ORANGE, alpha=0.85, label="Capital Expenditures (Outflow)")
    ax.bar(x + w, fcf, width=w, color=GREEN, label="Levered Free Cash Flow (CFO - CapEx)")
    ax.axhline(0, color="black", lw=0.9)
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 10 — Operating Cash Flow, Capital Expenditures & Levered Free Cash Flow", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_12_cash_flow_and_fcf.png", "FY2024/FY2025 10-K Cash Flow Statement; FY2026E–FY2031E [ASSUMPTION] Base Case.")
    index_entries.append(("chart_12_cash_flow_and_fcf.png", "Financial Analysis", "CFO, CapEx & Levered Free Cash Flow", "Cash Flow Statement tab"))

    # ── CHART 13: USD/KRW FX History (24M) ───────────────────────────────────
    df_fx = pd.read_csv(DATA_DIR / "hist_USDKRW.csv", parse_dates=["Date"])
    df_fx["Date"] = pd.to_datetime(df_fx["Date"], utc=True).dt.tz_localize(None)
    df_fx = df_fx[df_fx["Date"] <= "2026-11-27"].sort_values("Date")
    fig, ax = plt.subplots(figsize=(9.2, 4.4))
    ax.plot(df_fx["Date"], df_fx["Close"], color=BLUE, lw=1.9, label="USD / KRW Spot Rate (KRW=X)")
    ax.axhline(1422.22, color=RED, ls="--", lw=1.2, label="FY2025 Average Rate (1,422.22 per 2026 DEF 14A)")
    ax.axhline(1343.53, color=GREEN, ls=":", lw=1.4, label="Spot Close 2026-11-27 (1,343.53 — +5.9% KRW tailwind vs FY25)")
    ax.set_ylabel("KRW per 1 USD (Higher = Weaker Won)", fontsize=10, fontweight="bold")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.set_title("Figure 11 — USD/KRW Exchange Rate Trend (24 Months — Over 90% of CPNG Revenue in KRW)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    clean_ax(ax)
    save_fig(fig, "chart_13_usdkrw_fx_history.png", "Yahoo Finance KRW=X daily close through 2026-11-27; 2026 DEF 14A FY2025 average FX.")
    index_entries.append(("chart_13_usdkrw_fx_history.png", "Macro / FX Analysis", "24M USD/KRW Exchange Rate Trend", "Yahoo Finance KRW=X"))

    # ── CHART 14: Bear / Base / Bull Revenue & EBIT Scenarios ────────────────
    sc_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    sx = np.arange(len(sc_yrs))
    bear_rev = [36.59, 39.16, 41.61, 43.92, 46.15, 48.35]
    base_rev = [37.06, 41.34, 45.77, 50.23, 54.62, 58.80]
    bull_rev = [37.37, 42.62, 48.13, 53.91, 59.95, 66.14]
    bear_eb  = [-1.39, 0.43, 0.87, 1.23, 1.57, 1.93]
    base_eb  = [-1.15, 0.99, 1.79, 2.56, 3.39, 4.23]
    bull_eb  = [-0.90, 1.45, 2.60, 3.83, 5.16, 6.55]

    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10.0, 4.5))
    a1.plot(sx, bull_rev, color=GREEN, marker="^", lw=2.2, label="Bull Case ($66.1B FY31E)")
    a1.plot(sx, base_rev, color=NAVY, marker="o", lw=2.4, label="Base Case ($58.8B FY31E)")
    a1.plot(sx, bear_rev, color=RED, marker="v", lw=2.0, ls="--", label="Bear Case ($48.3B FY31E)")
    a1.fill_between(sx, bear_rev, bull_rev, color=LT_BLUE, alpha=0.15)
    a1.set_xticks(sx); a1.set_xticklabels(sc_yrs, fontsize=8.5)
    a1.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    a1.set_title("Revenue Scenarios (FY26E–FY31E)", fontsize=10.5, fontweight="bold")
    a1.legend(loc="upper left", frameon=False, fontsize=8); clean_ax(a1)

    a2.plot(sx, bull_eb, color=GREEN, marker="^", lw=2.2, label="Bull Case ($6.55B / 9.9%)")
    a2.plot(sx, base_eb, color=NAVY, marker="o", lw=2.4, label="Base Case ($4.23B / 7.2%)")
    a2.plot(sx, bear_eb, color=RED, marker="v", lw=2.0, ls="--", label="Bear Case ($1.93B / 4.0%)")
    a2.fill_between(sx, bear_eb, bull_eb, color=LT_BLUE, alpha=0.15)
    a2.axhline(0, color="black", lw=0.8)
    a2.set_xticks(sx); a2.set_xticklabels(sc_yrs, fontsize=8.5)
    a2.set_ylabel("GAAP EBIT ($ Billions)", fontsize=9.5, fontweight="bold")
    a2.set_title("GAAP EBIT Scenarios (SBC Expensed)", fontsize=10.5, fontweight="bold")
    a2.legend(loc="upper left", frameon=False, fontsize=8); clean_ax(a2)
    fig.suptitle("Figure 12 — Bear / Base / Bull Financial Scenarios (FY2026E–FY2031E)", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_scenario_comparison.png", "CPNG Financial Model Scenarios tab (Cases 1, 2, 3) [ASSUMPTION].")
    index_entries.append(("chart_14_scenario_comparison.png", "Scenario Analysis", "Bear / Base / Bull Revenue & GAAP EBIT Paths", "Scenarios tab"))

    # ── CHART 16: Competitive Positioning Matrix ─────────────────────────────
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    comp_pts = [
        ("Coupang (CPNG)", 9.4, 8.8, 450, NAVY),
        ("Naver Shopping", 4.2, 8.5, 340, BLUE),
        ("AliExpress / Temu", 3.5, 4.8, 280, RED),
        ("SSG / Gmarket", 5.8, 5.6, 220, GREY),
        ("Baemin (Food Only)", 6.2, 3.4, 240, ORANGE),
        ("momo.com (Taiwan)", 5.5, 4.2, 180, LT_BLUE),
        ("Shopee (Taiwan/SEA)", 4.8, 6.2, 260, GREEN),
    ]
    for name, xi, yi, sz, col in comp_pts:
        ax.scatter(xi, yi, s=sz, color=col, alpha=0.82, edgecolors="white", lw=1.5)
        dx = -0.35 if name == "Coupang (CPNG)" else 0.22
        ha = "right" if name == "Coupang (CPNG)" else "left"
        ax.text(xi + dx, yi + 0.18, name, fontsize=9, fontweight=("bold" if "Coupang" in name else "normal"), color=col, ha=ha)
    ax.axvline(5.5, color="#BBBBBB", ls="--", lw=1)
    ax.axhline(5.5, color="#BBBBBB", ls="--", lw=1)
    ax.set_xlim(1.5, 10.5); ax.set_ylim(1.5, 10.2)
    ax.set_xlabel("Proprietary Fulfillment & Logistics Integration Depth (1 = Asset-Light, 10 = Full End-to-End)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Consumer Ecosystem Breadth (Retail + Fresh + Eats + Media)", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 13 — East Asian Commerce Competitive Positioning Matrix [ASSUMPTION]", fontsize=12, fontweight="bold", pad=12)
    clean_ax(ax)
    save_fig(fig, "chart_16_competitive_positioning.png", "Analyst competitive assessment based on FY2025 10-K Item 1 & competitor filings [ASSUMPTION].")
    index_entries.append(("chart_16_competitive_positioning.png", "Competitive Landscape", "Logistics Integration vs. Ecosystem Breadth Matrix", "Task 1 Competitive Analysis"))

    # ── CHART 18: Quarterly Margin & Shock Progression (Q1 25 - Q3 26) ───────
    qq = ["Q1 '25", "Q2 '25", "Q3 '25", "Q4 '25", "Q1 '26", "Q2 '26", "Q3 '26"]
    q_gm = [29.3, 30.0, 29.4, 28.8, 27.0, 28.2, 25.7]
    q_pc_eb = [8.0, 9.0, 8.8, 7.7, 5.0, 5.1, 4.6]
    q_adj = [4.8, 5.0, 4.5, 3.0, 0.3, 1.8, 1.2]
    q7x = np.arange(len(qq))
    fig, ax = plt.subplots(figsize=(9.2, 4.5))
    ax.plot(q7x, q_gm, color=NAVY, marker="o", lw=2.2, label="Consolidated Gross Margin % (Q3 '26 incl. $95M fire)")
    ax.plot(q7x, q_pc_eb, color=BLUE, marker="s", lw=2.2, label="Product Commerce Adj. EBITDA Margin %")
    ax.plot(q7x, q_adj, color=ORANGE, marker="^", lw=2.2, label="Consolidated Adjusted EBITDA Margin %")
    ax.axvline(3.15, color=RED, ls="--", lw=1.2)
    ax.text(3.25, 22, "Nov 2025 Data Incident\n→ $1.2B Vouchers (2026)", fontsize=8.2, color=RED, fontweight="bold")
    ax.set_xticks(q7x); ax.set_xticklabels(qq, fontsize=9)
    ax.set_ylabel("Margin (%)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 14 — Quarterly Margin Compression Through the 2025–2026 Shocks (Q1 2025–Q3 2026)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="center left", frameon=True, facecolor="white", fontsize=8.2)
    clean_ax(ax)
    save_fig(fig, "chart_18_quarterly_margin_shock.png", "Q1 2025–Q3 2026 SEC Form 10-Q & Form 8-K Earnings Releases.")
    index_entries.append(("chart_18_quarterly_margin_shock.png", "Financial Analysis", "Quarterly Margin Progression Q1 2025–Q3 2026", "Quarterly 10-Q / 8-K Releases"))

    # ── CHART 25: Negative Working Capital Cycle (DSO, DIO, DPO, CCC) ────────
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    ax.plot(x, dpo, color=NAVY, marker="o", lw=2.3, label="Accounts Payable Days (DPO)")
    ax.plot(x, dio, color=ORANGE, marker="s", lw=2.0, label="Inventory Days (DIO)")
    ax.plot(x, dso, color=LT_BLUE, marker="^", lw=1.8, label="Receivables Days (DSO)")
    ax.bar(x, ccc, width=0.45, color=GREEN, alpha=0.45, label="Cash Conversion Cycle (Days — Negative = Cash Source!)")
    ax.axhline(0, color="black", lw=0.9)
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("Days", fontsize=10, fontweight="bold")
    ax.set_title("Figure 15 — Structural Negative Working Capital Float (DPO >> DIO + DSO)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.2)
    clean_ax(ax)
    save_fig(fig, "chart_25_working_capital_cycle.png", "Balance Sheet tab; FY2022A–FY2025A SEC 10-K, FY2026E–FY2031E [ASSUMPTION].")
    index_entries.append(("chart_25_working_capital_cycle.png", "Balance Sheet / Working Capital", "Negative Working Capital Cycle (DSO/DIO/DPO/CCC)", "Balance Sheet tab"))

    # ── CHART 26: Net Cash & Gross Debt Profile ──────────────────────────────
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    w = 0.34
    ax.bar(x - w/2, [v/1000 for v in cash_unres], width=w, color=NAVY, label="Unrestricted Cash & Equivalents ($B)")
    ax.bar(x + w/2, [v/1000 for v in gross_debt], width=w, color=RED, alpha=0.82, label="Total Gross Financial Debt (Excl. Operating Leases) ($B)")
    ax.plot(x, [v/1000 for v in net_cash], color=GREEN, marker="o", lw=2.3, label="Net Cash Position ($B)")
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 16 — Fortress Net-Cash Balance Sheet & Deleveraging Trajectory (FY22A–FY31E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_26_net_cash_and_debt_profile.png", "Balance Sheet tab (Excl. $96M Restricted Cash & $3,296M ASC 842 operating leases).")
    index_entries.append(("chart_26_net_cash_and_debt_profile.png", "Balance Sheet / Liquidity", "Unrestricted Cash, Gross Debt & Net Cash Evolution", "Balance Sheet tab"))

    # ── CHART 27: Economic Ownership vs Voting Power (29:1 Class B Control) ──
    holders = ["Bom Kim\n(Founder/CEO\nClass B 29:1)", "SoftBank Vision\nFund (SVF)", "Baillie Gifford\n& Co.", "Greenoaks /\nNeil Mehta", "Other Class A\nPublic Float"]
    econ_pct = [8.8, 16.0, 8.3, 3.1, 63.8]
    vote_pct = [74.3, 4.6, 2.4, 0.9, 17.8]
    hx = np.arange(len(holders))
    fig, ax = plt.subplots(figsize=(9.0, 4.5))
    w = 0.36
    b1 = ax.bar(hx - w/2, econ_pct, width=w, color=LT_BLUE, label="Economic Ownership (% of Common Stock)")
    b2 = ax.bar(hx + w/2, vote_pct, width=w, color=NAVY, label="Total Voting Power (% — Class B = 29 Votes/Share)")
    for b in b1:
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 1.2, f"{b.get_height():.1f}%", ha="center", va="bottom", fontsize=8, color=BLUE, fontweight="bold")
    for b in b2:
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 1.2, f"{b.get_height():.1f}%", ha="center", va="bottom", fontsize=8, color=NAVY, fontweight="bold")
    ax.set_xticks(hx); ax.set_xticklabels(holders, fontsize=8.5)
    ax.set_ylim(0, 86)
    ax.set_ylabel("Percentage (%)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 17 — Dual-Class Governance: Economic Ownership vs. Voting Power (DEF 14A)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper center", frameon=False, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_27_ownership_voting_structure.png", "2026 Definitive Proxy Statement (DEF 14A, filed 2026-04-27; ownership as of 2026-03-31).")
    index_entries.append(("chart_27_ownership_voting_structure.png", "Governance", "Economic Ownership vs. 29:1 Class B Voting Power", "2026 DEF 14A"))

    # ── CHART 28 ⭐: 5x5 DCF Sensitivity Heatmap (Float-Safe fmt='.2f') ───────
    wacc_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(59, 64)]
    g_vals = [float(ws_dcf.cell(58, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(59, 64)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
                cbar_kws={"label": "Implied Share Price ($ USD)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    # Outline Base Case center cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 18 — DCF Perpetuity Sensitivity Matrix (USD/share; Base = USD 18.81)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF tab live SUMPRODUCT 5×5 matrix (FY2027E–FY2031E EOY, SBC expensed). Green > $16.33.")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core)", "DCF 5×5 WACC × Terminal Growth Sensitivity Heatmap", "DCF tab"))

    # ── CHART 29: DCF Value Bridge Waterfall ($B & $/sh) ─────────────────────
    pv_ufcf = float(ws_dcf["C45"].value) / 1000.0
    pv_tv   = float(ws_dcf["C46"].value) / 1000.0
    ev_dcf  = float(ws_dcf["C47"].value) / 1000.0
    debt_b  = -float(ws_dcf["C13"].value) / 1000.0
    cash_b  = float(ws_dcf["C16"].value) / 1000.0
    eq_dcf  = float(ws_dcf["C51"].value) / 1000.0

    wf_lbls = ["PV of Explicit\nUFCFs (27E-31E)", "PV of Terminal\nValue (g=2.5%)", "Implied\nEnterprise Value", "Less: Gross\nFinancial Debt", "Plus: Unrestricted\nCash ($5.44B)", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_dcf, debt_b, cash_b, eq_dcf]
    wf_tot  = [False, False, True, False, False, True]
    wf_bot, wf_h, wf_col = [], [], []
    run = 0.0
    for v, tot in zip(wf_vals, wf_tot):
        if tot:
            wf_bot.append(0); wf_h.append(v); wf_col.append(NAVY); run = v
        else:
            if v >= 0:
                wf_bot.append(run); wf_h.append(v); wf_col.append(GREEN if v != pv_tv else LT_BLUE)
            else:
                wf_bot.append(run + v); wf_h.append(abs(v)); wf_col.append(RED)
            run += v
    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    wx = np.arange(len(wf_lbls))
    ax.bar(wx, wf_h, bottom=wf_bot, width=0.55, color=wf_col, edgecolor="white")
    for i, (v, tot) in enumerate(zip(wf_vals, wf_tot)):
        y_pos = wf_bot[i] + wf_h[i] + 0.8
        txt = f"${v:,.2f}B" if tot else f"${v:+,.2f}B"
        if i == 5:
            txt += f"\n(${float(ws_dcf['C53'].value):.2f}/sh)"
        ax.text(i, y_pos, txt, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(wx); ax.set_xticklabels(wf_lbls, fontsize=8.5)
    ax.set_ylim(0, eq_dcf * 1.24)
    ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 19 — Perpetuity DCF Enterprise-to-Equity Value Bridge (Base Case, $B)", fontsize=12, fontweight="bold", pad=12)
    clean_ax(ax)
    save_fig(fig, "chart_29_dcf_value_bridge.png", "DCF tab Base Case (WACC 10.30%, g 2.50%, 1,857.1M diluted shares; excl. $96M restricted cash).")
    index_entries.append(("chart_29_dcf_value_bridge.png", "Valuation Analysis", "DCF Enterprise-to-Equity Value Bridge Waterfall", "DCF tab"))

    # ── CHART 30: Global E-Commerce Peers Scatter (EBITDA Margin vs EV/Rev) ──
    p_names, p_em, p_evr = [], [], []
    for r in range(6, 16):
        p_names.append(ws_comp.cell(r, 2).value)
        p_em.append(float(ws_comp.cell(r, 10).value) * 100)
        p_evr.append(float(ws_comp.cell(r, 11).value))
    cpng_em_27 = float(ws_comp["J25"].value) * 100
    cpng_evr_27 = float(ws_comp["K25"].value)

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.scatter(p_em, p_evr, s=110, color=BLUE, alpha=0.82, edgecolors="white", lw=1.2, label="Global E-Commerce Peers (LTM)")
    for nm, xm, ym in zip(p_names, p_em, p_evr):
        ax.text(xm + 0.45, ym + 0.05, nm, fontsize=8.5, color=DARK_GREY, fontweight="bold")
    ax.scatter([cpng_em_27], [cpng_evr_27], s=190, color=RED, marker="D", zorder=6, label=f"CPNG (FY27E Norm.: {cpng_evr_27:.2f}x EV/Rev)")
    ax.text(cpng_em_27 + 0.5, cpng_evr_27 - 0.12, "CPNG (FY27E)", fontsize=9, fontweight="bold", color=RED)
    # Trendline
    z = np.polyfit(p_em, p_evr, 1)
    xs = np.linspace(0, 26, 50)
    ax.plot(xs, np.polyval(z, xs), color=GREY, ls="--", lw=1.1, alpha=0.7, label="Peer Regression Line")
    ax.set_xlabel("EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("EV / Revenue Multiple (x)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 20 — Global E-Commerce Comps: EBITDA Margin vs. EV/Revenue Multiple", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_30_comps_growth_vs_multiple.png", "Comparable Companies tab (yfinance as of 2026-11-27; CNY peers converted @ 6.6640).")
    index_entries.append(("chart_30_comps_growth_vs_multiple.png", "Valuation Analysis", "Peer EBITDA Margin vs. EV/Revenue Valuation Scatter", "Comparable Companies tab"))

    # ── CHART 31: Peer Multiples Comparison Bar (EV/Rev & EV/EBITDA) ─────────
    p_ev_eb = [float(ws_comp.cell(r, 12).value) for r in range(6, 16)]
    med_evr = float(ws_comp["K19"].value)
    med_eveb = float(ws_comp["L19"].value)

    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    # Left: EV/Rev sorted
    order1 = np.argsort(p_evr)
    t1 = [p_names[i] for i in order1] + ["CPNG (27E)"]
    v1 = [p_evr[i] for i in order1] + [cpng_evr_27]
    c1 = [LT_BLUE]*len(p_names) + [RED]
    y1 = np.arange(len(t1))
    a1.barh(y1, v1, color=c1, height=0.62)
    a1.axvline(med_evr, color=NAVY, ls="--", lw=1.4, label=f"Peer Median: {med_evr:.2f}x")
    for yi, vi in zip(y1, v1):
        a1.text(vi + 0.08, yi, f"{vi:.2f}x", va="center", fontsize=8, fontweight="bold")
    a1.set_yticks(y1); a1.set_yticklabels(t1, fontsize=8.5)
    a1.set_xlim(0, max(v1) * 1.22)
    a1.set_title("EV / Revenue (LTM Peers vs. CPNG FY27E)", fontsize=10, fontweight="bold")
    a1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8); clean_ax(a1)

    # Right: EV/EBITDA sorted
    order2 = np.argsort(p_ev_eb)
    t2 = [p_names[i] for i in order2] + ["CPNG (27E)"]
    v2 = [p_ev_eb[i] for i in order2] + [float(ws_comp["L25"].value)]
    c2 = [NAVY]*len(p_names) + [RED]
    y2 = np.arange(len(t2))
    a2.barh(y2, v2, color=c2, height=0.62)
    a2.axvline(med_eveb, color=ORANGE, ls="--", lw=1.4, label=f"Peer Median: {med_eveb:.1f}x")
    for yi, vi in zip(y2, v2):
        a2.text(vi + 0.6, yi, f"{vi:.1f}x", va="center", fontsize=8, fontweight="bold")
    a2.set_yticks(y2); a2.set_yticklabels(t2, fontsize=8.5)
    a2.set_xlim(0, max(v2) * 1.18)
    a2.set_title("EV / EBITDA (LTM Peers vs. CPNG FY27E GAAP)", fontsize=10, fontweight="bold")
    a2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8); clean_ax(a2)
    fig.suptitle("Figure 21 — Global E-Commerce Trading Multiples Benchmark (2026-11-27)", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "Comparable Companies tab (yfinance as of 2026-11-27; CPNG FY27E GAAP EBITDA $1,674M).")
    index_entries.append(("chart_31_peer_multiples_comparison.png", "Valuation Analysis", "Peer EV/Revenue & EV/EBITDA Multiples Bar Chart", "Comparable Companies tab"))

    # ── CHART 32 ⭐: Valuation Football Field ─────────────────────────────────
    methods = [
        "52-Week Trading Range\n(Intraday, NYSE: CPNG)",
        "SOTP Cross-Check\n(0% Wt — Memo Only)",
        "Global E-Commerce Comps\n(25% Wt: 0.70x–1.05x 27E Rev)",
        "DCF — Exit Multiple\n(25% Wt: 9.5x–11.5x EBITDA)",
        "DCF — Perpetuity Growth\n(50% Wt: WACC/g ±50 bps)",
        "Blended 12M Target Range\n(50% Perp / 25% Exit / 25% Comps)",
    ]
    lows = [13.35, float(ws_val["B20"].value), float(ws_val["B19"].value), float(ws_val["B18"].value), float(ws_val["B17"].value), float(ws_val["B21"].value)]
    highs = [28.44, float(ws_val["D20"].value), float(ws_val["D19"].value), float(ws_val["D18"].value), float(ws_val["D17"].value), float(ws_val["D21"].value)]
    ff_cols = [GREY, ORANGE, GREEN, LT_BLUE, BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    yp = np.arange(len(methods))
    for i, (m_lbl, lo, hi, col) in enumerate(zip(methods, lows, highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.85, edgecolor="white")
        ax.text(lo - 0.35, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 0.35, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.axvline(cur_px, color=RED, ls="--", lw=1.9, label=f"Current Price (2026-11-27): ${cur_px:.2f}")
    ax.axvline(tgt_px, color="black", ls="-", lw=2.0, label=f"12M Target Price (BUY): ${tgt_px:.2f} (+25.5%)")
    ax.set_xlim(9.5, 32.5)
    ax.set_yticks(yp); ax.set_yticklabels(methods, fontsize=9)
    ax.set_xlabel("Implied Share Price ($ USD)", fontsize=10, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 22 — Coupang, Inc. (NYSE: CPNG) Valuation Football Field", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", ls="--", alpha=0.35)
    save_fig(fig, "chart_32_valuation_football_field.png", "Valuation Summary tab; CPNG Financial Model (2026-11-30). Market price as of 2026-11-27.")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation Analysis (Core)", "Valuation Football Field Summary", "Valuation Summary tab"))

    # ── CHART 33: Bear / Base / Bull Implied Share Prices ────────────────────
    sc_names = ["Bear Case\n(25% Prob.)", "Current Price\n(2026-11-27)", "Base Case\n(50% Prob. / Target)", "Prob.-Weighted\nExpected Value", "Bull Case\n(25% Prob.)"]
    sc_px = [11.00, cur_px, tgt_px, 20.63, 30.50]
    sc_cols = [RED, GREY, NAVY, BLUE, GREEN]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    sx2 = np.arange(len(sc_names))
    bars = ax.bar(sx2, sc_px, width=0.54, color=sc_cols, alpha=0.9)
    ax.axhline(cur_px, color=RED, ls="--", lw=1.2, alpha=0.7)
    for b, p_val in zip(bars, sc_px):
        ret = (p_val / cur_px - 1) * 100
        sub_s = "Spot" if abs(p_val - cur_px) < 0.01 else f"({ret:+.1f}%)"
        ax.text(b.get_x() + b.get_width()/2, p_val + 0.7, f"${p_val:.2f}\n{sub_s}", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(sx2); ax.set_xticklabels(sc_names, fontsize=8.8)
    ax.set_ylim(0, 36.5)
    ax.set_ylabel("Implied Share Price ($ USD)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 23 — Risk/Reward Asymmetry: Bear / Base / Bull Implied Share Prices (2.6:1 Skew)", fontsize=11.5, fontweight="bold", pad=12)
    clean_ax(ax)
    save_fig(fig, "chart_33_scenario_implied_prices.png", "CPNG Financial Model Scenarios & Valuation Summary tabs (Blended 50/25/25).")
    index_entries.append(("chart_33_scenario_implied_prices.png", "Valuation Analysis", "Bear / Base / Bull Implied Share Prices & Risk-Reward", "Valuation Summary tab"))

    # Verify all generated PNGs via Pillow and write chart_index.txt
    lines = [
        "COUPANG, INC. (NYSE: CPNG) — CHART INDEX (300 DPI PNGs)",
        f"Report Date: 2026-11-30 | Market Close: 2026-11-27 ($16.33) | Target Price: $20.50 (BUY)",
        f"Total Generated Charts: {len(index_entries)}",
        "=" * 96,
        "",
    ]
    for i, (fn, sec, desc, src) in enumerate(index_entries, start=1):
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{i:2d}. {fn}")
        lines.append(f"    Section: {sec} | Title: {desc}")
        lines.append(f"    Source:  {src} | Size: {w_px}x{h_px} px ({kb:.1f} KB @ 300 DPI)")
    lines.extend([
        "",
        "=" * 96,
        "OMITTED CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
        "- Cohort retention / LTV-CAC charts (chart_19, chart_20): Omitted because Coupang does not disclose customer-level retention cohorts or CAC/LTV in FY2025 10-K or Q3 2026 10-Q.",
        "- Historical valuation multiples time-series (chart_34) & Street target distribution (chart_35): Omitted because historical consensus NTM EBITDA series and individual sell-side analyst target distributions are unavailable via free primary feeds (per research-integrity no-fabrication rules).",
        "- Precedent M&A chart: Omitted because M&A is not an active catalyst (founder Bom Kim holds 74.3% voting power via 29:1 Class B stock).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(index_entries)} charts at 300 DPI + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
