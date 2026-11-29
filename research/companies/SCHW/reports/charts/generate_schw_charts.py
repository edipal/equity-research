#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Generator for SCHW Initiating Coverage
Reads reconciled cached values directly from SCHW_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified 5Y market histories (SCHW_history_5y.csv, GSPC_history_5y.csv).
Generates 18 high-impact institutional PNG charts + chart_index.txt in reports/charts/.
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/SCHW")
MODEL_PATH = BASE_DIR / "models/SCHW_Financial_Model_2026-11-28.xlsx"
DATA_DIR = BASE_DIR / "data"
OUT_DIR = BASE_DIR / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2B9E90"
GREEN = "#548235"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8


def load_model():
    return openpyxl.load_workbook(MODEL_PATH, data_only=True)


def row_vals(ws, row, cols):
    return [float(ws.cell(row=row, column=c).value or 0.0) for c in cols]


def finish_chart(fig, out_path: Path, source_text: str):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def main():
    wb = load_model()
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_dcf = wb["DCF"]
    ws_cc = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns excluding LTM stub (cols 2..6 = FY21A..FY25A, cols 8..13 = FY26E..FY31E)
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    ann_lbls = [ws_is.cell(4, c).value for c in ann_cols]  # 11 annual years: FY21A..FY31E
    last_act_idx = 4  # FY2025A is index 4

    # Historical + Q3'26 + Forecast BS cols
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13]
    bs_lbls = [ws_bs.cell(4, c).value for c in bs_cols]

    chart_log = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M SCHW vs S&P 500 Rebased + 52W Range)
    # -------------------------------------------------------------------------
    schw_df = pd.read_csv(DATA_DIR / "SCHW_history_5y.csv", parse_dates=["Date"])
    sp_df = pd.read_csv(DATA_DIR / "GSPC_history_5y.csv", parse_dates=["Date"])
    schw_df["Date"] = pd.to_datetime(schw_df["Date"], utc=True).dt.tz_localize(None)
    sp_df["Date"] = pd.to_datetime(sp_df["Date"], utc=True).dt.tz_localize(None)
    m = pd.merge(schw_df[["Date", "Close"]], sp_df[["Date", "Close"]], on="Date", suffixes=("_SCHW", "_SP"))
    m24 = m[m["Date"] >= (m["Date"].max() - pd.Timedelta(days=730))].copy()
    m24["SP_Rebased"] = m24["Close_SP"] / m24["Close_SP"].iloc[0] * m24["Close_SCHW"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.plot(m24["Date"], m24["Close_SCHW"], color=NAVY, linewidth=2.2, label=f"SCHW (${m24['Close_SCHW'].iloc[-1]:.2f})")
    ax.plot(m24["Date"], m24["SP_Rebased"], color=GREY, linewidth=1.5, linestyle="--", label="S&P 500 (Rebased to SCHW)")
    ax.axhline(114.0, color=GREEN, linestyle=":", linewidth=1.6, label="12M Target Price ($114.00)")
    ax.fill_between(m24["Date"], m24["Close_SCHW"], m24["Close_SCHW"].min() * 0.92, color=LTBLUE, alpha=0.10)
    ax.set_ylabel("Share Price ($)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 1 - SCHW 24-Month Share Price Performance vs. S&P 500", fontsize=12, fontweight="bold", pad=10)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_01_stock_price_performance.png",
                     "Yahoo Finance daily closing prices through 2026-11-27; Target Price per internal draft model.")
    chart_log.append((p.name, "Page 1 Summary", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Total Net Revenues & YoY Growth Trajectory (FY21A-FY31E)
    # -------------------------------------------------------------------------
    rev_vals = [v / 1000.0 for v in row_vals(ws_is, 11, ann_cols)]  # $B
    rev_g = [None] + [(rev_vals[i] / rev_vals[i - 1] - 1) * 100 for i in range(1, len(rev_vals))]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_lbls))
    bar_colors = [NAVY if i <= last_act_idx else BLUE for i in range(len(ann_lbls))]
    bars = ax1.bar(x, rev_vals, width=0.58, color=bar_colors, alpha=0.90, label="Total Net Revenues ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.6, f"${rev_vals[i]:.1f}B",
                 ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.set_ylabel("Total Net Revenues ($B)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_vals) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=30, ha="right", fontsize=9)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=AMBER, marker="o", linewidth=2.0, markersize=5, label="YoY Growth (%)")
    ax2.axhline(0, color=LTGREY, linewidth=0.8)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(-18, 35)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 2 - Total Net Revenues ($B) & YoY Growth Trajectory (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    p = finish_chart(fig, OUT_DIR / "chart_02_revenue_and_growth.png",
                     "SCHW FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance", "10-Ks / Q3 2026 10-Q / Model"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue Mix by Stream — Stacked Area
    # -------------------------------------------------------------------------
    nir = [v / 1000.0 for v in row_vals(ws_is, 6, ann_cols)]
    amaf = [v / 1000.0 for v in row_vals(ws_is, 7, ann_cols)]
    trad = [v / 1000.0 for v in row_vals(ws_is, 8, ann_cols)]
    bda = [v / 1000.0 for v in row_vals(ws_is, 9, ann_cols)]
    oth = [v / 1000.0 for v in row_vals(ws_is, 10, ann_cols)]

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(
        x, nir, amaf, trad, bda, oth,
        labels=["Net Interest Revenue (NIR)", "Asset Mgmt & Admin Fees (AMAF)",
                "Trading Revenue", "Bank Deposit Account (BDA) Fees", "Other (incl. Forge Global)"],
        colors=[NAVY, BLUE, TEAL, AMBER, GREY],
        alpha=0.88
    )
    ax.axvline(last_act_idx, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(last_act_idx + 0.15, max(rev_vals) * 0.96, "Projected (Base Case) →", fontsize=9, color="#333333", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=30, ha="right", fontsize=9)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 3 - Net Revenue Mix by Stream (Stacked Area, FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_03_revenue_by_stream_stacked_area.png",
                     "SCHW FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance (Core)", "Revenue Model / 10-Ks"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY — Broker-Bank Adaptation): Total Client Assets & Core NNA
    # (Note: SCHW reports >95% U.S. domestic revenue without geographic disaggregation in 10-K;
    #  Client Assets & Core NNA + Segment split are SCHW's canonical operating drivers.)
    # -------------------------------------------------------------------------
    ca_vals = [v / 1000.0 for v in row_vals(ws_rev, 11, ann_cols)]  # $ Trillions
    nna_vals = row_vals(ws_rev, 7, ann_cols)                        # $ Billions

    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    bars = ax1.bar(x, ca_vals, width=0.58, color=[NAVY if i <= last_act_idx else LTBLUE for i in range(len(ann_lbls))],
                   alpha=0.88, label="Ending Total Client Assets ($T)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.35, f"${ca_vals[i]:.1f}T",
                 ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.set_ylabel("Total Client Assets ($ Trillions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(ca_vals) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=30, ha="right", fontsize=9)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, nna_vals, color=GREEN, marker="s", linewidth=2.2, markersize=5.5, label="Core Net New Assets ($B)")
    for i in [0, 2, 4, 5, 6, 8, 10]:
        ax2.annotate(f"${nna_vals[i]:.0f}B", (x[i], nna_vals[i]), textcoords="offset points",
                     xytext=(0, 8), ha="center", fontsize=8.0, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Annual Core Net New Assets ($B)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, max(nna_vals) * 1.25)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 4 - Total Client Assets ($T) & Core Net New Assets ($B) (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    p = finish_chart(fig, OUT_DIR / "chart_04_client_assets_and_core_nna.png",
                     "SCHW FY2023 & FY2025 10-Ks, Oct 2026 Monthly Release ($13.27T / $66.5B Oct NNA), internal draft model.")
    chart_log.append((p.name, "Operating Drivers (Core)", "Revenue Model / 10-Ks"))

    # -------------------------------------------------------------------------
    # CHART 05: Segment Revenue Mix (Investor Services vs Advisor Services)
    # -------------------------------------------------------------------------
    inv_seg = [v / 1000.0 for v in row_vals(ws_rev, 45, ann_cols)]
    adv_seg = [v / 1000.0 for v in row_vals(ws_rev, 46, ann_cols)]
    adv_pct = [a / (a + b) * 100 for a, b in zip(adv_seg, inv_seg)]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.bar(x, inv_seg, width=0.58, color=NAVY, label="Investor Services ($B)")
    ax1.bar(x, adv_seg, width=0.58, bottom=inv_seg, color=TEAL, label="Advisor Services — RIA Custody ($B)")
    ax1.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.set_ylabel("Segment Net Revenues ($B)", fontsize=10, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=30, ha="right", fontsize=9)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, adv_pct, color=AMBER, marker="o", linewidth=2.0, label="Advisor Services % of Total")
    ax2.set_ylabel("Advisor Services Share (%)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(15, 30)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 5 - Operating Segment Revenue Split: Investor vs. Advisor Services", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    p = finish_chart(fig, OUT_DIR / "chart_05_segment_revenue_split.png",
                     "SCHW FY2023 & FY2025 10-K Note 24, Q3 2026 10-Q Note 16, internal draft model [ASSUMPTION].")
    chart_log.append((p.name, "Company 101 / Segments", "Revenue Model / 10-K Note 24"))

    # -------------------------------------------------------------------------
    # CHART 06: Net Interest Margin (NIM) Recovery & Supplemental Funding (FHLB) Paydown
    # -------------------------------------------------------------------------
    nim_vals = [v * 100 for v in row_vals(ws_rev, 19, ann_cols)]
    iea_yld = [v * 100 for v in row_vals(ws_rev, 17, ann_cols)]
    fnd_cst = [v * 100 for v in row_vals(ws_rev, 18, ann_cols)]
    fhlb_vals = [v / 1000.0 for v in row_vals(ws_bs, 24, ann_cols)]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.bar(x, fhlb_vals, width=0.52, color=RED, alpha=0.28, label="EOP FHLB Borrowings ($B, Left)")
    ax1.set_ylabel("EOP FHLB Borrowings ($B)", fontsize=10, fontweight="bold", color=RED)
    ax1.set_ylim(0, 35)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=30, ha="right", fontsize=9)
    ax1.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, iea_yld, color=LTBLUE, linestyle="--", marker="^", linewidth=1.7, label="Avg IEA Yield (%)")
    ax2.plot(x, nim_vals, color=NAVY, marker="o", linewidth=2.5, markersize=6, label="Net Interest Margin (NIM %)")
    ax2.plot(x, fnd_cst, color=AMBER, linestyle=":", marker="v", linewidth=1.7, label="Avg Funding Cost (%)")
    for i in [0, 2, 4, 5, 6, 8, 10]:
        ax2.annotate(f"{nim_vals[i]:.2f}%", (x[i], nim_vals[i]), textcoords="offset points",
                     xytext=(0, 8), ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Yield / Cost / NIM (%)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylim(0, 4.8)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 6 - Net Interest Margin (NIM) Inflection & FHLB Paydown (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax2.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    p = finish_chart(fig, OUT_DIR / "chart_06_nim_and_fhlb_paydown.png",
                     "SCHW FY2023 & FY2025 10-Ks, Q3 2026 ER (3.04% Q3 NIM), internal draft model [ASSUMPTION].")
    chart_log.append((p.name, "Broker-Bank Balance Sheet", "Revenue Model / BS"))

    # -------------------------------------------------------------------------
    # CHART 07: Interest-Earning Asset Mix Evolution (Lending Overtakes Securities!)
    # -------------------------------------------------------------------------
    sec_tot = [(a + b) / 1000.0 for a, b in zip(row_vals(ws_bs, 10, bs_cols), row_vals(ws_bs, 11, bs_cols))]
    lend_tot = [(a + b) / 1000.0 for a, b in zip(row_vals(ws_bs, 9, bs_cols), row_vals(ws_bs, 12, bs_cols))]
    cash_seg = [(a + b) / 1000.0 for a, b in zip(row_vals(ws_bs, 6, bs_cols), row_vals(ws_bs, 7, bs_cols))]
    xb = np.arange(len(bs_lbls))

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.bar(xb, lend_tot, width=0.58, color=NAVY, label="Lending Activities (Margin + Bank Loans / PALs)")
    ax.bar(xb, sec_tot, width=0.58, bottom=lend_tot, color=LTBLUE, label="Bank Investment Portfolio (AFS + HTM Securities)")
    ax.bar(xb, cash_seg, width=0.58, bottom=[a + b for a, b in zip(lend_tot, sec_tot)], color=TEAL, label="Cash & Segregated Investments")
    ax.axvline(5.5, color="#595959", linestyle="--", linewidth=1.0)
    ax.set_xticks(xb)
    ax.set_xticklabels(bs_lbls, rotation=30, ha="right", fontsize=8.5)
    ax.set_ylabel("EOP Balance ($ Billions)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 7 - Earning Asset Mix Shift: High-Yielding Lending Surpasses Securities Portfolio", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_07_earning_asset_mix_shift.png",
                     "SCHW FY2021–FY2025 10-Ks, Q3 2026 10-Q, Fall Business Update Slide 33, internal draft model.")
    chart_log.append((p.name, "Balance Sheet Mix", "Balance Sheet / Fall Update"))

    # -------------------------------------------------------------------------
    # CHART 08: TD Bank IDA / BDA Fixed-Rate Maturity Ladder (Repricing Tailwind!)
    # -------------------------------------------------------------------------
    # Exact figures from Fall Business Update Slide 34 (as of September 30, 2026)
    tranches = ["Floating", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"]
    bda_b = [10.6, 17.6, 16.5, 0.0, 17.5, 6.0]
    bda_r = [3.65, 0.23, 1.43, np.nan, 3.25, 3.78]

    fig, ax1 = plt.subplots(figsize=(8.6, 4.6))
    xt = np.arange(len(tranches))
    cols_t = [TEAL, RED, AMBER, LTGREY, BLUE, NAVY]
    bars = ax1.bar(xt, bda_b, width=0.55, color=cols_t, alpha=0.88, label="EOP BDA Balances ($B)")
    for i, b in enumerate(bars):
        if bda_b[i] > 0:
            ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.4, f"${bda_b[i]:.1f}B",
                     ha="center", va="bottom", fontsize=9, fontweight="bold", color="#222222")
    ax1.set_ylabel("BDA Balances ($ Billions)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 23)
    ax1.set_xticks(xt)
    ax1.set_xticklabels(tranches, fontsize=10)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    valid_x = [i for i, r in enumerate(bda_r) if not np.isnan(r)]
    valid_r = [bda_r[i] for i in valid_x]
    ax2.plot(valid_x, valid_r, color="#111111", marker="D", linewidth=2.0, markersize=7, label="Net Yield (%)")
    for xi, ri in zip(valid_x, valid_r):
        ax2.annotate(f"{ri:.2f}%", (xi, ri), textcoords="offset points", xytext=(0, 9),
                     ha="center", fontsize=8.5, fontweight="bold", color="#111111")
    ax2.set_ylabel("Effective Net Yield (%)", fontsize=10, fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylim(0, 4.6)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 8 - TD Bank IDA / BDA Maturity Ladder & Upward Repricing Catalyst (Sep 30, 2026)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=False, fontsize=9)
    p = finish_chart(fig, OUT_DIR / "chart_08_bda_maturity_repricing_ladder.png",
                     "SCHW Fall Business Update Presentation Slide 34 (2026-10-15); Total BDA $68.0B, $1,479M annualized run-rate.")
    chart_log.append((p.name, "Revenue Drivers / BDA", "Fall Business Update Slide 34"))

    # -------------------------------------------------------------------------
    # CHART 09: Profitability & Scale Operating Leverage (GAAP vs Adj Pre-Tax Margin & Cost/Assets)
    # -------------------------------------------------------------------------
    gaap_ptm = [v * 100 for v in row_vals(ws_is, 30, ann_cols)]
    adj_ptm = [v * 100 for v in row_vals(ws_is, 47, ann_cols)]
    cost_bps = [v * 10000 for v in row_vals(ws_is, 26, ann_cols)]  # bps of avg client assets

    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.plot(x, adj_ptm, color=NAVY, marker="o", linewidth=2.4, label="Adjusted Pre-Tax Margin (Non-GAAP %)")
    ax1.plot(x, gaap_ptm, color=LTBLUE, marker="s", linestyle="--", linewidth=2.0, label="GAAP Pre-Tax Margin (%)")
    for i in [0, 2, 4, 5, 6, 8, 10]:
        ax1.annotate(f"{adj_ptm[i]:.1f}%", (x[i], adj_ptm[i]), textcoords="offset points",
                     xytext=(0, 7), ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.set_ylabel("Pre-Tax Profit Margin (%)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_ylim(25, 65)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=30, ha="right", fontsize=9)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.bar(x, cost_bps, width=0.45, color=TEAL, alpha=0.25, label="OpEx / Avg. Client Assets (bps, Right)")
    ax2.set_ylabel("OpEx / Avg. Client Assets (bps)", fontsize=10, fontweight="bold", color=TEAL)
    ax2.set_ylim(0, 24)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 9 - Operating Leverage: Pre-Tax Margin Expansion vs. Unit Cost Compression (bps)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    p = finish_chart(fig, OUT_DIR / "chart_09_margins_and_cost_efficiency.png",
                     "SCHW FY2023 & FY2025 10-Ks, Q3 2026 ER, internal draft model [ASSUMPTION].")
    chart_log.append((p.name, "Profitability & Margins", "Income Statement / 10-Ks"))

    # -------------------------------------------------------------------------
    # CHART 10: GAAP vs. Adjusted Diluted EPS Compounding (FY2021A–FY2031E)
    # -------------------------------------------------------------------------
    gaap_eps = row_vals(ws_is, 37, ann_cols)
    adj_eps = row_vals(ws_is, 49, ann_cols)

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    w = 0.36
    b1 = ax.bar(x - w / 2, gaap_eps, width=w, color=LTBLUE, label="GAAP Diluted EPS ($)")
    b2 = ax.bar(x + w / 2, adj_eps, width=w, color=NAVY, label="Adjusted Diluted EPS (Non-GAAP, $)")
    for i in range(len(ann_lbls)):
        ax.text(x[i] + w / 2, adj_eps[i] + 0.22, f"${adj_eps[i]:.2f}", ha="center", va="bottom",
                fontsize=8.0, fontweight="bold", color=NAVY)
    ax.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.0)
    ax.set_ylabel("Diluted EPS ($)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, max(adj_eps) * 1.18)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=30, ha="right", fontsize=9)
    ax.set_title("Figure 10 - GAAP vs. Adjusted Diluted EPS Growth Trajectory (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_10_gaap_vs_adjusted_eps.png",
                     "SCHW FY2023 & FY2025 10-Ks, Q3 2026 ER, internal draft model (FY26E–FY31E Adj EPS CAGR: 13.8%).")
    chart_log.append((p.name, "Earnings Trajectory", "Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 11: AOCI Burn-Down, TBVPS Accretion & ROTCE Trajectory
    # -------------------------------------------------------------------------
    aoci_b = [v / 1000.0 for v in row_vals(ws_bs, 31, ann_cols)]  # negative $B
    tbvps = row_vals(ws_bs, 39, ann_cols)
    rotce = [v * 100 for v in row_vals(ws_is, 52, ann_cols)]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.bar(x, aoci_b, width=0.52, color=RED, alpha=0.35, label="AOCI Unrealized Loss ($B, Left)")
    ax1.axhline(0, color="#333333", linewidth=0.9)
    ax1.set_ylabel("AOCI Unrealized Loss ($B) / TBVPS ($)", fontsize=10, fontweight="bold")
    ax1.plot(x, tbvps, color=NAVY, marker="o", linewidth=2.4, label="Tangible Book Value Per Share ($, Left)")
    for i in [0, 1, 4, 5, 6, 8, 10]:
        ax1.annotate(f"${tbvps[i]:.1f}", (x[i], tbvps[i]), textcoords="offset points",
                     xytext=(0, 7), ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.set_ylim(-26, 52)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=30, ha="right", fontsize=9)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, rotce, color=GREEN, marker="s", linestyle="--", linewidth=2.0, label="Non-GAAP ROTCE (%, Right)")
    ax2.set_ylabel("Non-GAAP ROTCE (%)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 65)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 11 - AOCI Burn-Down, TBVPS Compounding & ROTCE Trajectory (FY2021A–FY2031E)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    p = finish_chart(fig, OUT_DIR / "chart_11_aoci_tbvps_rotce.png",
                     "SCHW FY2021–FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    chart_log.append((p.name, "Capital & Balance Sheet", "Balance Sheet / IS"))

    # -------------------------------------------------------------------------
    # CHART 12: Capital Return Engine (Share Repurchases, Dividends & Adj Tier 1 Leverage)
    # -------------------------------------------------------------------------
    bb_vals = [-v / 1000.0 for v in row_vals(ws_cf, 26, ann_cols)]
    div_vals = [-v / 1000.0 for v in row_vals(ws_cf, 28, ann_cols)]
    t1lr = [v * 100 for v in row_vals(ws_bs, 44, ann_cols)]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.bar(x, div_vals, width=0.55, color=BLUE, label="Common Dividends Paid ($B)")
    ax1.bar(x, bb_vals, width=0.55, bottom=div_vals, color=NAVY, label="Common Share Repurchases ($B)")
    for i in range(len(ann_lbls)):
        tot = div_vals[i] + bb_vals[i]
        ax1.text(x[i], tot + 0.25, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.set_ylabel("Capital Returned to Common ($B)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 16)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=30, ha="right", fontsize=9)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, t1lr, color=AMBER, marker="o", linewidth=2.2, label="Adjusted Tier 1 Leverage Ratio (%, Right)")
    ax2.axhspan(6.75, 7.00, color=GREEN, alpha=0.14, label="Mgmt Target Adj. T1LR (6.75%–7.00%)")
    ax2.set_ylabel("Adjusted Tier 1 Leverage (%)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylim(2, 11.5)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 12 - Capital Return Ramp ($20B Buyback Auth.) & Adjusted Tier 1 Leverage", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    p = finish_chart(fig, OUT_DIR / "chart_12_capital_return_and_t1lr.png",
                     "SCHW FY2021–FY2025 10-Ks, Q3 2026 10-Q ($10.63B buyback remaining), internal draft model.")
    chart_log.append((p.name, "Capital Allocation", "Cash Flow / Balance Sheet"))

    # -------------------------------------------------------------------------
    # CHART 13: Annualized Revenue Sensitivity Profile (Rates, Sweep Cash, S&P 500, DATs)
    # -------------------------------------------------------------------------
    sens_lbls = [
        "+/- 25 bps Fed Funds\n(NIR + BDA)",
        "+/- $5B Bank Sweep\nCash Balances",
        "+/- 5% S&P 500\nEquity Level",
        "+/- 500K Daily\nAverage Trades",
        "+/- $5B Core\nMargin Balances",
    ]
    sens_m = [300, 200, 200, 200, 100]  # Exact Fall Update Slide 31 sensitivities scaled cleanly!

    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ys = np.arange(len(sens_lbls))
    ax.barh(ys, sens_m, height=0.52, color=NAVY, alpha=0.85, label="Annualized Revenue Impact (+ Shock)")
    ax.barh(ys, [-v for v in sens_m], height=0.52, color=RED, alpha=0.70, label="Annualized Revenue Impact (− Shock)")
    for i, v in enumerate(sens_m):
        ax.text(v + 8, i, f"+${v}M", va="center", ha="left", fontsize=9, fontweight="bold", color=NAVY)
        ax.text(-v - 8, i, f"-${v}M", va="center", ha="right", fontsize=9, fontweight="bold", color=RED)
    ax.axvline(0, color="#222222", linewidth=1.0)
    ax.set_yticks(ys)
    ax.set_yticklabels(sens_lbls, fontsize=9.5)
    ax.set_xlim(-400, 400)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax.set_xlabel("Annualized Net Revenue Impact ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 13 - Macro & Market Revenue Sensitivities (As of September 30, 2026)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_13_macro_revenue_sensitivities.png",
                     "SCHW Fall Business Update Slide 31 (2026-10-15): +/-25bps Fed Funds ~$275M NIR + $25M BDA; +/-$1B Sweep $40M; +/-1% S&P $40M; +/-100K DATs $40M.")
    chart_log.append((p.name, "Risk & Macro Sensitivities", "Fall Business Update Slide 31"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Trajectory (FY27E Adj EPS & Target Price)
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case (20%)", "Base Case (60%)", "Bull Case (20%)"]
    sc_eps = [ws_val["D26"].value, ws_val["D27"].value, ws_val["D28"].value]
    sc_px = [ws_val["F26"].value, ws_val["F27"].value, ws_val["F28"].value]
    sc_cols = [RED, NAVY, GREEN]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    xs = np.arange(3)
    b1 = ax1.bar(xs, sc_eps, width=0.52, color=sc_cols, alpha=0.88)
    for i, b in enumerate(b1):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.18, f"${sc_eps[i]:.2f}",
                 ha="center", va="bottom", fontsize=10, fontweight="bold", color=sc_cols[i])
    ax1.set_xticks(xs)
    ax1.set_xticklabels(sc_names, fontsize=9)
    ax1.set_ylabel("FY2027E Adjusted EPS ($)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 10.8)
    ax1.set_title("FY2027E Adjusted Diluted EPS", fontsize=11, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(xs, sc_px, width=0.52, color=sc_cols, alpha=0.88)
    ax2.axhline(94.06, color="#222222", linestyle="--", linewidth=1.5, label="Current Price ($94.06)")
    for i, b in enumerate(b2):
        pct = (sc_px[i] / 94.06 - 1) * 100
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 2.5, f"${sc_px[i]:.0f}\n({pct:+.1f}%)",
                 ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=sc_cols[i])
    ax2.set_xticks(xs)
    ax2.set_xticklabels(sc_names, fontsize=9)
    ax2.set_ylabel("Blended 12M Target Price ($)", fontsize=10, fontweight="bold")
    ax2.set_ylim(0, 175)
    ax2.set_title("Blended 12-Month Target Price", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Outcomes (Prob.-Weighted EV: $112.60)", fontsize=12, fontweight="bold", y=0.99)
    p = finish_chart(fig, OUT_DIR / "chart_14_scenario_comparison.png",
                     "Internal draft financial model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    chart_log.append((p.name, "Scenario Analysis", "Scenarios / Valuation Summary"))

    # -------------------------------------------------------------------------
    # CHART 15: Peer Comparison — Pre-Tax Margin vs. Forward P/E (Valuation Disconnect!)
    # -------------------------------------------------------------------------
    tickers_c = []
    ptm_c = []
    fpe_c = []
    mcap_c = []
    for r in list(range(6, 13)) + [20]:
        tkr = ws_cc.cell(r, 2).value
        ptm = float(ws_cc.cell(r, 7).value) * 100
        fpe_row = 38 if r == 20 else (r + 18)
        fpe = float(ws_cc.cell(fpe_row, 7).value)
        mc = float(ws_cc.cell(r, 4).value) / 1000.0
        tickers_c.append(tkr)
        ptm_c.append(ptm)
        fpe_c.append(fpe)
        mcap_c.append(mc)

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for i, tkr in enumerate(tickers_c):
        is_schw = (tkr == "SCHW")
        ax.scatter(ptm_c[i], fpe_c[i], s=max(120, mcap_c[i] * 2.5),
                   color=RED if is_schw else NAVY, alpha=0.88 if is_schw else 0.72,
                   edgecolors="black" if is_schw else "white", linewidths=1.5)
        dx, dy = (1.2, 0.7) if tkr != "SCHW" else (-6.5, 1.3)
        if tkr == "AMP":
            dx, dy = (1.2, -1.3)
        ax.annotate(f"{tkr}\n({fpe_c[i]:.1f}x)", (ptm_c[i], fpe_c[i]),
                    xytext=(ptm_c[i] + dx, fpe_c[i] + dy),
                    fontsize=9.5 if is_schw else 8.8,
                    fontweight="bold" if is_schw else "normal",
                    color=RED if is_schw else "#222222")
    # Trendline across peers (excl SCHW)
    z = np.polyfit(ptm_c[:-1], fpe_c[:-1], 1)
    x_line = np.linspace(5, 56, 50)
    ax.plot(x_line, np.poly1d(z)(x_line), color=GREY, linestyle="--", linewidth=1.3, label="Peer Regression Trend (Pre-Tax Margin vs. Fwd P/E)")
    ax.set_xlabel("LTM Pre-Tax Profit Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("Forward NTM P/E Multiple (x)", fontsize=10, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.0fx"))
    ax.set_xlim(4, 60)
    ax.set_ylim(6, 27)
    ax.set_title("Figure 15 - Peer Benchmarking: Pre-Tax Margin vs. Forward P/E (Bubble = Market Cap)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_15_peer_margin_vs_pe_scatter.png",
                     "Yahoo Finance & latest SEC filings (as of 2026-11-27); SCHW Fwd P/E based on model FY27E Adj EPS ($7.68).")
    chart_log.append((p.name, "Comparable Companies", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 16: Peer Valuation Bar Chart (Forward P/E & P/TBV Comparison)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    # Sort by Fwd P/E desc
    order = np.argsort(fpe_c)[::-1]
    t_ord = [tickers_c[i] for i in order]
    f_ord = [fpe_c[i] for i in order]
    c_ord = [RED if t == "SCHW" else NAVY for t in t_ord]
    y1 = np.arange(len(t_ord))
    ax1.barh(y1, f_ord, height=0.58, color=c_ord, alpha=0.86)
    ax1.axvline(ws_cc["G34"].value, color=AMBER, linestyle="--", linewidth=1.5, label=f"Peer Median ({ws_cc['G34'].value:.1f}x)")
    for i, v in enumerate(f_ord):
        ax1.text(v + 0.35, i, f"{v:.1f}x", va="center", fontsize=8.8, fontweight="bold" if t_ord[i] == "SCHW" else "normal")
    ax1.set_yticks(y1)
    ax1.set_yticklabels(t_ord, fontsize=9.5, fontweight="bold")
    ax1.invert_yaxis()
    ax1.set_xlim(0, 28)
    ax1.set_title("Forward P/E (NTM)", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # P/TBV (exclude LPLA NM)
    ptbv_pairs = []
    for r in list(range(6, 13)) + [20]:
        tkr = ws_cc.cell(r, 2).value
        fpe_row = 38 if r == 20 else (r + 18)
        val = ws_cc.cell(fpe_row, 8).value
        if isinstance(val, (int, float)):
            ptbv_pairs.append((tkr, float(val)))
    ptbv_pairs.sort(key=lambda z: z[1], reverse=True)
    t2 = [z[0] for z in ptbv_pairs]
    v2 = [z[1] for z in ptbv_pairs]
    c2 = [RED if t == "SCHW" else BLUE for t in t2]
    y2 = np.arange(len(t2))
    ax2.barh(y2, v2, height=0.58, color=c2, alpha=0.86)
    ax2.axvline(ws_cc["H34"].value, color=AMBER, linestyle="--", linewidth=1.5, label=f"Peer Median ({ws_cc['H34'].value:.2f}x)")
    for i, v in enumerate(v2):
        ax2.text(v + 0.15, i, f"{v:.2f}x", va="center", fontsize=8.8, fontweight="bold" if t2[i] == "SCHW" else "normal")
    ax2.set_yticks(y2)
    ax2.set_yticklabels(t2, fontsize=9.5, fontweight="bold")
    ax2.invert_yaxis()
    ax2.set_xlim(0, 10.5)
    ax2.set_title("Price / Tangible Book Value (P/TBV)", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 16 - Peer Group Trading Multiples Comparison (As of 2026-11-27)", fontsize=12, fontweight="bold", y=0.99)
    p = finish_chart(fig, OUT_DIR / "chart_16_peer_multiples_bar.png",
                     "Yahoo Finance & SEC filings as of 2026-11-27; LPLA excluded from P/TBV due to negative TBV (M&A goodwill).")
    chart_log.append((p.name, "Comparable Companies", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (Float-Formatted!)
    # -------------------------------------------------------------------------
    ke_axis = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(74, 79)]
    tg_axis = [float(ws_dcf.cell(73, c).value) * 100 for c in range(3, 8)]
    mat = np.zeros((5, 5), dtype=float)
    for ir, r in enumerate(range(74, 79)):
        for ic, c in enumerate(range(3, 8)):
            mat[ir, ic] = float(ws_dcf.cell(r, c).value)

    df_hm = pd.DataFrame(
        mat,
        index=[f"{w:.2f}%" for w in ke_axis],
        columns=[f"{g:.2f}%" for g in tg_axis]
    )
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=94.06,
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=0.8, linecolor="white", ax=ax,
        annot_kws={"size": 10, "weight": "bold"}
    )
    # Highlight center base cell (2,2) with thick dark navy rectangle
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Cost of Equity (Ke)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 17 - Excess-Capital DCF Sensitivity Heatmap ($/Share; Base = $120.07)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    p = finish_chart(fig, OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png",
                     "Internal draft DCF model (DCF!B73:G78); Base Case Ke = 9.93%, Terminal g = 3.00%, Current Price = $94.06.")
    chart_log.append((p.name, "Valuation — DCF (Core)", "DCF Tab 5x5 Sensitivity"))

    # -------------------------------------------------------------------------
    # CHART 29: Excess-Capital DCF Value Bridge Waterfall ($B)
    # -------------------------------------------------------------------------
    pv_yrs = [float(ws_dcf.cell(40, c).value) / 1000.0 for c in range(3, 8)]  # FY27E..FY31E
    pv_tv = float(ws_dcf["C52"].value) / 1000.0
    tot_eq = float(ws_dcf["C56"].value) / 1000.0

    wf_lbls = ["FY27E\nPV CF", "FY28E\nPV CF", "FY29E\nPV CF", "FY30E\nPV CF", "FY31E\nPV CF", "PV of Terminal\nValue (73.8%)", "Implied Common\nEquity Value"]
    wf_vals = pv_yrs + [pv_tv, tot_eq]
    bottoms = [0.0]
    for v in pv_yrs:
        bottoms.append(bottoms[-1] + v)
    bottoms.append(0.0)  # Total bar starts at 0
    wf_cols = [LTBLUE] * 5 + [BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    xw = np.arange(len(wf_lbls))
    for i in range(len(wf_lbls)):
        ax.bar(xw[i], wf_vals[i], bottom=bottoms[i], width=0.58, color=wf_cols[i], alpha=0.90)
        y_top = bottoms[i] + wf_vals[i]
        lbl_str = f"${wf_vals[i]:.1f}B" if i < 6 else f"${wf_vals[i]:.1f}B\n(${ws_dcf['C58'].value:.2f}/sh)"
        ax.text(xw[i], y_top + 3.0, lbl_str, ha="center", va="bottom",
                fontsize=8.5, fontweight="bold", color=NAVY if i == 6 else "#222222")
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_lbls, fontsize=8.8)
    ax.set_ylabel("Present Value ($ Billions)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(0, tot_eq * 1.18)
    ax.set_title("Figure 18 - Excess-Capital DCF Present Value Bridge ($B & Per Share)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_29_dcf_value_bridge_waterfall.png",
                     "Internal draft DCF model (DCF tab); Ke = 9.93%, g = 3.00%, 1,740.0M TSM diluted shares.")
    chart_log.append((p.name, "Valuation — DCF Bridge", "DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [
        ("Blended 12M Target\n(40% P/E / 35% DCF / 25% P/TBV)", 12, NAVY),
        ("Forward Adjusted P/E\n(FY27E $7.68 × 13.5x–16.5x)", 6, BLUE),
        ("Excess-Capital DCF\n(Perpetuity, ±50bps Ke & g)", 7, TEAL),
        ("P/TBV vs. ROTCE\n(FY27E TBVPS × 4.40x–5.40x)", 8, GREEN),
        ("DCF Exit P/E Cross-Check\n(FY31E NI × 14.0x–16.0x)", 9, LTBLUE),
        ("Broad Peer NTM P/E\n(25th–75th Pct, incl. IBDs)", 10, AMBER),
        ("52-Week NYSE Trading Range\n(Market Reference)", 11, GREY),
    ]
    methods_ff = [x[0] for x in ff_rows]
    lows_ff = [float(ws_val.cell(x[1], 2).value) for x in ff_rows]
    bases_ff = [float(ws_val.cell(x[1], 3).value) for x in ff_rows]
    highs_ff = [float(ws_val.cell(x[1], 4).value) for x in ff_rows]
    cols_ff = [x[2] for x in ff_rows]

    cur_px = float(ws_val["C15"].value)
    tgt_px = float(ws_val["C16"].value)

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    yf_pos = np.arange(len(methods_ff))
    for i in range(len(methods_ff)):
        ax.barh(i, highs_ff[i] - lows_ff[i], left=lows_ff[i], height=0.52, color=cols_ff[i], alpha=0.84)
        ax.plot(bases_ff[i], i, marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=5)
        ax.text(lows_ff[i] - 1.5, i, f"${lows_ff[i]:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(highs_ff[i] + 1.5, i, f"${highs_ff[i]:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(cur_px, color=RED, linestyle="--", linewidth=2.0, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color="#111111", linestyle="-", linewidth=2.0, label=f"12M Target Price: ${tgt_px:.2f} (+21.2%)")
    ax.set_xlim(52, 154)
    ax.set_yticks(yf_pos)
    ax.set_yticklabels(methods_ff, fontsize=9.0, fontweight="bold")
    ax.invert_yaxis()
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 - Valuation Football Field & Target Price Triangulation", fontsize=12, fontweight="bold", pad=28)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.10), ncol=2, frameon=True, facecolor="white", framealpha=0.92, fontsize=8.6)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    p = finish_chart(fig, OUT_DIR / "chart_32_valuation_football_field.png",
                     "Internal draft financial model (Valuation Summary tab); white diamonds mark Base Case midpoints.")
    chart_log.append((p.name, "Valuation Summary (Core)", "Valuation Summary Tab"))

    # -------------------------------------------------------------------------
    # Verify ALL generated PNGs via Pillow & Write chart_index.txt
    # -------------------------------------------------------------------------
    idx_lines = [
        "THE CHARLES SCHWAB CORPORATION (NYSE / TXSE: SCHW) — CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 92,
        f"Total Charts Generated: {len(chart_log)}",
        "",
        "GENERATED CHARTS:",
    ]
    for i, (fname, sect, src) in enumerate(chart_log, start=1):
        fp = OUT_DIR / fname
        with Image.open(fp) as im:
            w_px, h_px = im.size
        kb = fp.stat().st_size / 1024.0
        idx_lines.append(f"  {i:02d}. {fname:46s} | {sect:28s} | {w_px}x{h_px}px ({kb:5.1f} KB) | {src}")

    idx_lines += [
        "",
        "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION POLICY):",
        "  - Revenue by Geography (catalog chart_04_revenue_by_geography): OMITTED. Per SCHW FY2025 Form 10-K Note 24,",
        "    substantially all (>95%) of Schwab's revenues and assets are U.S. domestic; international revenue is not",
        "    disaggregated. Replaced as Core Priority chart_04 by Total Client Assets & Core NNA (SCHW's #1 operating driver).",
        "  - Working Capital DSO/DIO/DPO & Industrial EV/EBITDA Comps: OMITTED / ADAPTED. Industrial working-capital and",
        "    EV/EBITDA ratios are economically non-meaningful for a chartered broker-bank; replaced with NIM/FHLB paydown,",
        "    Earning Asset Mix Shift, TD Bank BDA Repricing Ladder, AOCI/TBVPS/ROTCE, Capital Return/T1LR, and P/E & P/TBV.",
        "  - Customer Cohort Retention & Private Funding Rounds: OMITTED. Not disclosed in public SEC filings.",
    ]

    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Successfully generated and verified {len(chart_log)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
