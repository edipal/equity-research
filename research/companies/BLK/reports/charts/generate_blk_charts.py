#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Generator for BlackRock, Inc. (NYSE: BLK)
Reads cached values dynamically from BLK_Financial_Model_2026-11-28.xlsx (data_only=True)
and market CSVs (BLK_price_5y.csv, SPY_price_5y.csv), saving 20 PNG charts + chart_index.txt
to research/companies/BLK/reports/charts/.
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

ROOT = Path("research/companies/BLK")
MODEL_PATH = ROOT / "models/BLK_Financial_Model_2026-11-28.xlsx"
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional palette & typography (Carlito is metric-compatible with Calibri on Linux)
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
GOLD = "#BF9000"
PURPLE = "#7030A0"


def save_fig(fig, fname, source_text):
    fig.text(0.06, 0.012, f"Source: {source_text}", fontsize=8.2, style="italic", color="#595959")
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def clean_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.35, linestyle="--")
    ax.grid(axis="x", visible=False)


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns (exclude LTM Q3 26 col 8 for clean annual time-series charts: cols 3..7 = FY21-25, cols 9..14 = FY26E-31E)
    ann_cols = [3, 4, 5, 6, 7, 9, 10, 11, 12, 13, 14]
    years = [ws_is.cell(4, c).value for c in ann_cols]  # 11 annual periods: FY21A..FY25A, FY26E..FY31E
    split_x = 4.5  # vertical dashed line between FY2025A (idx 4) and FY2026E (idx 5)

    def get_row(ws, r, cols=ann_cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    generated = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (2Y BLK vs S&P 500 Rebased + 200-DMA & Target)
    # -------------------------------------------------------------------------
    blk_df = pd.read_csv(DATA_DIR / "BLK_price_5y.csv", index_col=0, parse_dates=True)
    spy_df = pd.read_csv(DATA_DIR / "SPY_price_5y.csv", index_col=0, parse_dates=True)
    blk_df.index = pd.to_datetime(blk_df.index, utc=True).tz_localize(None)
    spy_df.index = pd.to_datetime(spy_df.index, utc=True).tz_localize(None)
    cutoff = blk_df.index.max() - pd.Timedelta(days=730)
    b2 = blk_df[blk_df.index >= cutoff]["Close"].copy()
    s2 = spy_df[spy_df.index >= cutoff]["Close"].reindex(b2.index).ffill()
    s2_rebased = s2 / s2.iloc[0] * b2.iloc[0]
    dma200 = blk_df["Close"].rolling(200).mean().reindex(b2.index)

    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.plot(b2.index, b2.values, color=NAVY, lw=2.2, label=f"BLK Close (${b2.iloc[-1]:,.2f})")
    ax.plot(b2.index, s2_rebased.values, color=GREY, lw=1.4, ls="--", label="S&P 500 (Rebased to BLK)")
    ax.plot(b2.index, dma200.values, color=ORANGE, lw=1.2, ls=":", label="BLK 200-Day Moving Avg")
    ax.axhline(1200.0, color=GREEN, lw=1.5, ls="-.", label="12M Price Target ($1,200.00)")
    ax.set_title("Figure 1 - BlackRock (BLK) 2-Year Share Price Performance vs. S&P 500", fontsize=12.5, fontweight="bold", pad=10)
    ax.set_ylabel("Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    clean_ax(ax)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.8)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily adjusted closing prices through 2026-11-27; internal draft target.")
    generated.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Yahoo Finance daily closing prices (2024-11 to 2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Total GAAP Revenue & YoY Growth (%)
    # -------------------------------------------------------------------------
    rev_tot = get_row(ws_is, 11)
    rev_g = [None] + [(rev_tot[i] / rev_tot[i - 1] - 1) * 100 for i in range(1, len(rev_tot))]
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    x = np.arange(len(years))
    colors_bar = [NAVY if i <= 4 else LTBLUE for i in range(len(years))]
    bars = ax1.bar(x, [v / 1000 for v in rev_tot], width=0.58, color=colors_bar, alpha=0.9, label="Total GAAP Revenue ($B)")
    ax1.axvline(split_x, color=GREY, ls="--", lw=1.1)
    ax1.text(split_x + 0.12, max(rev_tot) / 1000 * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.8, color=GREY, style="italic")
    for idx_b, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.6, f"${rev_tot[idx_b]/1000:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, rotation=30, ha="right")
    ax1.set_ylabel("Total Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, max(rev_tot) / 1000 * 1.18)
    clean_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.0, ms=5, label="YoY Revenue Growth (%)")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.set_ylim(-15, 32)
    ax1.set_title("Figure 2 - BlackRock Total GAAP Revenue ($B) & YoY Growth (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    save_fig(fig, "chart_02_revenue_and_growth.png", "BlackRock FY2023 & FY2025 Form 10-Ks, Q3 2026 Form 10-Q; FY2026E–FY2031E internal model [ASSUMPTION].")
    generated.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Income Statement (FY2021A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Stream — Stacked Area
    # -------------------------------------------------------------------------
    base_tot = get_row(ws_rev, 23)
    pm_base = get_row(ws_rev, 22)
    core_base = [base_tot[i] - pm_base[i] for i in range(len(years))]
    perf_fee = get_row(ws_rev, 24)
    tech_rev = get_row(ws_rev, 25)
    dist_adv = [get_row(ws_rev, 26)[i] + get_row(ws_rev, 27)[i] for i in range(len(years))]

    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.stackplot(
        x,
        [v / 1000 for v in core_base],
        [v / 1000 for v in pm_base],
        [v / 1000 for v in tech_rev],
        [v / 1000 for v in perf_fee],
        [v / 1000 for v in dist_adv],
        labels=[
            "Core Base Fees & Sec Lending (Public/ETFs/Cash)",
            "Private Markets Base Fees (GIP + HPS + Legacy)",
            "Technology Services & Subscription (Aladdin + Preqin)",
            "Investment Advisory Performance Fees",
            "Distribution, Advisory & Other",
        ],
        colors=[NAVY, ORANGE, GREEN, GOLD, "#A5A5A5"],
        alpha=0.90,
    )
    ax.axvline(split_x, color="white", ls="--", lw=1.4)
    ax.text(split_x + 0.15, max(rev_tot) / 1000 * 0.92, "Projected ->", fontsize=9, color="#333333", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 - Revenue Mix by Stream (FY2021A–FY2031E): Private Markets & Tech Scaling", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "BlackRock FY2023/FY2025 10-Ks, Q3 2026 10-Q; internal Revenue Model [ASSUMPTION].")
    generated.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis [CORE]", "Revenue Model Tab (FY2021A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar
    # -------------------------------------------------------------------------
    amer = [v / 1000 for v in get_row(ws_rev, 34)]
    emea = [v / 1000 for v in get_row(ws_rev, 35)]
    apac = [v / 1000 for v in get_row(ws_rev, 36)]

    fig, ax = plt.subplots(figsize=(9, 5.0))
    b1 = np.array(amer)
    b2 = np.array(emea)
    b3 = np.array(apac)
    ax.bar(x, b1, width=0.60, color=NAVY, label="Americas (65.9% FY25)")
    ax.bar(x, b2, width=0.60, bottom=b1, color=LTBLUE, label="Europe / EMEA (29.6% FY25)")
    ax.bar(x, b3, width=0.60, bottom=b1 + b2, color=GREEN, label="Asia-Pacific (4.5% FY25)")
    ax.axvline(split_x, color=GREY, ls="--", lw=1.1)
    for idx_b in range(len(years)):
        tot_b = b1[idx_b] + b2[idx_b] + b3[idx_b]
        ax.text(idx_b, tot_b + 0.5, f"${tot_b:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(b1 + b2 + b3) * 1.15)
    ax.set_title("Figure 4 - Revenue by Geographic Region (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "BlackRock FY2023/FY2025 10-K Note 25, Q3 2026 10-Q Note 18; internal Revenue Model [ASSUMPTION].")
    generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis [CORE]", "Revenue Model Geographic Footnote (FY2021A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 05: Ending AUM by Product Type ($ Trillions)
    # -------------------------------------------------------------------------
    eq = np.array(get_row(ws_rev, 6)) / 1000
    fi = np.array(get_row(ws_rev, 7)) / 1000
    ma = np.array(get_row(ws_rev, 8)) / 1000
    alts = (np.array(get_row(ws_rev, 9)) + np.array(get_row(ws_rev, 10))) / 1000
    other_aum = (np.array(get_row(ws_rev, 11)) + np.array(get_row(ws_rev, 12)) + np.array(get_row(ws_rev, 13))) / 1000

    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.bar(x, eq, width=0.6, color=NAVY, label="Equity")
    ax.bar(x, fi, width=0.6, bottom=eq, color=BLUE, label="Fixed Income")
    ax.bar(x, ma, width=0.6, bottom=eq + fi, color=LTBLUE, label="Multi-Asset")
    ax.bar(x, alts, width=0.6, bottom=eq + fi + ma, color=ORANGE, label="Alternatives (Private + Liquid)")
    ax.bar(x, other_aum, width=0.6, bottom=eq + fi + ma + alts, color="#A5A5A5", label="Cash, Digital Assets & Commodities")
    ax.axvline(split_x, color=GREY, ls="--", lw=1.1)
    tot_aum = eq + fi + ma + alts + other_aum
    for i in range(len(years)):
        ax.text(i, tot_aum[i] + 0.3, f"${tot_aum[i]:.1f}T", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Ending AUM ($ Trillions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(tot_aum) * 1.15)
    ax.set_title("Figure 5 - Ending Assets Under Management (AUM) by Product Class (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    clean_ax(ax)
    save_fig(fig, "chart_05_aum_by_product_stacked_bar.png", "BlackRock FY2025 Form 10-K Table 8, Q3 2026 Earnings Release; internal Revenue Model [ASSUMPTION].")
    generated.append(("chart_05_aum_by_product_stacked_bar.png", "Company Overview / Financials", "Revenue Model AUM Roll-Forward"))

    # -------------------------------------------------------------------------
    # CHART 06: Q3 2026 AUM Share vs. Base-Fee Revenue Share (Fee-Rate Asymmetry!)
    # -------------------------------------------------------------------------
    cats = ["Equity\n(All)", "Fixed\nIncome", "Multi-\nAsset", "Private\nMarkets", "Liquid\nAlts", "Cash\nMgmt", "Digital &\nComm."]
    aum_sh = [58.0, 21.7, 8.6, 2.2, 0.8, 7.1, 1.6]
    fee_sh = [51.0, 18.5, 7.1, 11.1, 4.0, 5.9, 2.5]
    xc = np.arange(len(cats))
    fig, ax = plt.subplots(figsize=(9, 4.6))
    w = 0.36
    b_a = ax.bar(xc - w / 2, aum_sh, w, color=LTBLUE, label="% of Total AUM ($15.49T)")
    b_f = ax.bar(xc + w / 2, fee_sh, w, color=NAVY, label="% of Base Fees & Sec Lending ($6,036M Q3 26)")
    for b in b_a:
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.8, f"{b.get_height():.1f}%", ha="center", fontsize=8.2)
    for b in b_f:
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.8, f"{b.get_height():.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.annotate("5.0x Fee Punch:\n2.2% AUM = 11.1% Fees\n(~80 bps rate)", xy=(3 + w / 2, 11.5), xytext=(3.4, 34),
                arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.5), fontsize=8.8, fontweight="bold", color=ORANGE,
                bbox=dict(boxstyle="round,pad=0.3", fc="#FFF2CC", ec=ORANGE))
    ax.set_xticks(xc)
    ax.set_xticklabels(cats)
    ax.set_ylabel("Share of Total (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 68)
    ax.set_title("Figure 6 - Q3 2026 AUM Share vs. Base-Fee Revenue Share: The Private-Markets Multiplier", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_06_aum_vs_base_fees_mix.png", "BlackRock Q3 2026 Earnings Release (Table 4), filed October 14, 2026.")
    generated.append(("chart_06_aum_vs_base_fees_mix.png", "Products & Business Model", "Q3 2026 Earnings Release Table 4"))

    # -------------------------------------------------------------------------
    # CHART 07: Net Inflows ($B) & Blended Effective Base Fee Rate (bps)
    # -------------------------------------------------------------------------
    flows = get_row(ws_rev, 17)
    bps = get_row(ws_rev, 30)
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    bars = ax1.bar(x, flows, width=0.56, color=[GREEN if i <= 4 else "#70AD47" for i in range(len(years))], alpha=0.88, label="Total Net Inflows ($B)")
    ax1.axvline(split_x, color=GREY, ls="--", lw=1.1)
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 18, f"${flows[i]:.0f}B", ha="center", fontsize=8.0, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, rotation=30, ha="right")
    ax1.set_ylabel("Annual Net Inflows ($ Billions)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, max(flows) * 1.22)
    clean_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, bps, color=NAVY, marker="s", lw=2.2, ms=5.5, label="Blended Base Fee Rate (bps)")
    ax2.set_ylabel("Blended Base Fee Rate (bps)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_ylim(12.0, 18.0)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 7 - Annual Net Inflows ($B) & Resilient Blended Base-Fee Rate (bps)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    save_fig(fig, "chart_07_net_inflows_and_organic_growth.png", "BlackRock FY2023/FY2025 10-Ks, Q3 2026 ER ($869B LTM inflows); internal Revenue Model [ASSUMPTION].")
    generated.append(("chart_07_net_inflows_and_organic_growth.png", "Financial Analysis", "Revenue Model Net Flows & Fee Rate"))

    # -------------------------------------------------------------------------
    # CHART 08: Private Markets Scaling (FY21A-FY31E) + Q3 2026 Vertical Split
    # -------------------------------------------------------------------------
    pm_aum = get_row(ws_rev, 9)
    fig, (axL, axR) = plt.subplots(1, 2, figsize=(9.6, 4.6), gridspec_kw={"width_ratios": [1.55, 1.0]})
    axL.bar(x, pm_aum, width=0.58, color=[ORANGE if i <= 4 else "#F4B183" for i in range(len(years))])
    axL.axvline(split_x, color=GREY, ls="--", lw=1.1)
    for i in [0, 3, 4, 5, 9, 10]:
        axL.text(i, pm_aum[i] + 15, f"${pm_aum[i]:.0f}B", ha="center", fontsize=8.0, fontweight="bold")
    axL.set_xticks(x)
    axL.set_xticklabels(years, rotation=35, ha="right", fontsize=8.5)
    axL.set_ylabel("Private Markets AUM ($B)", fontsize=10, fontweight="bold")
    axL.set_title("Private Markets AUM Trajectory ($B)", fontsize=11, fontweight="bold")
    axL.set_ylim(0, max(pm_aum) * 1.18)
    clean_ax(axL)

    pm_verts = ["Private Credit\n(HPS + BLK)", "Infrastructure\n(GIP + BLK)", "Private\nEquity", "Real Estate\n(incl. ElmTree)", "Multi-\nAlts"]
    pm_vals = [152.3, 119.8, 31.0, 22.6, 10.3]
    y_p = np.arange(len(pm_verts))
    axR.barh(y_p, pm_vals, color=[NAVY, ORANGE, BLUE, GREEN, GREY], height=0.58)
    for i, v in enumerate(pm_vals):
        axR.text(v + 3, i, f"${v:.1f}B ({v/336.0*100:.0f}%)", va="center", fontsize=8.4, fontweight="bold")
    axR.set_yticks(y_p)
    axR.set_yticklabels(pm_verts, fontsize=8.8)
    axR.invert_yaxis()
    axR.set_xlim(0, 225)
    axR.set_xlabel("Q3 2026 Fee-Paying AUM ($B)", fontsize=9.5, fontweight="bold")
    axR.set_title("Q3 2026 Mix ($336.0B Total)", fontsize=11, fontweight="bold")
    axR.spines["top"].set_visible(False)
    axR.spines["right"].set_visible(False)
    axR.grid(axis="x", alpha=0.3, ls="--")
    fig.suptitle("Figure 8 - Private Markets Transformation: GIP & HPS Scale Trajectory", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_08_private_markets_growth.png", "BlackRock FY2025 10-K, Q3 2026 Earnings Release Table 9; internal model [ASSUMPTION].")
    generated.append(("chart_08_private_markets_growth.png", "Products & Strategy", "Revenue Model & Q3 2026 ER Table 9"))

    # -------------------------------------------------------------------------
    # CHART 09: Technology Services & Subscription Revenue (Aladdin + Preqin)
    # -------------------------------------------------------------------------
    tech_pct = [tech_rev[i] / rev_tot[i] * 100 for i in range(len(years))]
    fig, ax1 = plt.subplots(figsize=(9, 4.6))
    bars = ax1.bar(x, tech_rev, width=0.56, color=[GREEN if i <= 4 else "#A9D18E" for i in range(len(years))], label="Technology Services & Subscription Rev ($M)")
    ax1.axvline(split_x, color=GREY, ls="--", lw=1.1)
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 70, f"${tech_rev[i]:,.0f}M", ha="center", fontsize=7.8, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, rotation=30, ha="right")
    ax1.set_ylabel("Technology Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, max(tech_rev) * 1.2)
    clean_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, tech_pct, color=NAVY, marker="o", lw=2.0, label="% of Total GAAP Revenue")
    ax2.set_ylabel("% of Total Revenue", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylim(5.0, 12.0)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 9 - Technology Services & Subscription Revenue (Aladdin + eFront + Preqin)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    save_fig(fig, "chart_09_technology_services_trajectory.png", "BlackRock FY2023/FY2025 10-Ks (FY25 incl. ~$210M Preqin); internal Revenue Model [ASSUMPTION].")
    generated.append(("chart_09_technology_services_trajectory.png", "Products & Technology", "Revenue Model Tech Services Line"))

    # -------------------------------------------------------------------------
    # CHART 10: GAAP vs. As-Adjusted Operating Margin & GAAP EBITDA Margin
    # -------------------------------------------------------------------------
    gaap_om = [v * 100 for v in get_row(ws_is, 25)]
    adj_om  = [v * 100 for v in get_row(ws_is, 49)]
    eb_m    = [v * 100 for v in get_row(ws_is, 46)]

    fig, ax = plt.subplots(figsize=(9, 4.7))
    ax.plot(x, adj_om, color=NAVY, marker="o", lw=2.4, ms=6, label="As-Adjusted Operating Margin (%)")
    ax.plot(x, eb_m, color=GREEN, marker="s", lw=2.0, ms=5, ls="--", label="GAAP EBITDA Margin (%)")
    ax.plot(x, gaap_om, color=ORANGE, marker="^", lw=2.0, ms=5.5, label="GAAP Operating Margin (depressed FY25 by M&A amort/contingent)")
    ax.axvline(split_x, color=GREY, ls="--", lw=1.1)
    for i in [0, 4, 5, 10]:
        ax.text(i, adj_om[i] + 1.0, f"{adj_om[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(i, gaap_om[i] - 2.3, f"{gaap_om[i]:.1f}%", ha="center", fontsize=8.0, color=ORANGE)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Margin (%)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(24, 54)
    ax.set_title("Figure 10 - GAAP vs. As-Adjusted Operating Margin & EBITDA Margin Evolution", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    clean_ax(ax)
    save_fig(fig, "chart_10_gaap_vs_adjusted_margins.png", "BlackRock SEC Filings & Earnings Releases; FY2026E–FY2031E internal Income Statement [ASSUMPTION].")
    generated.append(("chart_10_gaap_vs_adjusted_margins.png", "Financial Analysis", "Income Statement Margins"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP vs. As-Adjusted Diluted EPS & Dividends per Share
    # -------------------------------------------------------------------------
    gaap_eps = get_row(ws_is, 42)
    adj_eps  = get_row(ws_is, 51)
    dps      = get_row(ws_is, 43)

    fig, ax = plt.subplots(figsize=(9, 4.7))
    w = 0.36
    ax.bar(x - w / 2, gaap_eps, w, color=LTBLUE, label="GAAP Diluted EPS ($)")
    ax.bar(x + w / 2, adj_eps, w, color=NAVY, label="As-Adjusted Diluted EPS ($)")
    ax.plot(x, dps, color=GREEN, marker="D", lw=2.2, ms=5.5, label="Annual Dividends Declared per Share ($)")
    ax.axvline(split_x, color=GREY, ls="--", lw=1.1)
    for i in [0, 4, 5, 6, 10]:
        ax.text(i + w / 2, adj_eps[i] + 1.8, f"${adj_eps[i]:.2f}", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Per-Share ($)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, max(adj_eps) * 1.18)
    ax.set_title("Figure 11 - Diluted EPS (GAAP vs. As-Adjusted) & Dividend Growth Trajectory", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_11_eps_trajectory_and_dividends.png", "BlackRock SEC Filings (incl. Subco Units from Q3 2025); internal model [ASSUMPTION].")
    generated.append(("chart_11_eps_trajectory_and_dividends.png", "Financial Analysis", "Income Statement EPS & DPS"))

    # -------------------------------------------------------------------------
    # CHART 12: Corporate Levered FCF (Excl. CIPs) vs. Capital Return
    # -------------------------------------------------------------------------
    fcf = [v / 1000 for v in get_row(ws_cf, 33)]
    divs = [-v / 1000 for v in get_row(ws_cf, 23)]
    buyb = [-v / 1000 for v in get_row(ws_cf, 24)]

    fig, ax = plt.subplots(figsize=(9, 4.7))
    w = 0.38
    ax.bar(x - w / 2, fcf, w, color=NAVY, label="Corporate Levered FCF Excl. CIPs ($B)")
    ax.bar(x + w / 2, divs, w, color=GREEN, label="Dividends & Subco Distributions ($B)")
    ax.bar(x + w / 2, buyb, w, bottom=divs, color=ORANGE, label="Share & Subco Unit Repurchases ($B)")
    ax.axvline(split_x, color=GREY, ls="--", lw=1.1)
    for i in [0, 4, 5, 10]:
        ax.text(i - w / 2, fcf[i] + 0.3, f"${fcf[i]:.1f}B", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(fcf) * 1.18)
    ax.set_title("Figure 12 - Corporate Free Cash Flow (Excl. CIPs) vs. Shareholder Capital Returns", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_12_corporate_fcf_and_capital_return.png", "BlackRock FY2023/FY2025 10-K & Q3 2026 10-Q (Cash Flows Excl. CIPs); internal Cash Flow Statement [ASSUMPTION].")
    generated.append(("chart_12_corporate_fcf_and_capital_return.png", "Cash Flow & Capital Allocation", "Cash Flow Statement Tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Corporate Debt Maturity Schedule (Q3 2026 10-Q Table 41) & Liquidity
    # -------------------------------------------------------------------------
    mat_yrs = ["2027", "2029", "2030", "2031", "2032", "2033", "2034", "2035", "2054", "2055"]
    mat_amt = [1500, 1500, 1000, 1250, 1000, 1250, 1000, 1636, 1500, 1200]  # Total = $12,836M face value exact per Q3 26 10-Q T41!
    fig, (axL, axR) = plt.subplots(1, 2, figsize=(9.6, 4.4), gridspec_kw={"width_ratios": [1.5, 1.0]})
    xm = np.arange(len(mat_yrs))
    axL.bar(xm, mat_amt, color=NAVY, width=0.58)
    for i, v in enumerate(mat_amt):
        axL.text(i, v + 35, f"${v:,}", ha="center", fontsize=7.8, fontweight="bold")
    axL.set_xticks(xm)
    axL.set_xticklabels(mat_yrs, rotation=30)
    axL.set_ylabel("Principal Maturity ($M)", fontsize=10, fontweight="bold")
    axL.set_ylim(0, 2000)
    axL.set_title("Corporate Debt Maturity Ladder ($12.84B Par)", fontsize=11, fontweight="bold")
    clean_ax(axL)

    liq_lbls = ["Corp Cash\n(Ex-CIPs)", "Economic Seed\n& Eq. Method", "Undrawn\nRevolver", "Corp LT Debt\n(Carrying)", "Contingent\nConsid (L3)"]
    liq_vals = [12.09, 6.45, 6.30, 12.74, 5.86]
    liq_cols = [GREEN, LTBLUE, "#A9D18E", RED, ORANGE]
    yl = np.arange(len(liq_lbls))
    axR.barh(yl, liq_vals, color=liq_cols, height=0.56)
    for i, v in enumerate(liq_vals):
        axR.text(v + 0.3, i, f"${v:.2f}B", va="center", fontsize=8.5, fontweight="bold")
    axR.set_yticks(yl)
    axR.set_yticklabels(liq_lbls, fontsize=8.5)
    axR.invert_yaxis()
    axR.set_xlim(0, 16.5)
    axR.set_xlabel("$ Billions (Q3 2026 Actual)", fontsize=9.5, fontweight="bold")
    axR.set_title("Q3 2026 Corporate Liquidity vs. Obligations", fontsize=11, fontweight="bold")
    axR.spines["top"].set_visible(False)
    axR.spines["right"].set_visible(False)
    axR.grid(axis="x", alpha=0.3, ls="--")
    fig.suptitle("Figure 13 - Fortress AA-/Aa3 Balance Sheet: Debt Ladder & Corporate Liquidity (Ex-Sep Acct/CIPs)", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_13_balance_sheet_cash_vs_debt.png", "BlackRock Q3 2026 Form 10-Q (Tables 41, 79, 84 & Note 13), filed November 4, 2026.")
    generated.append(("chart_13_balance_sheet_cash_vs_debt.png", "Balance Sheet & Credit", "Q3 2026 Form 10-Q Debt & Liquidity Tables"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (FY31E Revenue & Implied Share Price)
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)"]
    sc_rev31 = [32.8, 43.3, 54.3]
    sc_px    = [float(ws_val["E24"].value), float(ws_val["E25"].value), float(ws_val["E26"].value)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    xs = np.arange(3)
    b1 = ax1.bar(xs, sc_rev31, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    for i, b in enumerate(b1):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.0, f"${sc_rev31[i]:.1f}B", ha="center", fontsize=9.5, fontweight="bold")
    ax1.set_xticks(xs)
    ax1.set_xticklabels(sc_names, fontsize=9.5)
    ax1.set_ylabel("FY2031E Revenue ($B)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 64)
    ax1.set_title("FY2031E Revenue by Scenario", fontsize=11, fontweight="bold")
    clean_ax(ax1)

    b2 = ax2.bar(xs, sc_px, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    ax2.axhline(1166.96, color="black", ls="--", lw=1.5, label="Current Price ($1,166.96)")
    for i, b in enumerate(b2):
        pct = (sc_px[i] / 1166.96 - 1) * 100
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 28, f"${sc_px[i]:,.0f}\n({pct:+.1f}%)", ha="center", fontsize=9.0, fontweight="bold")
    ax2.set_xticks(xs)
    ax2.set_xticklabels(sc_names, fontsize=9.5)
    ax2.set_ylabel("Implied Share Price ($)", fontsize=10, fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(0, 1800)
    ax2.set_title("Blended Valuation by Scenario", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.8)
    clean_ax(ax2)
    fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Analysis (Prob-Weighted EV: $1,190.54)", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_scenario_comparison_rev_eps.png", "Internal 3-Statement & DCF Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    generated.append(("chart_14_scenario_comparison_rev_eps.png", "Scenario Analysis", "Scenarios & Valuation Summary Tabs"))

    # -------------------------------------------------------------------------
    # CHART 15: Global Asset Management TAM & ETF Growth (PwC Nov 2026)
    # -------------------------------------------------------------------------
    tam_yrs = ["2025A", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"]
    # Interpolated smoothly on PwC's published 5.7% CAGR ($160.9T -> $224.1T) & ETFs ($19.0T -> $38.5T)
    tot_tam = [160.9 * (224.1 / 160.9) ** (i / 6) for i in range(7)]
    etf_tam = [19.0 * (38.5 / 19.0) ** (i / 6) for i in range(7)]
    xt = np.arange(len(tam_yrs))
    fig, ax = plt.subplots(figsize=(9, 4.5))
    ax.bar(xt, tot_tam, width=0.55, color=LTBLUE, alpha=0.85, label="Global Managed AUM ($T) — 5.7% CAGR")
    ax.bar(xt, etf_tam, width=0.55, color=NAVY, label="Global ETF AUM ($T) — Nearly Doubling to $38.5T")
    for i in [0, 3, 6]:
        ax.text(i, tot_tam[i] + 3.5, f"${tot_tam[i]:.1f}T", ha="center", fontsize=8.8, fontweight="bold", color="#333333")
        ax.text(i, etf_tam[i] / 2, f"${etf_tam[i]:.1f}T", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white")
    ax.set_xticks(xt)
    ax.set_xticklabels(tam_yrs)
    ax.set_ylabel("Global AUM ($ Trillions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 260)
    ax.set_title("Figure 15 - Global Asset Management TAM ($224.1T by 2031E) & ETF Expansion", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_15_global_aum_tam_evolution.png", "PwC Asset Management Revolution 2026 (published November 23, 2026); intermediate years interpolated [ASSUMPTION].")
    generated.append(("chart_15_global_aum_tam_evolution.png", "Industry & Market Opportunity", "PwC Asset Management Revolution 2026 (Nov 23, 2026)"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (Float-Safe Formatting!)
    # -------------------------------------------------------------------------
    w_vals = [float(ws_dcf.cell(45 + i, 2).value) * 100 for i in range(5)]
    g_vals = [float(ws_dcf.cell(44, 3 + j).value) * 100 for j in range(5)]
    mat = np.zeros((5, 5), dtype=float)
    for i in range(5):
        for j in range(5):
            mat[i, j] = float(ws_dcf.cell(45 + i, 3 + j).value)

    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(8.0, 5.2))
    sns.heatmap(
        df_hm,
        annot=True,
        fmt=",.2f",  # float-safe dollar formatting!
        cmap="RdYlGn",
        center=1166.96,
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=0.8,
        linecolor="white",
        annot_kws={"size": 9.5, "weight": "bold"},
        ax=ax,
    )
    # Highlight Base center cell (2,2) with thick dark border
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 16 - Perpetuity DCF Sensitivity Heatmap ($/Share; Center = $1,025.46)", fontsize=12.2, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal DCF Model (DCF Tab live SUMPRODUCT 5x5 sensitivity; current price $1,166.96).")
    generated.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis [CORE]", "DCF Tab Live 5x5 Sensitivity Grid"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Value Bridge Waterfall (PV Explicit -> EV -> Equity Value)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C23"].value) / 1000
    pv_tv   = float(ws_dcf["C27"].value) / 1000
    ev_tot  = float(ws_dcf["C28"].value) / 1000
    debt    = float(ws_dcf["C31"].value) / 1000  # negative
    cont    = float(ws_dcf["C32"].value) / 1000  # negative
    ccash   = float(ws_dcf["C34"].value) / 1000  # positive
    seed    = float(ws_dcf["C35"].value) / 1000  # positive
    eq_val  = float(ws_dcf["C37"].value) / 1000

    wf_lbls = ["PV Explicit\nUFCFs", "PV Terminal\nValue (72.4%)", "Implied\nEV", "Less: Corp\nDebt", "Less: Cont.\nConsid (L3)", "Plus: Corp\nCash (Ex-CIP)", "Plus: Seed &\nEq. Method", "Implied\nEquity Val"]
    wf_vals = [pv_ufcf, pv_tv, ev_tot, debt, cont, ccash, seed, eq_val]
    bottoms = [0, pv_ufcf, 0, ev_tot + debt, ev_tot + debt + cont, ev_tot + debt + cont, ev_tot + debt + cont + ccash, 0]
    heights = [pv_ufcf, pv_tv, ev_tot, -debt, -cont, ccash, seed, eq_val]
    wf_cols = [BLUE, LTBLUE, NAVY, RED, ORANGE, GREEN, "#70AD47", NAVY]

    fig, ax = plt.subplots(figsize=(9.4, 4.8))
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, heights, bottom=bottoms, width=0.58, color=wf_cols, alpha=0.9)
    for i, (h, b, raw) in enumerate(zip(heights, bottoms, wf_vals)):
        sign = "+" if raw > 0 and i in (1, 5, 6) else ""
        top_y = b + h
        ax.text(i, top_y + 3.5, f"{sign}${raw:.1f}B", ha="center", fontsize=8.3, fontweight="bold")
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_lbls, fontsize=8.5)
    ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(ev_tot, eq_val) * 1.18)
    ax.set_title("Figure 17 - Perpetuity DCF Enterprise-to-Equity Value Bridge ($168.7B Equity = $1,025.46/sh)", fontsize=12, fontweight="bold", pad=12)
    clean_ax(ax)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Internal DCF Model & BlackRock Q3 2026 Form 10-Q (Excl. Separate Accounts & CIPs).")
    generated.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF Tab Corporate Valuation Bridge"))

    # -------------------------------------------------------------------------
    # CHART 30: Comparable Companies Scatter — Operating Margin vs. Forward P/E
    # -------------------------------------------------------------------------
    p_tkrs, p_om, p_pe, p_mc = [], [], [], []
    for r in range(6, 14):
        p_tkrs.append(ws_cmp.cell(r, 2).value)
        p_om.append(float(ws_cmp.cell(r, 9).value) * 100)
        p_pe.append(float(ws_cmp.cell(r, 10).value))
        p_mc.append(float(ws_cmp.cell(r, 5).value) / 1000)
    blk_om = float(ws_cmp.cell(20, 9).value) * 100
    blk_pe = float(ws_cmp.cell(20, 10).value)
    blk_mc = float(ws_cmp.cell(20, 5).value) / 1000

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.scatter(p_om, p_pe, s=[max(m * 3.5, 80) for m in p_mc], color=LTBLUE, edgecolors=NAVY, lw=1.2, alpha=0.82, label="Public Peers (bubble = Market Cap)")
    ax.scatter([blk_om], [blk_pe], s=blk_mc * 3.5, color=ORANGE, edgecolors="black", lw=1.8, zorder=5, label="BlackRock (BLK — 45.9% As-Adj OM, 18.5x P/E)")
    # Trendline
    z = np.polyfit(p_om + [blk_om], p_pe + [blk_pe], 1)
    x_line = np.linspace(5, 60, 50)
    ax.plot(x_line, np.polyval(z, x_line), color=GREY, ls="--", lw=1.3, label="Regression Trendline")
    offsets = {"BX": (1.2, -1.6), "KKR": (1.2, -0.8), "APO": (1.2, 0.5), "ARES": (1.2, 0.5),
               "TROW": (1.2, -1.2), "BEN": (1.2, 0.5), "IVZ": (1.2, -1.5), "MSCI": (-4.5, -2.0)}
    for t, xo, yp in zip(p_tkrs, p_om, p_pe):
        dx, dy = offsets.get(t, (1.0, 0.5))
        ax.text(xo + dx, yp + dy, f"{t} ({yp:.1f}x)", fontsize=8.8, fontweight="bold", color="#333333")
    ax.text(blk_om - 6.0, blk_pe + 2.2, f"BLK ({blk_pe:.1f}x)", fontsize=9.8, fontweight="bold", color=RED)
    ax.set_xlabel("Operating Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Forward P/E Multiple (x)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlim(5, 62)
    ax.set_ylim(5, 32)
    ax.set_title("Figure 18 - Peer Valuation Regression: Operating Margin vs. Forward P/E", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    clean_ax(ax)
    save_fig(fig, "chart_30_comps_margin_vs_pe_scatter.png", "Yahoo Finance (2026-11-27) & BLK Financial Model (Comparable Companies Tab).")
    generated.append(("chart_30_comps_margin_vs_pe_scatter.png", "Comparable Companies", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (Forward P/E & EV/LTM EBITDA)
    # -------------------------------------------------------------------------
    all_t = p_tkrs + ["BLK"]
    all_pe = p_pe + [blk_pe]
    all_eb = []
    for r in range(6, 14):
        v = ws_cmp.cell(r, 12).value
        all_eb.append(float(v) if isinstance(v, (int, float)) else 0.0)
    all_eb.append(float(ws_cmp.cell(20, 12).value))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5))
    xp = np.arange(len(all_t))
    c_pe = [ORANGE if t == "BLK" else NAVY for t in all_t]
    ax1.bar(xp, all_pe, color=c_pe, width=0.6)
    med_pe = float(ws_cmp["J16"].value)
    ax1.axhline(med_pe, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for i, v in enumerate(all_pe):
        ax1.text(i, v + 0.5, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold")
    ax1.set_xticks(xp)
    ax1.set_xticklabels(all_t, fontsize=8.8, fontweight="bold")
    ax1.set_ylabel("Forward P/E (x)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 33)
    ax1.set_title("Forward P/E Comparison", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    clean_ax(ax1)

    # Filter non-zero EV/EBITDA peers
    eb_pairs = [(t, v) for t, v in zip(all_t, all_eb) if v > 0]
    xe = np.arange(len(eb_pairs))
    ax2.bar(xe, [v for _, v in eb_pairs], color=[ORANGE if t == "BLK" else LTBLUE for t, _ in eb_pairs], width=0.6)
    med_eb = float(ws_cmp["L16"].value)
    ax2.axhline(med_eb, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_eb:.1f}x")
    for i, (_, v) in enumerate(eb_pairs):
        ax2.text(i, v + 0.5, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold")
    ax2.set_xticks(xe)
    ax2.set_xticklabels([t for t, _ in eb_pairs], fontsize=8.8, fontweight="bold")
    ax2.set_ylabel("EV / LTM EBITDA (x)", fontsize=10, fontweight="bold")
    ax2.set_ylim(0, 31)
    ax2.set_title("EV / LTM EBITDA Comparison (BX = NM)", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    clean_ax(ax2)
    fig.suptitle("Figure 19 - Comparable Companies Trading Multiples Benchmark (as of 2026-11-27)", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance (2026-11-27) & BLK Financial Model (Comparable Companies Tab).")
    generated.append(("chart_31_peer_multiples_comparison.png", "Comparable Companies", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    methods = [
        "DCF — Perpetuity Growth\n(30% Wt | WACC ±50bps, g ±25bps)",
        "DCF — Exit Multiple\n(25% Wt | 14.0x–16.0x FY31E EBITDA)",
        "Trading Comps — Fwd P/E\n(30% Wt | 17.5x–21.5x FY27E EPS)",
        "Trading Comps — Fwd EV/EBITDA\n(15% Wt | 13.5x–17.5x FY27E)",
        "Precedent M&A Cross-Check\n(0% Wt | 16.0x–20.0x LTM EBITDA)",
        "52-Week Trading Range\n(Reference | NYSE Market)",
    ]
    lows  = [float(ws_val.cell(r, 2).value) for r in range(6, 12)]
    bases = [float(ws_val.cell(r, 3).value) for r in range(6, 12)]
    highs = [float(ws_val.cell(r, 4).value) for r in range(6, 12)]
    curr_p = float(ws_val["B15"].value)
    tgt_p  = float(ws_val["B16"].value)

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    yf_pos = np.arange(len(methods))
    ff_cols = [NAVY, BLUE, GREEN, "#70AD47", "#A5A5A5", "#BFBFBF"]
    for i, (lo, ba, hi) in enumerate(zip(lows, bases, highs)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=ff_cols[i], alpha=0.84, edgecolor="#333333", lw=0.6)
        ax.plot([ba], [i], marker="D", color="white", markeredgecolor="black", ms=6.5, zorder=5)
        ax.text(lo - 14, i, f"${lo:,.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 14, i, f"${hi:,.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(curr_p, color=RED, ls="--", lw=1.8, label=f"Current Price (2026-11-27): ${curr_p:,.2f}")
    ax.axvline(tgt_p, color="black", ls="-", lw=2.0, label=f"12M Blended Target: ${tgt_p:,.2f} (+2.8% / HOLD)")
    ax.set_yticks(yf_pos)
    ax.set_yticklabels(methods, fontsize=9.0)
    ax.invert_yaxis()
    ax.set_xlim(760, 1620)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 - BlackRock (BLK) Valuation Football Field (White Diamond = Base Estimate)", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9.0)
    save_fig(fig, "chart_32_valuation_football_field.png", "Internal Valuation Summary Tab (BLK_Financial_Model_2026-11-28.xlsx); NYSE price as of 2026-11-27.")
    generated.append(("chart_32_valuation_football_field.png", "Valuation Summary [CORE]", "Valuation Summary Tab Football Field"))

    # Verify all generated PNGs via Pillow and write chart_index.txt
    idx_lines = [
        "BLACKROCK, INC. (NYSE: BLK) — CHART INDEX (300 DPI PNGs)",
        "Generated: 2026-11-28 | Source Model: BLK_Financial_Model_2026-11-28.xlsx",
        "=" * 78,
        "",
        f"GENERATED CHARTS ({len(generated)} total):",
    ]
    for n, (fn, sec, src) in enumerate(generated, start=1):
        p = OUT_DIR / fn
        im = Image.open(p)
        kb = p.stat().st_size / 1024
        idx_lines.append(f"  Figure {n:02d} | {fn:44s} | {im.size[0]}x{im.size[1]}px ({kb:5.1f} KB) | {sec} | {src}")
        im.close()

    idx_lines += [
        "",
        "OMITTED CATALOG CHARTS (Disclosed Reasons — Zero Fabrication Policy):",
        "  - Customer cohort retention / LTV-CAC charts (chart_19/20): BlackRock does not disclose SaaS customer-level cohorts or CAC in SEC filings.",
        "  - Street consensus target distribution (chart_35): Institutional sell-side distribution feed not connected; omitted per no-fabrication rule.",
        "  - Working capital DIO/inventory cycle (chart_25): Asset managers carry zero inventory.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(generated)} charts at 300 DPI + chart_index.txt!")


if __name__ == "__main__":
    main()
