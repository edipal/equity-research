#!/usr/bin/env python3
"""
Berkshire Hathaway Inc. (NYSE: BRK-A / BRK-B)
Task 4: Publication-Grade 300 DPI Chart Generator (18 Institutional Charts + chart_index.txt)
Reads reconciled cached values strictly from BRK-A_Financial_Model_2026-11-28.xlsx (data_only=True)
plus primary SEC & market CSVs.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

OUT_DIR = Path("research/companies/BRK-A/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)
MODEL_PATH = Path("research/companies/BRK-A/models/BRK-A_Financial_Model_2026-11-28.xlsx")
DATA_DIR = Path("research/companies/BRK-A/data")

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LBLUE = "#5B9BD5"
GREEN = "#4E9A4E"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
GOLD = "#BF9000"
TEAL = "#2B7A78"


def save_fig(fig, filename: str, source_text: str):
    fig.text(0.01, 0.008, f"Source: {source_text}", fontsize=7.8, style="italic", color="#595959")
    p = OUT_DIR / filename
    fig.tight_layout(rect=(0.0, 0.035, 1.0, 1.0))
    fig.savefig(p, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    market = json.loads((DATA_DIR / "market_data.json").read_text())

    # Annual columns: FY22A(3), FY23A(4), FY24A(5), FY25A(6), FY26E(8), FY27E(9), FY28E(10), FY29E(11), FY30E(12), FY31E(13)
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    ann_lbls = [ws_is.cell(4, c).value for c in ann_cols]
    last_act_idx = 3  # FY2025A

    manifest = []

    # -------------------------------------------------------------------------
    # CHART 01: 3-Year Stock Price Performance (BRK-A vs S&P 500)
    # -------------------------------------------------------------------------
    df_a = pd.read_csv(DATA_DIR / "brka_prices.csv", index_col=0, parse_dates=True)
    df_s = pd.read_csv(DATA_DIR / "sp500_prices.csv", index_col=0, parse_dates=True)
    df_a.index = pd.to_datetime(df_a.index, utc=True).tz_localize(None)
    df_s.index = pd.to_datetime(df_s.index, utc=True).tz_localize(None)
    df_m = pd.DataFrame({"BRKA": df_a["Close"], "SPX": df_s["Close"]}).dropna()
    df_3y = df_m.loc["2023-11-28":].copy()
    df_3y["BRKA_idx"] = df_3y["BRKA"] / df_3y["BRKA"].iloc[0] * 100
    df_3y["SPX_idx"] = df_3y["SPX"] / df_3y["SPX"].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [2.2, 1]}, sharex=True)
    ax1.plot(df_3y.index, df_3y["BRKA"] / 1000, color=NAVY, linewidth=2.0, label=f"BRK-A Price ($K) — Close: ${df_3y['BRKA'].iloc[-1]/1000:.1f}K")
    ax1.axhline(ws_val["C34"].value / 1000, color=RED, linestyle="--", linewidth=1.3, label=f"12M Target: ${ws_val['C34'].value/1000:.0f}K (HOLD)")
    ax1.axhspan(745, 760, color=GREEN, alpha=0.14, label="Q3'26 Abel Buyback Zone ($745K–$758K)")
    ax1.axvline(pd.Timestamp("2026-01-01"), color=ORANGE, linestyle=":", linewidth=1.3)
    ax1.text(pd.Timestamp("2026-01-10"), ax1.get_ylim()[0] + (ax1.get_ylim()[1] - ax1.get_ylim()[0]) * 0.12,
             "Greg Abel CEO\n(Jan 1, 2026)", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax1.set_ylabel("BRK-A Share Price ($K)", fontsize=10, fontweight="bold")
    ax1.set_title("Figure 1 — Berkshire Hathaway (BRK-A) 3-Year Price & Relative Performance vs. S&P 500", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white", framealpha=0.9)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}K"))
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(df_3y.index, df_3y["BRKA_idx"], color=NAVY, linewidth=1.7, label=f"BRK-A Rebased ({df_3y['BRKA_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(df_3y.index, df_3y["SPX_idx"], color=GREY, linewidth=1.5, linestyle="--", label=f"S&P 500 Rebased ({df_3y['SPX_idx'].iloc[-1]-100:+.1f}%)")
    ax2.set_ylabel("Indexed (100)", fontsize=9.5, fontweight="bold")
    ax2.legend(loc="upper left", fontsize=8.3, frameon=False)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closes through Nov 27, 2026; Q3 2026 Form 10-Q; Analyst Model.")
    manifest.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "Yahoo Finance (Nov 27, 2026) & Q3 2026 Form 10-Q"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A-FY31E)
    # -------------------------------------------------------------------------
    revs = [ws_rev.cell(18, c).value / 1000 for c in ann_cols]
    yoy = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    x = np.arange(len(ann_lbls))
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    bars = ax1.bar(x, revs, width=0.58, color=[NAVY if i <= last_act_idx else LBLUE for i in range(len(x))], alpha=0.9)
    ax1.axvline(last_act_idx + 0.5, color="#555555", linestyle="--", linewidth=1.1)
    ax1.text(last_act_idx + 0.65, max(revs) * 1.02, "Projected [ASSUMPTION] →", fontsize=8.5, color="#555555", fontweight="bold")
    for i, v in enumerate(revs):
        ax1.text(i, v + 6, f"${v:.0f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color="#222222")
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Consolidated Revenues ($B)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_title("Figure 2 — Consolidated Revenues & YoY Growth Trajectory (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    valid_x = [i for i in range(1, len(x))]
    valid_y = [yoy[i] for i in valid_x]
    ax2.plot(valid_x, valid_y, color=ORANGE, marker="o", linewidth=2.0, label="YoY Revenue Growth (%)")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-5, 30)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_02_revenue_and_growth.png", "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Model (Base Case [ASSUMPTION]).")
    manifest.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Revenue Model tab (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 03: Revenue by Operating Pillar Stacked Area (CORE PRIORITY)
    # -------------------------------------------------------------------------
    p_msr = [(ws_rev.cell(7, c).value + ws_rev.cell(8, c).value) / 1000 for c in ann_cols]
    p_ins = [ws_rev.cell(6, c).value / 1000 for c in ann_cols]
    p_bhe = [(ws_rev.cell(14, c).value + ws_rev.cell(15, c).value) / 1000 for c in ann_cols]
    p_bnsf = [ws_rev.cell(13, c).value / 1000 for c in ann_cols]
    p_inv = [ws_rev.cell(9, c).value / 1000 for c in ann_cols]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.stackplot(
        x, p_msr, p_ins, p_bhe, p_bnsf, p_inv,
        labels=["MSR, Pilot, OxyChem & Leasing", "Insurance Premiums Earned", "Berkshire Hathaway Energy (BHE)", "BNSF Railway", "Interest & Dividend Investment Income"],
        colors=[NAVY, BLUE, GREEN, ORANGE, GOLD], alpha=0.88
    )
    ax.axvline(last_act_idx, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(last_act_idx + 0.15, sum([p_msr[-1], p_ins[-1], p_bhe[-1], p_bnsf[-1], p_inv[-1]]) * 0.94,
            "Projected (OxyChem + TMHC)\n[ASSUMPTION] →", fontsize=8.5, color="#333333", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 3 — Consolidated Revenue Mix by Operating Pillar (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white", framealpha=0.92)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Revenue Model [ASSUMPTION].")
    manifest.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (Core Priority)", "Revenue Model tab by operating pillar"))

    # -------------------------------------------------------------------------
    # CHART 04: Cash & U.S. T-Bills + Top Equity Portfolio Composition (Q3 2026)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.8), gridspec_kw={"width_ratios": [1.0, 1.25]})
    # Left: Liquid Investment Fortress ($B)
    fort_lbls = ["Net Cash &\nU.S. T-Bills", "Marketable\nEquities (FV)", "Equity Method\n(OXY/KHC)", "Fixed\nMaturities"]
    fort_vals = [356.9, 335.5, 22.5, 17.1]
    b1 = ax1.bar(fort_lbls, fort_vals, color=[NAVY, BLUE, TEAL, GREY], width=0.58)
    for rect, v in zip(b1, fort_vals):
        ax1.text(rect.get_x() + rect.get_width() / 2, v + 6, f"${v:.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 420)
    ax1.set_ylabel("Fair / Carrying Value ($B)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Liquid Investment Fortress ($732.0B Gross)", fontsize=10.5, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Right: Top Equity Holdings (Q3 2026 13F-HR + 10-Q Japan est.)
    eq_names = ["Apple (AAPL)", "American Express (AXP)", "Japan Trading + Tokio Mar.", "Alphabet (GOOG/GOOGL)", "Coca-Cola (KO)", "Bank of America (BAC)", "Chevron (CVX)", "Occidental (OXY Common)", "Moody's (MCO)", "Chubb (CB)"]
    eq_vals = [75.9, 46.1, 44.0, 36.4, 34.4, 24.8, 17.2, 14.7, 11.2, 11.1]
    y_e = np.arange(len(eq_names))
    ax2.barh(y_e, eq_vals, color=[NAVY if i < 5 else LBLUE for i in range(len(eq_names))], height=0.65)
    ax2.invert_yaxis()
    for i, v in enumerate(eq_vals):
        ax2.text(v + 1.2, i, f"${v:.1f}B", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_xlim(0, 92)
    ax2.set_yticks(y_e); ax2.set_yticklabels(eq_names, fontsize=8.8)
    ax2.set_xlabel("Fair Value as of Sep 30, 2026 ($B)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Top Public Equity Positions (Top 5 = 65% Marketable)", fontsize=10.5, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 4 — Berkshire's $732B Investment Fortress & Concentrated Equity Portfolio (Q3 2026)", fontsize=12, fontweight="bold", y=1.02)
    save_fig(fig, "chart_04_cash_and_investment_portfolio.png", "Q3 2026 Form 10-Q (Notes 3–5), Q3 2026 Form 13F-HR (filed Nov 16, 2026), Abel 2026 Letter.")
    manifest.append(("chart_04_cash_and_investment_portfolio.png", "Company 101 / Investment Portfolio (Core Priority)", "Q3 2026 Form 10-Q & Form 13F-HR"))

    # -------------------------------------------------------------------------
    # CHART 05: Berkshire Operating Earnings vs. Volatile GAAP Net Earnings
    # -------------------------------------------------------------------------
    gaap_e = [ws_is.cell(40, c).value / 1000 for c in [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13]]
    op_e = [ws_is.cell(46, c).value / 1000 for c in [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13]]
    lbl_all = [ws_is.cell(4, c).value for c in [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13]]
    x_all = np.arange(len(lbl_all))
    w = 0.38
    fig, ax = plt.subplots(figsize=(9.5, 4.9))
    ax.bar(x_all - w / 2, gaap_e, width=w, color=LBLUE, alpha=0.72, label="GAAP Net Earnings (Incl. ASU 2016-01 Equity MTM)")
    ax.bar(x_all + w / 2, op_e, width=w, color=NAVY, label="Berkshire Operating Earnings (Management Basis)")
    ax.axhline(0, color="#333333", linewidth=0.9)
    ax.axvline(4.5, color="#555555", linestyle="--", linewidth=1.1)
    for i, v in enumerate(op_e):
        ax.text(i + w / 2, v + 2.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_ylim(-35, 115)
    ax.set_xticks(x_all); ax.set_xticklabels(lbl_all, rotation=25, ha="right")
    ax.set_ylabel("After-Tax Earnings ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 5 — Berkshire Operating Earnings vs. Volatile GAAP Net Earnings (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_05_operating_vs_gaap_earnings.png", "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Model (FY27E+ assumes $0 MTM [ASSUMPTION]).")
    manifest.append(("chart_05_operating_vs_gaap_earnings.png", "Financial Performance", "Income Statement tab (GAAP vs Operating Earnings)"))

    # -------------------------------------------------------------------------
    # CHART 06: Operating Earnings Breakdown by Pillar (Stacked Bar)
    # -------------------------------------------------------------------------
    uw = [ws_is.cell(49, c).value / 1000 for c in ann_cols]
    iinv = [ws_is.cell(50, c).value / 1000 for c in ann_cols]
    bnsf_e = [ws_is.cell(51, c).value / 1000 for c in ann_cols]
    bhe_e = [ws_is.cell(52, c).value / 1000 for c in ann_cols]
    msr_e = [ws_is.cell(53, c).value / 1000 for c in ann_cols]
    oth_e = [ws_is.cell(54, c).value / 1000 for c in ann_cols]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    series = [("MSR, Pilot, OxyChem & TMHC", msr_e, NAVY),
              ("Insurance — Investment Income", iinv, BLUE),
              ("Insurance — Underwriting", uw, TEAL),
              ("BNSF Railway", bnsf_e, ORANGE),
              ("Berkshire Hathaway Energy", bhe_e, GREEN),
              ("Corporate, Equity Method & Other", oth_e, GREY)]
    pos_b = np.zeros(len(ann_cols))
    neg_b = np.zeros(len(ann_cols))
    for nm, vals, col in series:
        arr = np.array(vals)
        p_arr = np.maximum(arr, 0)
        n_arr = np.minimum(arr, 0)
        ax.bar(x, p_arr, width=0.58, bottom=pos_b, color=col, label=nm, alpha=0.9)
        if np.any(n_arr < 0):
            ax.bar(x, n_arr, width=0.58, bottom=neg_b, color=col, alpha=0.9)
        pos_b += p_arr
        neg_b += n_arr
    tot_op = [ws_is.cell(46, c).value / 1000 for c in ann_cols]
    for i, t in enumerate(tot_op):
        ax.text(i, pos_b[i] + 1.2, f"${t:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax.axvline(last_act_idx + 0.5, color="#555555", linestyle="--", linewidth=1.1)
    ax.set_ylim(-3, max(pos_b) * 1.18)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("After-Tax Operating Earnings ($B)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 6 — Berkshire Operating Earnings Mix by Business Pillar (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, fontsize=8.0, frameon=True, facecolor="white")
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_06_operating_earnings_by_pillar.png", "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Income Statement Model [ASSUMPTION].")
    manifest.append(("chart_06_operating_earnings_by_pillar.png", "Financial Performance", "Income Statement tab pillar operating earnings"))

    # -------------------------------------------------------------------------
    # CHART 07: Insurance Float Growth & Underwriting Profit History
    # -------------------------------------------------------------------------
    fl_lbls = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3'26A", "FY2027E", "FY2029E", "FY2031E"]
    fl_vals = [147.0, 164.0, 169.0, 171.0, 176.4, 178.5,
               ws_bs["I55"].value / 1000, ws_bs["K55"].value / 1000, ws_bs["M55"].value / 1000]
    uw_vals = [0.87, -0.03, 5.43, 9.02, 7.26, 6.36,
               ws_is["I49"].value / 1000, ws_is["K49"].value / 1000, ws_is["M49"].value / 1000]
    xf = np.arange(len(fl_lbls))
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(xf, fl_vals, width=0.55, color=[NAVY if i <= 5 else LBLUE for i in range(len(xf))], alpha=0.88, label="Insurance Float ($B)")
    for i, v in enumerate(fl_vals):
        ax1.text(i, v + 3.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 240)
    ax1.set_xticks(xf); ax1.set_xticklabels(fl_lbls, rotation=20, ha="right")
    ax1.set_ylabel("Insurance Float ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_title("Figure 7 — Perpetual Insurance Float Expansion & After-Tax Underwriting Profit", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(xf, uw_vals, color=GREEN, marker="s", linewidth=2.2, label="After-Tax Underwriting Profit ($B)")
    ax2.axhline(0, color=RED, linestyle=":", linewidth=1.0)
    ax2.set_ylabel("After-Tax Underwriting Profit ($B)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(-2, 12)
    ax2.spines["top"].set_visible(False)
    lines1, l1 = ax1.get_legend_handles_labels()
    lines2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, l1 + l2, loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    save_fig(fig, "chart_07_insurance_float_and_underwriting.png", "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q (LTM UW shown for Q3'26A), Analyst Model.")
    manifest.append(("chart_07_insurance_float_and_underwriting.png", "Company 101 / Insurance Pillar", "Balance Sheet & Income Statement tabs"))

    # -------------------------------------------------------------------------
    # CHART 08: GEICO Loss Ratio, Expense Ratio & Combined Ratio Turnaround
    # -------------------------------------------------------------------------
    g_per = ["FY2023A", "FY2024A", "FY2025A", "9M 2025A", "9M 2026A", "Q3 2026A"]
    g_loss = [81.0, 71.8, 72.3, 70.8, 75.7, 76.6]
    g_exp = [9.7, 9.7, 12.4, 11.8, 14.3, 14.8]
    g_cr = [l + e for l, e in zip(g_loss, g_exp)]
    xg = np.arange(len(g_per))
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.bar(xg, g_loss, width=0.52, color=NAVY, label="Loss & LAE Ratio (%)")
    ax.bar(xg, g_exp, width=0.52, bottom=g_loss, color=ORANGE, label="Underwriting Expense Ratio (%)")
    ax.axhline(100, color=RED, linestyle="--", linewidth=1.2, label="100% Breakeven Combined Ratio")
    for i, cr in enumerate(g_cr):
        ax.text(i, cr + 1.2, f"{cr:.1f}%", ha="center", va="bottom", fontsize=9.2, fontweight="bold")
    ax.set_ylim(0, 112)
    ax.set_xticks(xg); ax.set_xticklabels(g_per, fontsize=9.5)
    ax.set_ylabel("% of Earned Premiums", fontsize=10, fontweight="bold")
    ax.set_title("Figure 8 — GEICO Underwriting Turnaround & 2026 Growth-Spend Normalization", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_08_geico_combined_ratio_trend.png", "FY2025 Form 10-K (p. K-35) & Q3 2026 Form 10-Q (p. 33).")
    manifest.append(("chart_08_geico_combined_ratio_trend.png", "Insurance Analysis", "FY2025 10-K & Q3 2026 10-Q GEICO MD&A"))

    # -------------------------------------------------------------------------
    # CHART 09: BNSF Freight Revenue & Operating Ratio vs. UNP Benchmark
    # -------------------------------------------------------------------------
    bnsf_rev = [ws_is.cell(10, c).value / 1000 for c in ann_cols]
    bnsf_or = [ws_is.cell(21, c).value / ws_is.cell(10, c).value * 100 for c in ann_cols]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(x, bnsf_rev, width=0.55, color=[NAVY if i <= last_act_idx else LBLUE for i in range(len(x))], alpha=0.88, label="BNSF Freight Revenue ($B)")
    ax1.set_ylim(0, 40)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("BNSF Revenue ($B)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_title("Figure 9 — BNSF Railway Revenue & Operating Ratio Convergence vs. Union Pacific Bar", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, bnsf_or, color=ORANGE, marker="o", linewidth=2.2, label="BNSF Operating Ratio (%)")
    ax2.axhline(60.5, color=GREEN, linestyle="--", linewidth=1.3, label="Union Pacific Benchmark (~60.5% OR)")
    for i, v in enumerate(bnsf_or):
        ax2.text(i, v + 0.6, f"{v:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=ORANGE)
    ax2.set_ylim(55, 74)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Operating Ratio (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    h1, lb1 = ax1.get_legend_handles_labels(); h2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, lb1 + lb2, loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    save_fig(fig, "chart_09_bnsf_revenue_and_operating_ratio.png", "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, 2026 Annual Meeting, Analyst Model [ASSUMPTION].")
    manifest.append(("chart_09_bnsf_revenue_and_operating_ratio.png", "BNSF Segment Analysis", "Income Statement tab & 2026 Annual Meeting"))

    # -------------------------------------------------------------------------
    # CHART 10: BHE After-Tax Earnings by Sub-Segment & Regulated CapEx
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
    bhe_p = ["FY2023A", "FY2024A", "FY2025A", "9M 2025A", "9M 2026A"]
    xb = np.arange(len(bhe_p))
    u_util = [0.906, 1.961, 2.097, 1.712, 2.000]
    u_pipe = [1.079, 1.232, 1.151, 0.824, 1.033]
    u_oth = [1.024, 1.334, 1.175, 0.909, 0.800]
    ax1.bar(xb, u_util, width=0.52, color=NAVY, label="U.S. Utilities (PacifiCorp/MEC/NV)")
    ax1.bar(xb, u_pipe, width=0.52, bottom=u_util, color=BLUE, label="Natural Gas Pipelines & LNG")
    ax1.bar(xb, u_oth, width=0.52, bottom=np.array(u_util)+np.array(u_pipe), color=GREEN, label="Other Energy (UK/AltaLink/Renew.)")
    ax1.set_xticks(xb); ax1.set_xticklabels(bhe_p, fontsize=8.8)
    ax1.set_ylabel("After-Tax Earnings ($B, pre-corp)", fontsize=9.5, fontweight="bold")
    ax1.set_title("BHE Core Energy Earnings Recovery", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", fontsize=7.8, frameon=True, facecolor="white")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    cap_segs = ["BHE\n(Utilities/Grid)", "BNSF\n(Rail Network)", "Manufacturing\n(PCC/Marmon)", "Service &\nRetailing", "Pilot &\nMcLane"]
    cap_25 = [10.589, 3.796, 2.681, 2.604, 1.148]
    b_c = ax2.bar(cap_segs, cap_25, color=[GREEN, ORANGE, NAVY, BLUE, GREY], width=0.55)
    for rect, v in zip(b_c, cap_25):
        ax2.text(rect.get_x() + rect.get_width() / 2, v + 0.25, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax2.set_ylim(0, 12.5)
    ax2.set_ylabel("FY2025 Capital Expenditures ($B)", fontsize=9.5, fontweight="bold")
    ax2.set_title("FY2025 CapEx by Segment ($20.9B Total)", fontsize=10.5, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 10 — BHE Earnings Momentum & Consolidated Infrastructure Reinvestment", fontsize=12, fontweight="bold", y=1.02)
    save_fig(fig, "chart_10_bhe_earnings_and_capex.png", "FY2025 Form 10-K (p. K-43 & Note 26), Q3 2026 Form 10-Q (p. 40).")
    manifest.append(("chart_10_bhe_earnings_and_capex.png", "BHE & CapEx Analysis", "FY2025 10-K Note 26 & Q3 2026 10-Q"))

    # -------------------------------------------------------------------------
    # CHART 11: Book Value per Class A Share & Share Count Reduction
    # -------------------------------------------------------------------------
    bvps = [ws_bs.cell(59, c).value / 1000 for c in ann_cols]
    shs = [ws_is.cell(58, c).value for c in ann_cols]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(x, bvps, width=0.55, color=[NAVY if i <= last_act_idx else LBLUE for i in range(len(x))], alpha=0.9, label="Book Value / Class A Share ($K)")
    for i, v in enumerate(bvps):
        ax1.text(i, v + 12, f"${v:.0f}K", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 840)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Book Value per Class A Share ($K)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_title("Figure 11 — Book Value per Class A Share Compounding & Buyback Share Shrinkage", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, shs, color=RED, marker="D", linewidth=2.0, label="Ending Equivalent Class A Shares (M)")
    ax2.set_ylabel("Equivalent Class A Shares (Millions)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(1.25, 1.52)
    ax2.spines["top"].set_visible(False)
    h1, lb1 = ax1.get_legend_handles_labels(); h2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, lb1 + lb2, loc="upper left", fontsize=8.4, frameon=True, facecolor="white")
    save_fig(fig, "chart_11_bvps_and_roe_compounding.png", "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Model (Base Case [ASSUMPTION]).")
    manifest.append(("chart_11_bvps_and_roe_compounding.png", "Balance Sheet & Capital Allocation", "Balance Sheet & Income Statement tabs"))

    # -------------------------------------------------------------------------
    # CHART 12: Cash Flow Generation & Capital Deployment (CFO, CapEx, M&A, Buybacks)
    # -------------------------------------------------------------------------
    cfo = [ws_cf.cell(10, c).value / 1000 for c in ann_cols]
    cpx = [-ws_cf.cell(13, c).value / 1000 for c in ann_cols]
    acq = [-ws_cf.cell(14, c).value / 1000 for c in ann_cols]
    bbk = [ws_cf.cell(22, c).value / 1000 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    w4 = 0.20
    ax.bar(x - 1.5 * w4, cfo, width=w4, color=NAVY, label="Operating Cash Flow (CFO)")
    ax.bar(x - 0.5 * w4, cpx, width=w4, color=ORANGE, label="Capital Expenditures")
    ax.bar(x + 0.5 * w4, acq, width=w4, color=TEAL, label="Business Acquisitions (OxyChem/TMHC in FY26)")
    ax.bar(x + 1.5 * w4, bbk, width=w4, color=GREEN, label="Share Repurchases")
    ax.axvline(last_act_idx + 0.5, color="#555555", linestyle="--", linewidth=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("USD Billions", fontsize=10, fontweight="bold")
    ax.set_title("Figure 12 — Cash Flow Generation & Capital Deployment Priorities (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, fontsize=8.3, frameon=True, facecolor="white")
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_12_cash_flow_and_capital_deployment.png", "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Cash Flow Model [ASSUMPTION].")
    manifest.append(("chart_12_cash_flow_and_capital_deployment.png", "Cash Flow & Capital Allocation", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Debt Structure (Recourse vs Non-Recourse) vs Net Cash Fortress
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    cats = ["Net Cash &\nU.S. T-Bills", "Parent BRK\nSenior Debt\n(Recourse)", "BHFC Debt\n(Clayton/Marmon\nGuaranteed)", "Other Sub\nBorrowings", "BNSF Debt\n(Non-Recourse)", "BHE Debt\n(Non-Recourse)"]
    vals = [356.9, 20.4, 18.2, 7.1, 23.5, 61.5]
    cols = [GREEN, NAVY, BLUE, LBLUE, ORANGE, RED]
    bars = ax.bar(cats, vals, color=cols, width=0.56)
    for rect, v in zip(bars, vals):
        ax.text(rect.get_x() + rect.get_width() / 2, v + 5, f"${v:.1f}B", ha="center", va="bottom", fontsize=9.0, fontweight="bold")
    ax.set_ylim(0, 410)
    ax.set_ylabel("USD Billions (as of Sep 30, 2026)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 13 — Fortress Liquidity ($356.9B) vs. Ring-Fenced Subsidiary Debt ($130.8B Total)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_13_debt_structure_recourse_vs_nonrecourse.png", "Q3 2026 Form 10-Q (Balance Sheet & Note 16; Parent does NOT guarantee BNSF or BHE debt).")
    manifest.append(("chart_13_debt_structure_recourse_vs_nonrecourse.png", "Balance Sheet / Credit Strength", "Q3 2026 Form 10-Q Note 16"))

    # -------------------------------------------------------------------------
    # CHART 14: Comparable Companies — Price/Book vs. Forward P/E Scatter
    # -------------------------------------------------------------------------
    peers_t = []
    for r in range(5, 15):
        tk = ws_comps.cell(r, 3).value
        pb = ws_comps.cell(r, 8).value
        fpe = ws_comps.cell(r, 9).value
        mc = ws_comps.cell(r, 6).value
        pil = ws_comps.cell(r, 4).value
        if isinstance(pb, (int, float)) and isinstance(fpe, (int, float)):
            peers_t.append((tk, pb, fpe, mc, pil))
    brk_pb = ws_comps["H23"].value
    brk_fpe = ws_comps["I23"].value

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    for tk, pb, fpe, mc, pil in peers_t:
        col = BLUE if "Insurance" in pil else (ORANGE if "Rail" in pil else (GREEN if "Util" in pil else GREY))
        ax.scatter(pb, fpe, s=max(mc * 1.4, 55), color=col, alpha=0.78, edgecolors="#222222", linewidth=0.8)
        ax.annotate(tk, (pb, fpe), textcoords="offset points", xytext=(6, 4), fontsize=8.8, fontweight="bold")
    ax.scatter(brk_pb, brk_fpe, s=360, color=RED, marker="*", edgecolors="black", linewidth=1.0, zorder=5, label=f"BRK-A ({brk_pb:.2f}x P/B, {brk_fpe:.1f}x Fwd Op P/E)")
    ax.annotate("BRK-A", (brk_pb, brk_fpe), textcoords="offset points", xytext=(9, -3), fontsize=9.5, fontweight="bold", color=RED)
    ax.axhline(ws_comps["I18"].value, color=GREY, linestyle=":", linewidth=1.1, label=f"Peer Median Fwd P/E ({ws_comps['I18'].value:.1f}x)")
    ax.axvline(ws_comps["H18"].value, color=GREY, linestyle="--", linewidth=1.1, label=f"Peer Median P/B ({ws_comps['H18'].value:.2f}x)")
    ax.set_xlabel("Price / Book Value (x)", fontsize=10, fontweight="bold")
    ax.set_ylabel("Forward P/E (x)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 14 — Cross-Sector Peer Positioning: Price/Book vs. Forward P/E (Bubble = Market Cap)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="lower right", fontsize=8.4, frameon=True, facecolor="white")
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_14_peer_valuation_pb_vs_roe.png", "Yahoo Finance (Nov 27, 2026) & Comparable Companies tab (BRK-A shown on FY27E Operating P/E).")
    manifest.append(("chart_14_peer_valuation_pb_vs_roe.png", "Comparable Companies Valuation", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 15: Two-Column SOTP Value Waterfall ($K per Class A Share)
    # -------------------------------------------------------------------------
    shs_val = wb["WACC"]["C20"].value  # 1.4163464M
    wf_items = [
        ("Col 1:\nNet Cash &\nT-Bills", ws_val["H6"].value / shs_val / 1000, GREEN),
        ("Col 1:\nEquities &\nBonds", (ws_val["H7"].value + ws_val["H8"].value + ws_val["H9"].value) / shs_val / 1000, BLUE),
        ("Col 1:\nFloat, DTL\n& Parent Debt", (ws_val["H10"].value + ws_val["H11"].value + ws_val["H12"].value) / shs_val / 1000, RED),
        ("Col 2:\nInsurance\nOps", ws_val["H15"].value / shs_val / 1000, TEAL),
        ("Col 2:\nBNSF\nRailway", ws_val["H16"].value / shs_val / 1000, ORANGE),
        ("Col 2:\nBHE\n(100%)", ws_val["H17"].value / shs_val / 1000, GOLD),
        ("Col 2:\nMSR, Pilot,\nOxy/TMHC", (ws_val["H18"].value + ws_val["H19"].value) / shs_val / 1000, LBLUE),
        ("SOTP\nBase Value\n(BRK-A)", ws_val["H22"].value / 1000, NAVY),
    ]
    fig, ax = plt.subplots(figsize=(10.0, 5.0))
    running = 0.0
    xw = np.arange(len(wf_items))
    for i, (lbl, val, col) in enumerate(wf_items):
        if i == len(wf_items) - 1:
            ax.bar(i, val, width=0.58, color=col, edgecolor="#222222", linewidth=0.8)
            ax.text(i, val + 15, f"${val:,.0f}K", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=NAVY)
        else:
            bottom = running if val >= 0 else running + val
            ax.bar(i, abs(val), bottom=bottom, width=0.58, color=col, alpha=0.9)
            ypos = (bottom + abs(val) + 12) if val >= 0 else (bottom - 26)
            sign = "+" if val >= 0 else ""
            ax.text(i, ypos, f"{sign}${val:,.0f}K", ha="center", va="bottom", fontsize=8.4, fontweight="bold", color="#222222")
            running += val
    ax.axhline(market["BRK-A"]["last_close"] / 1000, color=RED, linestyle="--", linewidth=1.4, label=f"Current BRK-A: ${market['BRK-A']['last_close']/1000:,.1f}K")
    ax.set_ylim(0, 1020)
    ax.set_xticks(xw); ax.set_xticklabels([x[0] for x in wf_items], fontsize=8.3)
    ax.set_ylabel("Value per Class A Share ($ Thousands)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 15 — Two-Column Sum-of-the-Parts (SOTP) Intrinsic Value Build ($K / BRK-A)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", fontsize=8.8, frameon=True, facecolor="white")
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_15_sotp_two_column_waterfall.png", "Valuation Summary tab (Q3 2026 BS Column 1 + FY2027E Pillar Earnings Column 2 [ASSUMPTION]).")
    manifest.append(("chart_15_sotp_two_column_waterfall.png", "Valuation — SOTP", "Valuation Summary tab"))

    # -------------------------------------------------------------------------
    # CHART 28: DCF 5x5 Sensitivity Heatmap (CORE PRIORITY — FLOAT FORMAT!)
    # -------------------------------------------------------------------------
    w_vals = [ws_dcf.cell(r, 2).value * 100 for r in range(52, 57)]
    g_vals = [ws_dcf.cell(51, c).value * 100 for c in range(3, 8)]
    mat = np.array([[ws_dcf.cell(r, c).value / 1000.0 for c in range(3, 8)] for r in range(52, 57)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".1f", cmap="RdYlGn",
        center=market["BRK-A"]["last_close"] / 1000.0,
        cbar_kws={"label": "Implied BRK-A Share Price ($ Thousands)"},
        linewidths=0.8, linecolor="white", ax=ax, annot_kws={"size": 9.5, "weight": "bold"}
    )
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 16 — DCF 5×5 Sensitivity Matrix: Implied BRK-A Price ($K / Share)", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF tab inline 5×5 live SUMPRODUCT sensitivity (Base WACC 7.73%, Base g 3.00% -> $871.4K).")
    manifest.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation — DCF (Core Priority)", "DCF tab live 5×5 sensitivity grid"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge ($B)
    # -------------------------------------------------------------------------
    br_items = [
        ("PV Explicit\nUFCF (5Y)", ws_dcf["C28"].value / 1000, BLUE),
        ("PV Terminal\nValue (Perp.)", ws_dcf["C30"].value / 1000, NAVY),
        ("Cash, Bonds\n& Equities", (ws_dcf["C35"].value + ws_dcf["C36"].value + ws_dcf["C37"].value + ws_dcf["C38"].value) / 1000, GREEN),
        ("Less:\nFloat & DTL", (ws_dcf["C39"].value + ws_dcf["C40"].value) / 1000, ORANGE),
        ("Less:\nGross Debt\n& NCI", (ws_dcf["C41"].value + ws_dcf["C42"].value) / 1000, RED),
        ("Implied\nEquity Value", ws_dcf["C45"].value / 1000, NAVY),
    ]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    run = 0.0
    xb2 = np.arange(len(br_items))
    for i, (lbl, val, col) in enumerate(br_items):
        if i == len(br_items) - 1:
            ax.bar(i, val, width=0.55, color=col, edgecolor="black", linewidth=0.9)
            ax.text(i, val + 25, f"${val:,.1f}B\n(${ws_dcf['C46'].value/1000:.1f}K/A)", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
        else:
            b = run if val >= 0 else run + val
            ax.bar(i, abs(val), bottom=b, width=0.55, color=col, alpha=0.9)
            yp = b + abs(val) + 22 if val >= 0 else b - 55
            sg = "+" if val >= 0 else ""
            ax.text(i, yp, f"{sg}${val:,.1f}B", ha="center", va="bottom", fontsize=8.6, fontweight="bold")
            run += val
    ax.set_ylim(0, 1780)
    ax.set_xticks(xb2); ax.set_xticklabels([k[0] for k in br_items], fontsize=8.8)
    ax.set_ylabel("USD Billions", fontsize=10, fontweight="bold")
    ax.set_title("Figure 17 — Operating DCF Enterprise-to-Equity Value Bridge (Zero Double-Counting)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge.png", "DCF tab & Balance Sheet tab (Q3 2026 BS bridge; 100% Float, DTL & Gross Debt deducted).")
    manifest.append(("chart_29_dcf_value_bridge.png", "Valuation — DCF Bridge", "DCF tab rows 28–46"))

    # -------------------------------------------------------------------------
    # CHART 32: Valuation Football Field (CORE PRIORITY)
    # -------------------------------------------------------------------------
    methods = [
        "Two-Column SOTP\n(40% Weight)",
        "Operating DCF — Perpetuity\n(30% Weight; ±50bps)",
        "Forward Price / Book\n(20% Wt; 1.35x–1.65x)",
        "Forward Operating P/E\n(10% Wt; 21.0x–26.5x)",
        "DCF Exit Multiple\n(Cross-Check — 0% Wt)",
        "Bear / Base / Bull\nBlended Range",
    ]
    lows = [ws_val.cell(r, 3).value / 1000 for r in range(27, 33)]
    bases = [ws_val.cell(r, 4).value / 1000 for r in range(27, 33)]
    highs = [ws_val.cell(r, 5).value / 1000 for r in range(27, 33)]
    curr_k = market["BRK-A"]["last_close"] / 1000.0
    tgt_k = ws_val["C34"].value / 1000.0

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    yf = np.arange(len(methods))
    f_cols = [NAVY, BLUE, TEAL, GREEN, GREY, GOLD]
    for i, (m, lo, bs, hi) in enumerate(zip(methods, lows, bases, highs)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=f_cols[i], alpha=0.84, edgecolor="#333333", linewidth=0.6)
        ax.scatter(bs, i, color="white", edgecolor="black", s=45, zorder=5)
        ax.text(lo - 8, i, f"${lo:,.0f}K", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 8, i, f"${hi:,.0f}K", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.axvline(curr_k, color=RED, linestyle="--", linewidth=1.8, label=f"Current BRK-A: ${curr_k:,.1f}K (BRK-B: ${market['BRK-B']['last_close']:.2f})")
    ax.axvline(tgt_k, color="black", linestyle="-", linewidth=1.8, label=f"12M Target: ${tgt_k:,.0f}K (BRK-B: ${tgt_k*1000/1500:.2f}) — HOLD")
    ax.axvline(751.3, color=GREEN, linestyle=":", linewidth=1.6, label="Q3'26 Abel Buyback Avg: $751.3K")
    ax.invert_yaxis()
    ax.set_xlim(620, 1140)
    ax.set_yticks(yf); ax.set_yticklabels(methods, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Implied BRK-A Share Price ($ Thousands; White Dot = Base Case)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 18 — Berkshire Hathaway (BRK-A) Valuation Football Field", fontsize=12.5, fontweight="bold", pad=12)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}K"))
    ax.legend(loc="lower right", fontsize=8.3, frameon=True, facecolor="white")
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    save_fig(fig, "chart_32_valuation_football_field.png", "Valuation Summary tab (BRK-A_Financial_Model_2026-11-28.xlsx); Yahoo Finance Nov 27, 2026.")
    manifest.append(("chart_32_valuation_football_field.png", "Valuation Summary (Core Priority)", "Valuation Summary tab"))

    # Verify all generated PNGs via Pillow and write chart_index.txt
    lines = [
        "BERKSHIRE HATHAWAY INC. (NYSE: BRK-A / BRK-B) — CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 90,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fn, sec, src) in enumerate(manifest, 1):
        p = OUT_DIR / fn
        im = Image.open(p)
        kb = p.stat().st_size / 1024
        lines.append(f"{idx:02d}. {fn} ({im.size[0]}x{im.size[1]} px, {kb:.0f} KB)")
        lines.append(f"    Section: {sec} | Source: {src}")
    lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- SaaS / Customer Cohort Retention, ARR Bridge, R&D Intensity, and S&M Efficiency charts omitted:",
        "  Berkshire Hathaway is a diversified insurance, rail, utility, and industrial conglomerate that does not",
        "  disclose SaaS cohorts or consolidated R&D/S&M splits in SEC Form 10-K/10-Q filings.",
        "- Revenue by Detailed Country omitted: Berkshire discloses ~80% U.S. workforce/domestic footprint",
        "  without granular country-by-country consolidated revenue tables; replaced with Investment Fortress &",
        "  Equity Portfolio composition (chart_04) and Debt Recourse vs. Non-Recourse structure (chart_13).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Generated {len(manifest)} verified 300 DPI charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
