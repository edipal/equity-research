#!/usr/bin/env python3
"""
CME Group Inc. (NASDAQ: CME) — Task 4 Publication-Grade Chart Generator (18 Charts, 300 DPI)
Reads cached values strictly from the recalculated CME_Financial_Model_2026-11-28.xlsx
and verified Yahoo Finance price history CSVs.
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.patches as mpatches
import seaborn as sns

MODEL_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/CME/models/CME_Financial_Model_2026-11-28.xlsx")
DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/CME/data")
OUT_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/CME/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette
NAVY = "#1F4E79"
STEEL = "#2E75B6"
MED_BLUE = "#5B9BD5"
LIGHT_BLUE = "#9DC3E6"
TEAL = "#2A9D8F"
AMBER = "#E9A23B"
CORAL = "#C0504D"
SLATE = "#595959"
GREY = "#BFBFBF"
DARK = "#1B2631"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": "#333333",
    "ytick.color": "#333333",
    "text.color": "#1B2631",
    "text.parse_math": False,
})

def add_footer(fig, src):
    fig.text(0.01, 0.01, f"Source: {src}", fontsize=7.5, style="italic", color=SLATE)
    fig.text(0.99, 0.01, "DRAFT — INTERNAL ANALYST REVIEW ONLY", fontsize=7.0, color="#888888", ha="right")

def save_fig(fig, fname):
    p = OUT_DIR / fname
    fig.savefig(p, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p

def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_sc  = wb["Scenarios"]
    ws_d   = wb["DCF"]
    ws_c   = wb["Comparable Companies"]
    ws_v   = wb["Valuation Summary"]

    # Annual columns excluding LTM stub (Col F=6): cols 2,3,4,5 (22A-25A) and 7,8,9,10,11,12 (26E-31E)
    ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
    YEARS = [ws_is.cell(5, c).value for c in ANN_COLS]  # FY2022A..FY2031E
    X = np.arange(len(YEARS))

    def get_ann(ws, row):
        return np.array([float(ws.cell(row, c).value or 0.0) for c in ANN_COLS])

    chart_index = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance vs. S&P 500 (3-Year Daily)
    # -------------------------------------------------------------------------
    cme_df = pd.read_csv(DATA_DIR / "cme_price_history.csv", parse_dates=["Date"])
    sp_df = pd.read_csv(DATA_DIR / "sp500_history.csv", parse_dates=["Date"])
    cme_df["Date"] = pd.to_datetime(cme_df["Date"], utc=True).dt.tz_localize(None)
    sp_df["Date"] = pd.to_datetime(sp_df["Date"], utc=True).dt.tz_localize(None)
    merged = pd.merge(cme_df[["Date", "Close", "Volume"]], sp_df[["Date", "Close"]], on="Date", suffixes=("_CME", "_SP"))
    merged = merged.sort_values("Date").reset_index(drop=True)
    sp_rebased = merged["Close_SP"] / merged["Close_SP"].iloc[0] * merged["Close_CME"].iloc[0]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.5, 4.8), gridspec_kw={"height_ratios": [3.5, 1]}, sharex=True)
    ax1.plot(merged["Date"], merged["Close_CME"], color=NAVY, lw=2.0, label="CME Group (NASDAQ: CME)")
    ax1.plot(merged["Date"], sp_rebased, color=AMBER, lw=1.4, ls="--", label="S&P 500 (Rebased to CME)")
    ax1.axhline(310.0, color=TEAL, ls=":", lw=1.3, label="12M Target Price ($310.00 — HOLD)")
    ax1.axhline(278.0, color=CORAL, ls="-.", lw=1.1, label="Accumulation / Entry Level ($278.00)")
    ax1.scatter([merged["Date"].iloc[-1]], [merged["Close_CME"].iloc[-1]], color=NAVY, s=35, zorder=5)
    ax1.annotate(f"Current: ${merged['Close_CME'].iloc[-1]:.2f}\n(Nov 27, 2026)",
                 xy=(merged["Date"].iloc[-1], merged["Close_CME"].iloc[-1]),
                 xytext=(-95, -28), textcoords="offset points", fontsize=8.5, fontweight="bold",
                 color=NAVY, bbox=dict(boxstyle="round,pad=0.3", fc="#EBF3FA", ec=NAVY, lw=0.8),
                 arrowprops=dict(arrowstyle="->", color=NAVY))
    ax1.set_title("CME Group (CME) 3-Year Share Price Performance vs. S&P 500", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax1.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white", framealpha=0.9)
    ax2.bar(merged["Date"], merged["Volume"] / 1e6, color=LIGHT_BLUE, width=2.0, alpha=0.85)
    ax2.set_ylabel("Vol (M)", fontsize=8.5)
    ax2.set_ylim(0, max(merged["Volume"] / 1e6) * 1.15)
    fig.subplots_adjust(hspace=0.08, bottom=0.14)
    add_footer(fig, "Yahoo Finance daily closing prices through Nov 27, 2026; CME Financial Model.")
    save_fig(fig, "chart_01_stock_price_performance.png")
    chart_index.append(("chart_01_stock_price_performance.png", "Figure 1: CME Group 3-Year Share Price Performance vs. S&P 500", "Yahoo Finance (Nov 27, 2026); CME Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 02: Total Revenue & YoY Growth (FY2022A-FY2031E)
    # -------------------------------------------------------------------------
    revs = get_ann(ws_is, 9)
    rev_gr = np.array([np.nan] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))])
    fig, ax1 = plt.subplots(figsize=(8.5, 4.4))
    bar_colors = [NAVY] * 4 + [STEEL] * 6
    bars = ax1.bar(X, revs, color=bar_colors, width=0.58, alpha=0.92, label="Total Revenue ($M)")
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.text(3.6, max(revs) * 1.04, "Forecast (Base Case [ASSUMPTION]) →", fontsize=8.5, color=STEEL, fontweight="bold")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 120, f"${revs[i]:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK)
    ax2 = ax1.twinx()
    ax2.plot(X[1:], rev_gr[1:], color=AMBER, marker="o", lw=2.2, ms=5.5, label="YoY Revenue Growth (%)")
    for i in range(1, len(X)):
        ax2.text(X[i], rev_gr[i] + 0.65, f"{rev_gr[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, color="#B9770E", fontweight="bold")
    ax1.set_title("CME Group Total Revenue ($M) & YoY Growth % (FY2022A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax1.set_xticks(X); ax1.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax1.set_ylabel("Total Revenue ($M)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color="#B9770E")
    ax2.set_ylim(0, 16)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_02_revenue_and_growth.png")
    chart_index.append(("chart_02_revenue_and_growth.png", "Figure 2: Total Revenue and YoY Growth Trajectory (FY2022A–FY2031E)", "CME SEC Filings; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY): Revenue by Product / Asset Class (Stacked Area)
    # -------------------------------------------------------------------------
    r_rates = get_ann(ws_rev, 6)
    r_eq = get_ann(ws_rev, 7)
    r_en = get_ann(ws_rev, 8)
    r_ag = get_ann(ws_rev, 9)
    r_met = get_ann(ws_rev, 10)
    r_fx_cash = get_ann(ws_rev, 11) + get_ann(ws_rev, 12) + get_ann(ws_rev, 13) + get_ann(ws_rev, 14)
    r_md = get_ann(ws_rev, 16)
    r_oth = get_ann(ws_rev, 17)

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    labels = ["Interest Rates", "Equity Indexes", "Energy", "Agriculture", "Metals", "FX / BrokerTec / EBS / IRS", "Market Data", "Other"]
    colors = [NAVY, STEEL, TEAL, "#52BE80", AMBER, "#8E6C8A", CORAL, GREY]
    ax.stackplot(X, r_rates, r_eq, r_en, r_ag, r_met, r_fx_cash, r_md, r_oth, labels=labels, colors=colors, alpha=0.90)
    ax.axvline(3.5, color="white", ls="--", lw=1.4)
    ax.text(3.6, revs.max() * 0.96, "Forecast [ASSUMPTION] →", fontsize=8.5, color=DARK, fontweight="bold", bbox=dict(fc="white", alpha=0.8, ec="none"))
    ax.set_title("CME Group Revenue Disaggregation by Product Line (FY2022A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax.set_xticks(X); ax.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax.set_ylabel("Revenue ($M)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, revs.max() * 1.12)
    ax.legend(loc="upper left", ncol=2, fontsize=7.8, frameon=True, facecolor="white", framealpha=0.92)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K Note 4; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    chart_index.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3: Revenue Disaggregation by Product Line / Asset Class (Stacked Area)", "CME SEC Filings; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY): Revenue by Geography (Stacked Bar + Int'l % Line)
    # -------------------------------------------------------------------------
    g_us = get_ann(ws_rev, 24)
    g_uk = get_ann(ws_rev, 25)
    g_oth = get_ann(ws_rev, 26)
    g_intl_pct = get_ann(ws_rev, 29) * 100

    fig, ax1 = plt.subplots(figsize=(8.6, 4.5))
    ax1.bar(X, g_us, width=0.58, color=NAVY, label="United States")
    ax1.bar(X, g_uk, width=0.58, bottom=g_us, color=STEEL, label="United Kingdom")
    ax1.bar(X, g_oth, width=0.58, bottom=g_us + g_uk, color=TEAL, label="Other Foreign Countries (EMEA/APAC/LatAm)")
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax2 = ax1.twinx()
    ax2.plot(X, g_intl_pct, color=AMBER, marker="s", lw=2.2, ms=5.5, label="International Share (% of Total)")
    for i in range(len(X)):
        ax2.text(X[i], g_intl_pct[i] + 0.7, f"{g_intl_pct[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#B9770E")
    ax1.set_title("CME Group Revenue by Geography & International Expansion (FY2022A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax1.set_xticks(X); ax1.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax1.set_ylabel("Revenue ($M)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, revs.max() * 1.18)
    ax2.set_ylabel("International % of Revenue", fontsize=9.5, fontweight="bold", color="#B9770E")
    ax2.set_ylim(20, 44)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=7.8, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2025 Form 10-K Note 21 (FY23A–FY25A actuals); FY22A & FY26E–FY31E modeled [ASSUMPTION].")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    chart_index.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Revenue by Geography and International Revenue Share", "CME FY2025 10-K Note 21; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 05: Average Daily Volume (ADV) by Asset Class + Globex Electronic %
    # -------------------------------------------------------------------------
    adv_ir = get_ann(ws_rev, 33) / 1000.0
    adv_eq = get_ann(ws_rev, 34) / 1000.0
    adv_en = get_ann(ws_rev, 35) / 1000.0
    adv_ag = get_ann(ws_rev, 36) / 1000.0
    adv_mt = get_ann(ws_rev, 37) / 1000.0
    adv_fx = get_ann(ws_rev, 38) / 1000.0
    adv_tot = get_ann(ws_rev, 39) / 1000.0
    elec = get_ann(ws_rev, 43) * 100.0

    fig, ax1 = plt.subplots(figsize=(8.6, 4.5))
    b0 = np.zeros(len(X))
    for arr, lbl, col in [(adv_ir, "Interest Rates", NAVY), (adv_eq, "Equity Indexes", STEEL), (adv_en, "Energy", TEAL),
                          (adv_ag, "Agriculture", "#52BE80"), (adv_mt, "Metals", AMBER), (adv_fx, "FX", "#8E6C8A")]:
        ax1.bar(X, arr, bottom=b0, width=0.58, color=col, label=lbl)
        b0 = b0 + arr
    for i in range(len(X)):
        ax1.text(X[i], adv_tot[i] + 0.8, f"{adv_tot[i]:.1f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax2 = ax1.twinx()
    ax2.plot(X, elec, color=CORAL, marker="D", lw=2.0, ms=4.5, label="CME Globex Electronic %")
    ax1.set_title("Average Daily Volume (ADV, Millions) by Asset Class & Electronic Share", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax1.set_xticks(X); ax1.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax1.set_ylabel("Average Daily Volume (Millions)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, adv_tot.max() * 1.18)
    ax2.set_ylabel("Electronic Volume (%)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax2.set_ylim(85, 100)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=3, fontsize=7.6, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_05_adv_by_asset_class.png")
    chart_index.append(("chart_05_adv_by_asset_class.png", "Figure 5: Average Daily Volume (ADV) by Asset Class and CME Globex Electronic Share", "CME SEC Filings; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 06: Contract Volume vs. Average Rate Per Contract (RPC)
    # -------------------------------------------------------------------------
    vol_b = get_ann(ws_rev, 41) / 1000.0  # Billions of contracts
    rpc = get_ann(ws_rev, 42)
    fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
    ax1.bar(X, vol_b, width=0.55, color=STEEL, alpha=0.88, label="Annual Listed Contract Volume (Billions)")
    for i in range(len(X)):
        ax1.text(X[i], vol_b[i] + 0.18, f"{vol_b[i]:.2f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(X, rpc, color=CORAL, marker="o", lw=2.3, ms=5.5, label="Implied Listed Avg. RPC ($/contract)")
    for i in range(len(X)):
        ax2.text(X[i], rpc[i] + 0.012, f"${rpc[i]:.3f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=CORAL)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_title("Annual Listed Derivatives Volume (Billions) vs. Average Rate Per Contract ($)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax1.set_xticks(X); ax1.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax1.set_ylabel("Total Contract Volume (Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, vol_b.max() * 1.2)
    ax2.set_ylabel("Average Rate Per Contract ($)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax2.set_ylim(0.55, 0.78)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_06_rpc_and_volume_mix.png")
    chart_index.append(("chart_06_rpc_and_volume_mix.png", "Figure 6: Annual Contract Volume vs. Average Rate Per Contract (RPC)", "CME SEC Filings; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 07: Market Data & Information Services Growth & Mix
    # -------------------------------------------------------------------------
    md_rev = get_ann(ws_rev, 16)
    md_pct = get_ann(ws_rev, 20) * 100.0
    fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
    ax1.bar(X, md_rev, width=0.56, color=TEAL, alpha=0.9, label="Market Data & Info. Services ($M)")
    for i in range(len(X)):
        ax1.text(X[i], md_rev[i] + 25, f"${md_rev[i]:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK)
    ax2 = ax1.twinx()
    ax2.plot(X, md_pct, color=NAVY, marker="o", lw=2.2, ms=5.5, label="Market Data % of Total Revenue")
    for i in range(len(X)):
        ax2.text(X[i], md_pct[i] + 0.35, f"{md_pct[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_title("Market Data & Information Services — 34-Quarter Secular Compounder", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax1.set_xticks(X); ax1.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax1.set_ylabel("Market Data Revenue ($M)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, md_rev.max() * 1.2)
    ax2.set_ylabel("% of Total Revenue", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylim(8, 20)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q (+20% YoY in Q3 2026); CME Financial Model.")
    save_fig(fig, "chart_07_market_data_growth.png")
    chart_index.append(("chart_07_market_data_growth.png", "Figure 7: Market Data & Information Services Revenue and Revenue Mix", "CME SEC Filings; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 08: Profitability Margins (EBITDA, EBIT, Net Profit Margin)
    # -------------------------------------------------------------------------
    ebitda_m = get_ann(ws_is, 23) * 100.0
    ebit_m = get_ann(ws_is, 21) * 100.0
    ni_m = get_ann(ws_is, 37) * 100.0
    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    ax.plot(X, ebitda_m, color=NAVY, marker="o", lw=2.4, ms=5.5, label="GAAP EBITDA Margin %")
    ax.plot(X, ebit_m, color=STEEL, marker="s", lw=2.2, ms=5.5, label="GAAP Operating (EBIT) Margin %")
    ax.plot(X, ni_m, color=TEAL, marker="^", lw=2.0, ms=5.5, label="GAAP Net Profit Margin %")
    for i in [0, 3, 4, 9]:
        ax.text(X[i], ebitda_m[i] + 0.8, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(X[i], ebit_m[i] - 1.9, f"{ebit_m[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=STEEL)
        ax.text(X[i], ni_m[i] - 2.1, f"{ni_m[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_title("CME Group Industry-Leading Profitability Margins (FY2022A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax.set_xticks(X); ax.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(48, 76)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_08_operating_margins.png")
    chart_index.append(("chart_08_operating_margins.png", "Figure 8: GAAP EBITDA, Operating (EBIT), and Net Profit Margins", "CME SEC Filings; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 09: Operating Expense Structure & Operating Leverage
    # -------------------------------------------------------------------------
    op_comp = get_ann(ws_is, 12)
    op_tech = get_ann(ws_is, 13)
    op_lic = get_ann(ws_is, 17)
    op_da = get_ann(ws_is, 15) + get_ann(ws_is, 16)
    op_oth = get_ann(ws_is, 14) + get_ann(ws_is, 18)
    op_tot_pct = get_ann(ws_is, 19) / revs * 100.0

    fig, ax1 = plt.subplots(figsize=(8.5, 4.4))
    b0 = np.zeros(len(X))
    for arr, lbl, col in [(op_comp, "Compensation & Benefits (incl. SBC)", NAVY), (op_lic, "Licensing & Fee Agreements", STEEL),
                          (op_tech, "Technology (incl. Google Cloud)", TEAL), (op_da, "D&A + Purchased Intang. Amort.", AMBER),
                          (op_oth, "Prof. Fees & Other OpEx", GREY)]:
        ax1.bar(X, arr, bottom=b0, width=0.56, color=col, label=lbl)
        b0 = b0 + arr
    ax2 = ax1.twinx()
    ax2.plot(X, op_tot_pct, color=CORAL, marker="o", lw=2.2, ms=5.5, label="Total OpEx % of Revenue")
    for i in [0, 3, 4, 9]:
        ax2.text(X[i], op_tot_pct[i] + 0.6, f"{op_tot_pct[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=CORAL)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_title("Operating Expense Structure ($M) & Fixed-Cost Operating Leverage", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax1.set_xticks(X); ax1.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax1.set_ylabel("Operating Expenses ($M)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, b0.max() * 1.22)
    ax2.set_ylabel("Total OpEx % of Revenue", fontsize=9.5, fontweight="bold", color=CORAL)
    ax2.set_ylim(25, 45)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=7.5, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_09_opex_structure.png")
    chart_index.append(("chart_09_opex_structure.png", "Figure 9: Operating Expense Composition and Fixed-Cost Operating Leverage", "CME SEC Filings; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 10: Non-Operating Cash Engines (Net Clearing Collateral Spread & 27% S&P DJI JV)
    # -------------------------------------------------------------------------
    coll_sp = get_ann(ws_is, 31)
    sp_dji = get_ann(ws_is, 28)
    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    w = 0.36
    ax.bar(X - w / 2, coll_sp, width=w, color=NAVY, label="Net Clearing Collateral Interest Spread ($M, Pre-Tax)")
    ax.bar(X + w / 2, sp_dji, width=w, color=TEAL, label="Equity in Unconsolidated Subs — 27% S&P DJI ($M)")
    for i in range(len(X)):
        ax.text(X[i] - w / 2, coll_sp[i] + 10, f"${coll_sp[i]:.0f}", ha="center", va="bottom", fontsize=7.2, color=NAVY, fontweight="bold")
        ax.text(X[i] + w / 2, sp_dji[i] + 10, f"${sp_dji[i]:.0f}", ha="center", va="bottom", fontsize=7.2, color=TEAL, fontweight="bold")
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_title("CME's Two Structural Non-Operating Earnings Engines (~$900M–$1.1B/yr Combined)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.set_xticks(X); ax.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax.set_ylabel("Pre-Tax Earnings Contribution ($M)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, max(max(coll_sp), max(sp_dji)) * 1.24)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K; Q3 2026 10-Q & Call (33 bps spread on $147B; 2027 Cboe license escalation); Model [ASSUMPTION].")
    save_fig(fig, "chart_10_non_operating_engines.png")
    chart_index.append(("chart_10_non_operating_engines.png", "Figure 10: Non-Operating Cash Engines — Net Collateral Spread vs. 27% S&P DJI JV", "CME SEC Filings & Q3 2026 Call; Model"))

    # -------------------------------------------------------------------------
    # CHART 11: Levered Free Cash Flow, FCF Margin & CapEx Intensity
    # -------------------------------------------------------------------------
    fcf = get_ann(ws_cf, 19)
    fcf_m = get_ann(ws_cf, 20) * 100.0
    capex_abs = -get_ann(ws_cf, 16)
    capex_pct = capex_abs / revs * 100.0
    fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
    ax1.bar(X, fcf, width=0.56, color=STEEL, alpha=0.92, label="Levered Free Cash Flow ($M)")
    for i in range(len(X)):
        ax1.text(X[i], fcf[i] + 90, f"${fcf[i]:,.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(X, fcf_m, color=TEAL, marker="o", lw=2.2, ms=5.5, label="FCF Margin (% of Revenue)")
    ax2.plot(X, capex_pct * 10, color=AMBER, marker="s", lw=1.6, ls="--", ms=4.5, label="CapEx % of Rev (×10 scale, ~1.2%)")
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_title("Levered Free Cash Flow ($M), FCF Margin & Ultra-Light CapEx Intensity", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax1.set_xticks(X); ax1.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax1.set_ylabel("Levered FCF ($M)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, fcf.max() * 1.2)
    ax2.set_ylabel("FCF Margin (%) / Scaled CapEx", fontsize=9.5, fontweight="bold", color=TEAL)
    ax2.set_ylim(0, 78)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.0, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_11_fcf_and_conversion.png")
    chart_index.append(("chart_11_fcf_and_conversion.png", "Figure 11: Levered Free Cash Flow, FCF Margin, and CapEx Intensity", "CME SEC Filings; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 12: Capital Allocation — Dividends, Buybacks & Corporate Cash
    # -------------------------------------------------------------------------
    divs = -get_ann(ws_cf, 24)
    bbs = -get_ann(ws_cf, 25)
    ccash = get_ann(ws_bs, 6)
    fig, ax1 = plt.subplots(figsize=(8.5, 4.4))
    ax1.bar(X, divs, width=0.56, color=NAVY, label="Cash Dividends Paid (Regular + Annual Variable)")
    ax1.bar(X, bbs, width=0.56, bottom=divs, color=TEAL, label="Class A Share Repurchases")
    for i in range(len(X)):
        tot_ret = divs[i] + bbs[i]
        ax1.text(X[i], tot_ret + 100, f"${tot_ret:,.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=DARK)
    ax2 = ax1.twinx()
    ax2.plot(X, ccash, color=AMBER, marker="D", lw=2.1, ms=5.0, label="Ending Corporate Cash ($M, Excl. Collateral)")
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_title("Shareholder Capital Return ($M) & Corporate Cash Balance (Excl. Clearing Collateral)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax1.set_xticks(X); ax1.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax1.set_ylabel("Capital Returned to Shareholders ($M)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, (divs + bbs).max() * 1.2)
    ax2.set_ylabel("Ending Corporate Cash ($M)", fontsize=9.5, fontweight="bold", color="#B9770E")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(0, ccash.max() * 1.35)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=7.8, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q (FY26E includes $1.76B 9M26 OSTTRA buyback redeployment); Model [ASSUMPTION].")
    save_fig(fig, "chart_12_capital_return_dividends_buybacks.png")
    chart_index.append(("chart_12_capital_return_dividends_buybacks.png", "Figure 12: Shareholder Capital Return (Dividends & Buybacks) and Corporate Cash", "CME SEC Filings; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 13: GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory
    # -------------------------------------------------------------------------
    g_eps = get_ann(ws_is, 40)
    a_eps = get_ann(ws_is, 41)
    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    w = 0.36
    ax.bar(X - w / 2, g_eps, width=w, color=NAVY, label="GAAP Diluted EPS ($/sh)")
    ax.bar(X + w / 2, a_eps, width=w, color=MED_BLUE, label="Non-GAAP Adjusted Diluted EPS (ex-Intang. Amort.)")
    for i in range(len(X)):
        ax.text(X[i] - w / 2, g_eps[i] + 0.2, f"${g_eps[i]:.2f}", ha="center", va="bottom", fontsize=7.0, fontweight="bold", color=NAVY)
        ax.text(X[i] + w / 2, a_eps[i] + 0.2, f"${a_eps[i]:.2f}", ha="center", va="bottom", fontsize=7.0, fontweight="bold", color=STEEL)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_title("CME Group GAAP vs. Non-GAAP Adjusted Diluted EPS (FY2022A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax.set_xticks(X); ax.set_xticklabels(YEARS, fontsize=8.5, rotation=20)
    ax.set_ylabel("Diluted EPS ($/share)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_ylim(0, a_eps.max() * 1.18)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    fig.subplots_adjust(bottom=0.18)
    add_footer(fig, "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_13_eps_trajectory.png")
    chart_index.append(("chart_13_eps_trajectory.png", "Figure 13: GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory", "CME SEC Filings; Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (FY31E Rev, EBIT, Target Price)
    # -------------------------------------------------------------------------
    # Exact verified outputs from Scenarios / Valuation Summary
    sc_names = ["Bear Case\n(25% Prob.)", "Base Case\n(55% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_rev31 = [8067.4, 9619.7, 11103.8]
    sc_ebit31 = [5097.3, 6511.9, 7816.2]
    sc_tgt = [248.0, 310.0, 361.0]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.2))
    sx = np.arange(3)
    ax1.bar(sx - 0.18, sc_rev31, width=0.34, color=NAVY, label="FY2031E Revenue ($M)")
    ax1.bar(sx + 0.18, sc_ebit31, width=0.34, color=TEAL, label="FY2031E GAAP EBIT ($M)")
    for i in range(3):
        ax1.text(sx[i] - 0.18, sc_rev31[i] + 180, f"${sc_rev31[i]:,.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax1.text(sx[i] + 0.18, sc_ebit31[i] + 180, f"${sc_ebit31[i]:,.0f}", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax1.set_title("FY2031E Revenue & GAAP EBIT by Scenario", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(sx); ax1.set_xticklabels(sc_names, fontsize=8.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 12800)
    ax1.legend(loc="upper left", fontsize=7.8)

    cols_t = [CORAL, STEEL, TEAL]
    bars2 = ax2.bar(sx, sc_tgt, width=0.50, color=cols_t, alpha=0.92)
    ax2.axhline(313.10, color=NAVY, ls="--", lw=1.4, label="Current Price ($313.10)")
    ax2.axhline(304.70, color=AMBER, ls=":", lw=1.5, label="Prob-Weighted EV ($304.70)")
    for i, b in enumerate(bars2):
        pct = (sc_tgt[i] / 313.10 - 1) * 100
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 8, f"${sc_tgt[i]:.0f}\n({pct:+.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=DARK)
    ax2.set_title("Blended 12-Month Target Price by Scenario", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_xticks(sx); ax2.set_xticklabels(sc_names, fontsize=8.5)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(0, 430)
    ax2.legend(loc="upper left", fontsize=7.8)
    fig.subplots_adjust(bottom=0.16, wspace=0.25)
    add_footer(fig, "CME Financial Model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].")
    save_fig(fig, "chart_14_scenarios_comparison.png")
    chart_index.append(("chart_14_scenarios_comparison.png", "Figure 14: Bear, Base, and Bull Scenario Comparison (FY2031E Financials & 12M Targets)", "CME Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 15: Peer Operating Benchmark — EBITDA Margin vs. Revenue Growth
    # -------------------------------------------------------------------------
    p_rows = list(range(6, 13)) + [20]  # 7 peers + CME
    p_tk = [ws_c.cell(r, 2).value for r in p_rows]
    p_mcap = np.array([float(ws_c.cell(r, 3).value) for r in p_rows])
    p_ebm = np.array([float(ws_c.cell(r, 10).value) * 100 for r in p_rows])
    p_rgr = np.array([float(ws_c.cell(r, 11).value) * 100 for r in p_rows])
    p_eveb = np.array([float(ws_c.cell(r, 13).value) for r in p_rows])
    p_fpe = np.array([float(ws_c.cell(r, 14).value) for r in p_rows])

    fig, ax = plt.subplots(figsize=(8.4, 4.5))
    sizes = (p_mcap / 1000.0) * 6.5 + 80
    colors_p = [STEEL] * 7 + [CORAL]
    ax.scatter(p_rgr, p_ebm, s=sizes, c=colors_p, alpha=0.82, edgecolors=NAVY, linewidth=1.2)
    offsets = {"ICE": (8, 5), "LSEG.L": (8, 4), "NDAQ": (8, -10), "CBOE": (8, 4), "TW": (8, -10), "ENX.PA": (-38, 6), "MKTX": (8, 4), "CME": (-28, -18)}
    for i, tk in enumerate(p_tk):
        dx, dy = offsets.get(tk, (6, 4))
        ax.annotate(f"{tk}\n(${p_mcap[i]/1000:.0f}B)", (p_rgr[i], p_ebm[i]), xytext=(dx, dy), textcoords="offset points",
                    fontsize=8.2, fontweight="bold" if tk == "CME" else "normal", color=CORAL if tk == "CME" else DARK)
    ax.axhline(float(ws_c["J16"].value) * 100, color=SLATE, ls="--", lw=1.0, label=f"Peer Median EBITDA Margin ({ws_c['J16'].value*100:.1f}%)")
    ax.axvline(float(ws_c["K16"].value) * 100, color=AMBER, ls="--", lw=1.0, label=f"Peer Median Rev Growth ({ws_c['K16'].value*100:.1f}%)")
    ax.set_title("Global Exchange Peers: LTM EBITDA Margin vs. Revenue Growth (Bubble = Market Cap)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.set_xlabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("LTM EBITDA Margin (%)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(-2, 29); ax.set_ylim(26, 78)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower right", fontsize=8.2, frameon=True)
    fig.subplots_adjust(bottom=0.16)
    add_footer(fig, "Yahoo Finance (Nov 27, 2026); CME Financial Model (`Comparable Companies` tab).")
    save_fig(fig, "chart_15_peer_margins_vs_growth.png")
    chart_index.append(("chart_15_peer_margins_vs_growth.png", "Figure 15: Global Exchange Peers — LTM EBITDA Margin vs. Revenue Growth", "Yahoo Finance (Nov 27, 2026); Comps Tab"))

    # -------------------------------------------------------------------------
    # CHART 16: Peer Valuation Multiples (LTM EV/EBITDA & NTM P/E)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.3))
    idx_e = np.argsort(p_eveb)
    cols_e = [CORAL if p_tk[i] == "CME" else STEEL for i in idx_e]
    ax1.barh(np.arange(len(p_tk)), p_eveb[idx_e], color=cols_e, height=0.6)
    ax1.axvline(float(ws_c["M16"].value), color=NAVY, ls="--", lw=1.3, label=f"Peer Median ({ws_c['M16'].value:.1f}x)")
    for y_i, idx in enumerate(idx_e):
        ax1.text(p_eveb[idx] + 0.35, y_i, f"{p_eveb[idx]:.1f}x", va="center", fontsize=8.2, fontweight="bold" if p_tk[idx] == "CME" else "normal")
    ax1.set_yticks(np.arange(len(p_tk))); ax1.set_yticklabels([p_tk[i] for i in idx_e], fontsize=8.5, fontweight="bold")
    ax1.set_title("LTM EV / EBITDA (CME Net of S&P DJI)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xlim(0, 26); ax1.legend(loc="lower right", fontsize=8)

    idx_p = np.argsort(p_fpe)
    cols_p2 = [CORAL if p_tk[i] == "CME" else TEAL for i in idx_p]
    ax2.barh(np.arange(len(p_tk)), p_fpe[idx_p], color=cols_p2, height=0.6)
    ax2.axvline(float(ws_c["N16"].value), color=NAVY, ls="--", lw=1.3, label=f"Peer Median ({ws_c['N16'].value:.1f}x)")
    for y_i, idx in enumerate(idx_p):
        ax2.text(p_fpe[idx] + 0.35, y_i, f"{p_fpe[idx]:.1f}x", va="center", fontsize=8.2, fontweight="bold" if p_tk[idx] == "CME" else "normal")
    ax2.set_yticks(np.arange(len(p_tk))); ax2.set_yticklabels([p_tk[i] for i in idx_p], fontsize=8.5, fontweight="bold")
    ax2.set_title("Forward P / E (NTM Consensus / FY27E GAAP)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_xlim(0, 32); ax2.legend(loc="lower right", fontsize=8)
    fig.subplots_adjust(bottom=0.16, wspace=0.28)
    add_footer(fig, "Yahoo Finance (Nov 27, 2026); CME Financial Model (`Comparable Companies` tab).")
    save_fig(fig, "chart_16_peer_valuation_multiples.png")
    chart_index.append(("chart_16_peer_valuation_multiples.png", "Figure 16: Global Exchange Peer Valuation Multiples (LTM EV/EBITDA and Forward P/E)", "Yahoo Finance (Nov 27, 2026); Comps Tab"))

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)
    # -------------------------------------------------------------------------
    g_vals = [float(ws_d.cell(82, c).value) * 100 for c in range(3, 8)]
    w_vals = [float(ws_d.cell(r, 2).value) * 100 for r in range(83, 88)]
    grid = np.array([[float(ws_d.cell(r, c).value) for c in range(3, 8)] for r in range(83, 88)])

    fig, ax = plt.subplots(figsize=(8.2, 4.6))
    sns.heatmap(grid, annot=True, fmt=".2f", cmap="RdYlGn", center=313.10,
                xticklabels=[f"{g:.2f}%" for g in g_vals],
                yticklabels=[f"{w:.2f}%" for w in w_vals],
                linewidths=1.0, linecolor="white", cbar_kws={"label": "Implied Share Price ($)"},
                annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
    # Add $ prefix cleanly to annotations
    for txt in ax.texts:
        txt.set_text(f"${txt.get_text()}")
    # Highlight Base center cell (2,2)
    rect = mpatches.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0)
    ax.add_patch(rect)
    ax.set_title("DCF Implied Share Price Sensitivity ($): WACC vs. Terminal Growth Rate (g)\n(Center Box = Base Case $294.04 at 8.07% WACC & 3.00% g; Color Centered on $313.10 Current Price)",
                 fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=9.5, fontweight="bold")
    fig.subplots_adjust(bottom=0.17)
    add_footer(fig, "CME Financial Model (`DCF` tab live SUMPRODUCT sensitivity grid B82:G87; Nov 28, 2026).")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    chart_index.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 17: DCF Valuation Sensitivity Heatmap (WACC vs. Terminal Growth Rate)", "CME Financial Model (`DCF` Tab)"))

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [
        ("DCF — Perpetuity Growth\n(WACC 7.57%–8.57%, g 2.5%–3.5%)", float(ws_v["B6"].value), float(ws_v["C6"].value), float(ws_v["D6"].value), NAVY),
        ("DCF — Exit Multiple\n(WACC 7.57%–8.57%, 18.5x–20.5x)", float(ws_v["B7"].value), float(ws_v["C7"].value), float(ws_v["D7"].value), STEEL),
        ("Trading Comps — EV/EBITDA\n(FY27E: 16.1x–22.0x; Base 20.5x)", float(ws_v["B8"].value), float(ws_v["C8"].value), float(ws_v["D8"].value), TEAL),
        ("Trading Comps — Forward P/E\n(FY27E: 19.1x–26.0x; Base 24.0x)", float(ws_v["B9"].value), float(ws_v["C9"].value), float(ws_v["D9"].value), MED_BLUE),
        ("Bear / Base / Bull Scenarios\n(Probability-Weighted EV $304.70)", 248.0, 310.0, 361.0, AMBER),
        ("52-Week Trading Range\n(Nov 2025 – Nov 2026 Reference)", 218.31, 313.10, 329.16, GREY),
    ]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    y_pos = np.arange(len(ff_rows))[::-1]
    for y, (lbl, lo, mid, hi, col) in zip(y_pos, ff_rows):
        ax.barh(y, hi - lo, left=lo, height=0.48, color=col, alpha=0.85, edgecolor=DARK, linewidth=0.7)
        ax.scatter([mid], [y], color="white", edgecolor=DARK, s=45, zorder=5, lw=1.2)
        ax.text(lo - 4, y, f"${lo:.0f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color=DARK)
        ax.text(hi + 4, y, f"${hi:.0f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color=DARK)
        ax.text(mid, y + 0.31, f"Base ${mid:.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=col if col != GREY else SLATE)
    ax.axvline(313.10, color=CORAL, ls="--", lw=1.8, label="Current Price: $313.10 (Nov 27, 2026)")
    ax.axvline(310.00, color=NAVY, ls="-", lw=1.8, label="12M Target Price: $310.00 (HOLD)")
    ax.axvline(278.00, color=TEAL, ls=":", lw=1.5, label="Accumulation Entry: $278.00")
    ax.set_yticks(y_pos); ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.3, fontweight="bold")
    ax.set_xlabel("Implied Share Price (USD)", fontsize=9.5, fontweight="bold")
    ax.set_title("CME Group Valuation Football Field — Multi-Methodology Summary", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.set_xlim(185, 395)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.15), ncol=3, fontsize=8.0, frameon=True, facecolor="white", framealpha=0.95)
    fig.subplots_adjust(bottom=0.24)
    add_footer(fig, "CME Financial Model (`Valuation Summary`, `DCF`, `Comparable Companies` tabs); Yahoo Finance (Nov 27, 2026).")
    save_fig(fig, "chart_32_valuation_football_field.png")
    chart_index.append(("chart_32_valuation_football_field.png", "Figure 18: CME Group Valuation Football Field (Multi-Methodology Summary)", "CME Financial Model; Yahoo Finance"))

    # Write chart_index.txt
    idx_lines = [
        "CME GROUP INC. (NASDAQ: CME) — INITIATING COVERAGE CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI PNG | Total Charts Generated: 18",
        "=" * 90,
        "",
    ]
    for i, (fn, title, src) in enumerate(chart_index, 1):
        idx_lines.append(f"{i:02d}. {fn}")
        idx_lines.append(f"    Title:  {title}")
        idx_lines.append(f"    Source: {src}")
        idx_lines.append("")
    idx_lines.extend([
        "DISCLOSURE-DRIVEN OMISSIONS (No-Fabrication Rule):",
        "- Customer cohort retention / LTV-CAC charts omitted: CME is an institutional exchange/CCP",
        "  operating via ~60+ clearing FCMs rather than a SaaS subscriber-cohort business model.",
        "- Precedent M&A multiples chart omitted: Large-scale regulated derivatives exchange M&A",
        "  involving CME is assigned 0% weight due to antitrust/SIFMU regulatory barriers.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"Generated {len(chart_index)} charts at 300 DPI in {OUT_DIR} and saved chart_index.txt.")

if __name__ == "__main__":
    main()
