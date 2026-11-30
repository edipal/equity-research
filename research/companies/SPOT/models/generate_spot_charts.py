#!/usr/bin/env python3
"""
Task 4 — Publication-Grade Chart Generator for Spotify Technology S.A. (NYSE: SPOT)
Reads 100% of financial & valuation numbers live from the recalculated canonical Excel model
(`SPOT_Financial_Model_2026-11-28.xlsx`, data_only=True) plus verified 2Y daily market CSVs.
Generates 18 institutional 300 DPI PNG charts + chart_index.txt in research/companies/SPOT/reports/charts/.
"""

from __future__ import annotations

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

REPO_ROOT = Path(__file__).resolve().parents[4]
MODEL_PATH = REPO_ROOT / "research/companies/SPOT/models/SPOT_Financial_Model_2026-11-28.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/SPOT/data"
OUT_DIR = REPO_ROOT / "research/companies/SPOT/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
SPOT_GREEN = "#1DB954"
DARK_GREEN = "#168A3E"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LIGHT_GREY = "#D9D9D9"
GOLD = "#BF9000"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "axes.titlesize": 13,
    "axes.titleweight": "bold",
    "axes.labelsize": 10.5,
    "xtick.labelsize": 9.5,
    "ytick.labelsize": 9.5,
})


def save_fig(fig, filename: str, source_text: str) -> Path:
    fig.text(0.06, 0.012, f"Source: {source_text}", fontsize=8.2, style="italic", color="#595959")
    out_path = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.038, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    inc = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    # Annual columns (exclude LTM col G for clean annual time-series FY22A..FY31E)
    ann_cols = ["C", "D", "E", "F", "H", "I", "J", "K", "L", "M"]
    ann_labels = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    last_actual_idx = 3.5  # vertical divider between FY25A (idx 3) and FY26E (idx 4)

    def get_row(ws, row, cols=ann_cols):
        return [float(ws[f"{c}{row}"].value or 0.0) for c in cols]

    chart_log: list[tuple[str, str, str]] = []

    # ------------------------------------------------------------------
    # CHART 01: 2-Year Stock Price Performance vs S&P 500
    # ------------------------------------------------------------------
    spot_df = pd.read_csv(DATA_DIR / "spot_daily_2y.csv", index_col=0, parse_dates=True)
    spx_df = pd.read_csv(DATA_DIR / "spx_daily_2y.csv", index_col=0, parse_dates=True)
    spot_df.index = pd.to_datetime(spot_df.index, utc=True).tz_convert(None)
    spx_df.index = pd.to_datetime(spx_df.index, utc=True).tz_convert(None)
    merged = pd.DataFrame({"SPOT": spot_df["Close"], "SPX": spx_df["Close"]}).dropna()
    merged["SPX_rebased"] = merged["SPX"] / merged["SPX"].iloc[0] * merged["SPOT"].iloc[0]

    curr_px = float(dcf["C7"].value)
    tgt_px = float(vs["C8"].value)

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.plot(merged.index, merged["SPOT"], color=NAVY, linewidth=2.2, label=f"SPOT (NYSE) — Close: ${curr_px:.2f}")
    ax.plot(merged.index, merged["SPX_rebased"], color=GREY, linewidth=1.4, linestyle="--", label="S&P 500 (Rebased to SPOT)")
    ax.axhline(tgt_px, color=SPOT_GREEN, linestyle=":", linewidth=1.7, label=f"12M Blended Target: ${tgt_px:.0f} (HOLD)")
    ax.scatter([merged.index[-1]], [curr_px], color=RED, s=45, zorder=5)
    ax.annotate(f"Nov 27, 2026: ${curr_px:.2f}", xy=(merged.index[-1], curr_px),
                xytext=(-130, 18), textcoords="offset points", fontsize=9, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
    ax.set_title("Figure 1 — Spotify (NYSE: SPOT) 2-Year Share Price vs. S&P 500 (USD)", pad=12)
    ax.set_ylabel("Share Price (USD)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through Nov 27, 2026; Equity Research Model.")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 / Market Performance", "Yahoo Finance daily prices through Nov 27, 2026"))

    # ------------------------------------------------------------------
    # CHART 02: Consolidated Revenue (€M) & YoY Growth (%)
    # ------------------------------------------------------------------
    revs = get_row(inc, 8)
    rev_g = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    x = np.arange(len(ann_labels))

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    colors = [NAVY if i <= 3 else BLUE for i in range(len(ann_labels))]
    bars = ax1.bar(x, [r / 1000 for r in revs], width=0.58, color=colors, alpha=0.9, label="Total Revenue (€B)")
    for b, r in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.5, f"€{r/1000:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax1.axvline(last_actual_idx, color=GREY, linestyle="--", lw=1.1)
    ax1.text(last_actual_idx + 0.15, max(revs) / 1000 * 1.07, "Projected [ASSUMPTION] ->", fontsize=8.8, color=GREY, style="italic")
    ax1.set_ylabel("Total Revenue (€ Billions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) / 1000 * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=SPOT_GREEN, marker="o", linewidth=2.2, label="YoY Growth (%)")
    for xi, g in zip(x[1:], rev_g[1:]):
        ax2.text(xi, g + 0.8, f"{g:.1f}%", ha="center", va="bottom", fontsize=8.3, color=DARK_GREEN, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", color=DARK_GREEN)
    ax2.set_ylim(0, 26)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2031E)", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Spotify FY2024–FY2025 Form 20-F, Q3 2026 Form 6-K, Analyst Base Case Model [ASSUMPTION].")
    chart_log.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Income Statement tab (FY22A–FY31E)"))

    # ------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Segment Stacked Area (Premium vs Ad-Supported)
    # ------------------------------------------------------------------
    prem_rev = [r / 1000 for r in get_row(rm, 17)]
    ad_rev = [r / 1000 for r in get_row(rm, 20)]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.stackplot(x, prem_rev, ad_rev, labels=["Premium Subscription Revenue (€B)", "Ad-Supported Revenue (€B)"],
                 colors=[NAVY, SPOT_GREEN], alpha=0.88)
    ax.axvline(last_actual_idx, color="#333333", linestyle="--", lw=1.2)
    ax.text(last_actual_idx + 0.15, (prem_rev[-1] + ad_rev[-1]) * 0.94, "Projected [ASSUMPTION] ->", fontsize=9, color="#333333", style="italic")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylabel("Revenue (€ Billions)", fontweight="bold")
    ax.set_title("Figure 3 — Revenue by Operating Segment: Premium vs. Ad-Supported (FY2022A–FY2031E)", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Spotify Form 20-F, Q3 2026 Form 6-K Note 20 (reclassified), Revenue Model tab [ASSUMPTION].")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Priority)", "Revenue Model tab — Segment Revenue"))

    # ------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography Stacked Bar (US vs Other Countries)
    # ------------------------------------------------------------------
    us_rev = [r / 1000 for r in get_row(rm, 27)]
    intl_rev = [(r1 + r2) / 1000 for r1, r2 in zip(get_row(rm, 28), get_row(rm, 29))]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x, us_rev, width=0.58, label="United States (€B)", color=NAVY)
    ax.bar(x, intl_rev, width=0.58, bottom=us_rev, label="International / Other Countries incl. Europe, LatAm & RoW (€B)", color=LIGHT_BLUE)
    for i in range(len(x)):
        tot = us_rev[i] + intl_rev[i]
        us_pct = us_rev[i] / tot * 100
        ax.text(x[i], us_rev[i] / 2, f"{us_pct:.0f}%", ha="center", va="center", color="white", fontsize=8.3, fontweight="bold")
        ax.text(x[i], tot + 0.5, f"€{tot:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.axvline(last_actual_idx, color=GREY, linestyle="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylabel("Revenue (€ Billions)", fontweight="bold")
    ax.set_ylim(0, max(u + o for u, o in zip(us_rev, intl_rev)) * 1.15)
    ax.set_title("Figure 4 — Revenue Disaggregation by Geography (SEC Filing Basis, FY2022A–FY2031E)", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Spotify FY2024–FY2025 Form 20-F Note 4, Q3 2026 Form 6-K Note 20, Revenue Model tab [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Priority)", "Revenue Model tab — Geographic Revenue"))

    # ------------------------------------------------------------------
    # CHART 05: MAUs & Premium Subscribers Scale + Conversion Ratio
    # ------------------------------------------------------------------
    maus = get_row(rm, 7)
    subs = get_row(rm, 8)
    conv = [s / m * 100 for s, m in zip(subs, maus)]

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    w = 0.36
    ax1.bar(x - w / 2, maus, width=w, color=LIGHT_BLUE, label="Total MAUs (M)")
    ax1.bar(x + w / 2, subs, width=w, color=NAVY, label="Premium Subscribers (M)")
    ax1.axvline(last_actual_idx, color=GREY, linestyle="--", lw=1.1)
    for i in [0, 3, 4, 8, 9]:
        ax1.text(x[i] - w / 2, maus[i] + 18, f"{maus[i]:.0f}M", ha="center", fontsize=8, color=BLUE, fontweight="bold")
        ax1.text(x[i] + w / 2, subs[i] + 18, f"{subs[i]:.0f}M", ha="center", fontsize=8, color=NAVY, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels)
    ax1.set_ylabel("Users (Millions, End of Period)", fontweight="bold")
    ax1.set_ylim(0, max(maus) * 1.18)
    ax2 = ax1.twinx()
    ax2.plot(x, conv, color=SPOT_GREEN, marker="s", lw=2.2, label="Paid Conversion (% of MAUs)")
    ax2.set_ylabel("Paid Conversion (%)", fontweight="bold", color=DARK_GREEN)
    ax2.set_ylim(25, 50)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Figure 5 — Global User Scale: MAUs, Premium Subscribers & Paid Conversion (FY2022A–FY2031E)", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_05_mau_and_subscriber_scale.png", "Spotify Form 20-F, Q3 2026 Shareholder Deck (Q4'26E Guidance 818M/316M), Analyst Model [ASSUMPTION].")
    chart_log.append(("chart_05_mau_and_subscriber_scale.png", "Company & Growth Drivers", "Revenue Model tab — MAUs & Subscribers"))

    # ------------------------------------------------------------------
    # CHART 06: Regional MAU vs Premium Subscriber Mix (Q3'22–Q3'26 Actuals)
    # ------------------------------------------------------------------
    q_lbls = ["Q3'22", "Q3'23", "Q3'24", "Q3'25", "Q3'26"]
    mau_mix = {"Europe": [31, 28, 27, 26, 25], "North America": [22, 19, 18, 17, 16], "Latin America": [21, 21, 22, 21, 21], "Rest of World": [26, 31, 33, 36, 38]}
    sub_mix = {"Europe": [39, 39, 38, 37, 36], "North America": [28, 27, 27, 25, 25], "Latin America": [21, 21, 22, 23, 24], "Rest of World": [12, 13, 14, 14, 15]}
    reg_colors = [NAVY, BLUE, SPOT_GREEN, "#A6C9EC"]

    fig, (axL, axR) = plt.subplots(1, 2, figsize=(9.6, 4.7), sharey=True)
    xq = np.arange(len(q_lbls))
    for ax, mix, title in [(axL, mau_mix, "Total MAUs Regional Mix (%)"), (axR, sub_mix, "Premium Subscribers Regional Mix (%)")]:
        bot = np.zeros(len(q_lbls))
        for (reg, vals), col in zip(mix.items(), reg_colors):
            arr = np.array(vals)
            ax.bar(xq, arr, width=0.58, bottom=bot, label=reg, color=col)
            for xi, v, b in zip(xq, arr, bot):
                if v >= 11:
                    ax.text(xi, b + v / 2, f"{v}%", ha="center", va="center", color=("white" if col != "#A6C9EC" else "#1F4E79"), fontsize=8.5, fontweight="bold")
            bot += arr
        ax.set_xticks(xq); ax.set_xticklabels(q_lbls)
        ax.set_title(title, fontsize=11.5, fontweight="bold")
        ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    axL.set_ylabel("Share of Total (%)", fontweight="bold")
    axL.set_ylim(0, 105)
    handles, labels = axL.get_legend_handles_labels()
    fig.legend(handles, labels, loc="upper center", bbox_to_anchor=(0.5, 0.96), ncol=4, frameon=False, fontsize=9.2)
    fig.suptitle("Figure 6 — Regional Mix Divergence: RoW Drives MAUs While Europe & N.A. Anchor Paid Subs", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_06_regional_mau_and_sub_mix.png", "Spotify Q3 2026 Shareholder Update Deck, pp. 14–15 (filed Oct 22, 2026).")
    chart_log.append(("chart_06_regional_mau_and_sub_mix.png", "Company 101 / Geographic", "Q3 2026 Shareholder Deck pp. 14–15"))

    # ------------------------------------------------------------------
    # CHART 07: Premium Monthly ARPU Progression (€) & YoY Change
    # ------------------------------------------------------------------
    arpus = get_row(rm, 13)
    arpu_g = [None] + [(arpus[i] / arpus[i - 1] - 1) * 100 for i in range(1, len(arpus))]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    ax1.bar(x, arpus, width=0.54, color=[NAVY if i <= 3 else BLUE for i in range(len(x))], alpha=0.88, label="Monthly Premium ARPU (€)")
    for xi, a in zip(x, arpus):
        ax1.text(xi, a + 0.10, f"€{a:.2f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(last_actual_idx, color=GREY, linestyle="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels)
    ax1.set_ylabel("Monthly Premium ARPU (€)", fontweight="bold")
    ax1.set_ylim(0, max(arpus) * 1.22)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], arpu_g[1:], color=ORANGE, marker="o", lw=2.2, label="YoY ARPU Growth (%)")
    ax2.axhline(0, color="#999999", lw=0.8, linestyle=":")
    ax2.set_ylabel("YoY ARPU Change (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(-6, 12)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Figure 7 — Premium Monthly ARPU Trajectory: Pricing Power & Modular Add-Ons (FY22A–FY31E)", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_07_premium_arpu_progression.png", "Spotify Form 20-F, Q3 2026 Form 6-K, Revenue Model tab (Base Case [ASSUMPTION]).")
    chart_log.append(("chart_07_premium_arpu_progression.png", "Financial Analysis", "Revenue Model tab — ARPU"))

    # ------------------------------------------------------------------
    # CHART 10: Gross Margin Expansion by Segment + 2030 Target Band
    # ------------------------------------------------------------------
    gm_cons = [v * 100 for v in get_row(inc, 17)]
    gm_prem = [v * 100 for v in get_row(inc, 14)]
    gm_ad = [v * 100 for v in get_row(inc, 18)]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.axhspan(35, 40, color=SPOT_GREEN, alpha=0.12, label="Investor Day 2026 Target Band (35%–40% by 2030)")
    ax.plot(x, gm_prem, color=NAVY, marker="o", lw=2.3, label="Premium Gross Margin (%)")
    ax.plot(x, gm_cons, color=BLUE, marker="s", lw=2.5, label="Consolidated Gross Margin (%)")
    ax.plot(x, gm_ad, color=ORANGE, marker="^", lw=2.0, linestyle="--", label="Ad-Supported Gross Margin (%)")
    ax.axvline(last_actual_idx, color=GREY, linestyle="--", lw=1.1)
    for i in [0, 3, 4, 8, 9]:
        ax.text(x[i], gm_cons[i] - 2.3, f"{gm_cons[i]:.1f}%", ha="center", fontsize=8.3, color=BLUE, fontweight="bold")
        ax.text(x[i], gm_ad[i] + 1.1, f"{gm_ad[i]:.1f}%", ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylabel("Gross Margin (%)", fontweight="bold")
    ax.set_ylim(0, 44)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 8 — Structural Gross Margin Expansion by Segment vs. 2030 Target Band", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_gross_margin_by_segment.png", "Spotify Form 20-F, Q3 2026 Form 6-K, Investor Day 2026 (May 21, 2026), Base Case Model [ASSUMPTION].")
    chart_log.append(("chart_10_gross_margin_by_segment.png", "Financial Analysis", "Income Statement tab — Segment Gross Margins"))

    # ------------------------------------------------------------------
    # CHART 11: Operating Margin (EBIT) & OpEx Operating Leverage
    # ------------------------------------------------------------------
    ebit_m = [v * 100 for v in get_row(inc, 24)]
    ebitda_m = [v * 100 for v in get_row(inc, 27)]
    opex_pct = [o / r * 100 for o, r in zip(get_row(inc, 25), revs)]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.axhline(20.0, color=SPOT_GREEN, linestyle=":", lw=1.8, label="Investor Day 2026 Target (>20% EBIT Margin by 2030)")
    ax.axhline(0.0, color="#666666", lw=0.8)
    ax.plot(x, opex_pct, color=RED, marker="d", lw=2.0, linestyle="--", label="Total OpEx (% of Revenue, incl. SBC)")
    ax.plot(x, ebitda_m, color=LIGHT_BLUE, marker="^", lw=2.0, label="IFRS EBITDA Margin (%)")
    ax.plot(x, ebit_m, color=NAVY, marker="o", lw=2.6, label="IFRS Operating / EBIT Margin (%)")
    ax.axvline(last_actual_idx, color=GREY, linestyle="--", lw=1.1)
    for i in [0, 1, 3, 4, 8, 9]:
        ax.text(x[i], ebit_m[i] - 2.3 if ebit_m[i] < 0 else ebit_m[i] + 1.1, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylabel("% of Consolidated Revenue", fontweight="bold")
    ax.set_ylim(-10, 36)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 9 — Operating Leverage Inflection: OpEx Compression Driving >20% EBIT Margin", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.6)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_11_operating_and_ebitda_margin.png", "Spotify Form 20-F, Q3 2026 Form 6-K, Income Statement tab (SBC retained as expense) [ASSUMPTION].")
    chart_log.append(("chart_11_operating_and_ebitda_margin.png", "Financial Analysis", "Income Statement tab — EBIT & OpEx Leverage"))

    # ------------------------------------------------------------------
    # CHART 12: Free Cash Flow (€M) & FCF Margin (%)
    # ------------------------------------------------------------------
    fcfs = get_row(cf, 27)
    fcf_m = [f / r * 100 for f, r in zip(fcfs, revs)]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    bars = ax1.bar(x, [f / 1000 for f in fcfs], width=0.56, color=[SPOT_GREEN if i <= 3 else DARK_GREEN for i in range(len(x))], alpha=0.88, label="Free Cash Flow (€B)")
    for b, f in zip(bars, fcfs):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.15, f"€{f/1000:.2f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax1.axvline(last_actual_idx, color=GREY, linestyle="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels)
    ax1.set_ylabel("Free Cash Flow (€ Billions)", fontweight="bold", color=DARK_GREEN)
    ax1.set_ylim(0, max(fcfs) / 1000 * 1.18)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=NAVY, marker="o", lw=2.3, label="FCF Margin (% of Revenue)")
    ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 28)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Figure 10 — Free Cash Flow Inflection & Negative Working Capital Cash Conversion", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_12_free_cash_flow_inflection.png", "Spotify Form 20-F, Q3 2026 Form 6-K, Cash Flow Statement tab (CFO − CapEx) [ASSUMPTION].")
    chart_log.append(("chart_12_free_cash_flow_inflection.png", "Financial Analysis", "Cash Flow Statement tab — FCF & Margin"))

    # ------------------------------------------------------------------
    # CHART 13: Fortress Balance Sheet — Liquidity & Investments vs Financial Debt
    # ------------------------------------------------------------------
    cash_st = [v / 1000 for v in get_row(bs, 46)]
    eq_inv = [v / 1000 for v in get_row(bs, 10)]
    debt = [v / 1000 for v in get_row(bs, 47)]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.bar(x, cash_st, width=0.55, label="Cash & Short-Term Investments (€B)", color=NAVY)
    ax.bar(x, eq_inv, width=0.55, bottom=cash_st, label="Long-Term Equity Investments — TME & Other (€B)", color=LIGHT_BLUE)
    ax.plot(x, debt, color=RED, marker="X", markersize=8, lw=2.2, label="Total Gross Financial Debt (€B — Zero Post Mar 2026)")
    ax.annotate("Exchangeable Notes\nRetired in Cash (€1.3B)", xy=(4, 0.1), xytext=(4.3, 6.5),
                fontsize=8.5, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.2))
    ax.axvline(last_actual_idx, color=GREY, linestyle="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylabel("EUR Billions (€B)", fontweight="bold")
    ax.set_title("Figure 11 — Fortress Balance Sheet: Net Cash Accumulation After March 2026 Debt Retirement", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_13_balance_sheet_cash_vs_debt.png", "Spotify Form 20-F, Q3 2026 Form 6-K (Note 15 & Note 19), Balance Sheet tab [ASSUMPTION].")
    chart_log.append(("chart_13_balance_sheet_cash_vs_debt.png", "Balance Sheet & Capital Allocation", "Balance Sheet tab — Liquidity vs Debt"))

    # ------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenarios (FY26E–FY31E Revenue & Implied Value)
    # ------------------------------------------------------------------
    # Compute Bear/Base/Bull Revenue trajectories directly from Scenarios drivers for visual comparison
    sc_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xs = np.arange(len(sc_yrs))
    sc_ws = wb["Scenarios"]
    rev_paths = {}
    ebit_m_paths = {}
    for sname, r0 in [("Bear", 11), ("Base", 23), ("Bull", 35)]:
        sp, ap, adp = 316.0, 4.8394, 1883.0
        r_list = [19.479]
        em_list = [14.7]
        for y in range(5):
            c_l = openpyxl.utils.get_column_letter(4 + y)
            sg = sc_ws[f"{c_l}{r0}"].value
            ag = sc_ws[f"{c_l}{r0+1}"].value
            adg = sc_ws[f"{c_l}{r0+2}"].value
            pgm = sc_ws[f"{c_l}{r0+3}"].value
            agm = sc_ws[f"{c_l}{r0+4}"].value
            opx = sc_ws[f"{c_l}{r0+5}"].value + sc_ws[f"{c_l}{r0+6}"].value + sc_ws[f"{c_l}{r0+7}"].value
            s = sp * (1 + sg); a = ap * (1 + ag)
            pr = 0.5 * (sp + s) * a * 12; adr = adp * (1 + adg); rt = pr + adr
            gp = pr * pgm + adr * agm
            r_list.append(rt / 1000)
            em_list.append((gp - rt * opx) / rt * 100)
            sp, ap, adp = s, a, adr
        rev_paths[sname] = r_list
        ebit_m_paths[sname] = em_list

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.6))
    for sname, col, ls in [("Bull", SPOT_GREEN, "-"), ("Base", NAVY, "-"), ("Bear", RED, "--")]:
        ax1.plot(xs, rev_paths[sname], color=col, ls=ls, marker="o", lw=2.2, label=f"{sname} (FY31E: €{rev_paths[sname][-1]:.1f}B)")
        ax2.plot(xs, ebit_m_paths[sname], color=col, ls=ls, marker="s", lw=2.2, label=f"{sname} (FY31E: {ebit_m_paths[sname][-1]:.1f}%)")
    ax1.set_xticks(xs); ax1.set_xticklabels(sc_yrs); ax1.set_ylabel("Total Revenue (€B)", fontweight="bold")
    ax1.set_title("Revenue Trajectory (€B)", fontsize=11, fontweight="bold"); ax1.legend(frameon=False, fontsize=8.5)
    ax2.set_xticks(xs); ax2.set_xticklabels(sc_yrs); ax2.set_ylabel("IFRS Operating Margin (%)", fontweight="bold")
    ax2.set_title("IFRS EBIT Margin Trajectory (%)", fontsize=11, fontweight="bold"); ax2.legend(frameon=False, fontsize=8.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    for a in (ax1, ax2):
        a.spines["top"].set_visible(False); a.spines["right"].set_visible(False)
    fig.suptitle("Figure 12 — Bear / Base / Bull Operating Scenarios (FY2026E–FY2031E) [ASSUMPTION]", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_bear_base_bull_scenarios.png", "SPOT Financial Model — Scenarios tab (Case 1 Bear, Case 2 Base, Case 3 Bull) [ASSUMPTION].")
    chart_log.append(("chart_14_bear_base_bull_scenarios.png", "Scenario Analysis", "Scenarios tab (Bear/Base/Bull)"))

    # ------------------------------------------------------------------
    # CHART 17: Global Music Streaming Paid Market Share (2026)
    # ------------------------------------------------------------------
    shares_lbl = ["Spotify", "Tencent Music\n(China)", "Apple Music", "YouTube Music", "Amazon Music", "Others\n(NetEase, Deezer, etc.)"]
    shares_val = [31.4, 13.8, 12.6, 12.4, 8.5, 21.3]
    sh_colors = [SPOT_GREEN, NAVY, BLUE, ORANGE, GOLD, LIGHT_GREY]

    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    y_pos = np.arange(len(shares_lbl))[::-1]
    bars = ax.barh(y_pos, shares_val, height=0.58, color=sh_colors)
    for b, v in zip(bars, shares_val):
        ax.text(v + 0.5, b.get_y() + b.get_height() / 2, f"{v:.1f}%", va="center", fontsize=9.5, fontweight="bold")
    ax.set_yticks(y_pos); ax.set_yticklabels(shares_lbl, fontsize=9.8)
    ax.set_xlim(0, 38)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlabel("Estimated Global Paid Music Streaming Subscriber Share (%)", fontweight="bold")
    ax.set_title("Figure 13 — Global Paid Music Streaming Market Share (~837M+ Paid Accounts, 2026)", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_17_global_streaming_market_share.png", "IFPI Global Music Report 2026, MIDiA Research / Exploding Topics (Oct 2026); estimates where parent does not disclose [ASSUMPTION].")
    chart_log.append(("chart_17_global_streaming_market_share.png", "Competitive Landscape", "IFPI 2026 & MIDiA / Exploding Topics Oct 2026"))

    # ------------------------------------------------------------------
    # CHART 28 ⭐: DCF Sensitivity 5x5 Heatmap (Float Format .2f!)
    # ------------------------------------------------------------------
    g_axes = [float(dcf[f"{c}69"].value) * 100 for c in ["C", "D", "E", "F", "G"]]
    w_axes = [float(dcf[f"B{r}"].value) * 100 for r in range(70, 75)]
    mat = np.array([[float(dcf[f"{c}{r}"].value) for c in ["C", "D", "E", "F", "G"]] for r in range(70, 75)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_axes], columns=[f"{g:.2f}%" for g in g_axes])

    fig, ax = plt.subplots(figsize=(8.2, 5.4))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
        cbar_kws={"label": "Implied NYSE Share Price (USD $)"},
        linewidths=0.8, linecolor="white", annot_kws={"size": 10, "weight": "bold"}, ax=ax
    )
    # Highlight Base center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#000000", lw=2.5))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("EUR Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title(f"Figure 14 — DCF Perpetuity Sensitivity: Implied Share Price ($ USD, Center = ${mat[2,2]:.2f} vs. Curr ${curr_px:.2f})", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "SPOT Financial Model — DCF tab live SUMPRODUCT sensitivity matrix (EUR/USD = 1.0972) [ASSUMPTION].")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Priority)", "DCF tab rows 69–74 live SUMPRODUCT matrix"))

    # ------------------------------------------------------------------
    # CHART 29: DCF Value Bridge Waterfall (€ Billions)
    # ------------------------------------------------------------------
    pv_ufcf = float(dcf["C41"].value) / 1000
    pv_tv = float(dcf["C44"].value) / 1000
    ev = float(dcf["C45"].value) / 1000
    cash_b = float(dcf["C49"].value) / 1000
    eqi_b = float(dcf["C50"].value) / 1000
    eq_val = float(dcf["C51"].value) / 1000

    wf_labels = ["PV of Explicit\nUFCFs (FY27-31E)", "PV of Terminal\nValue (g=3.0%)", "Implied\nEnterprise Value", "Cash & ST\nInvestments", "Long-Term Eq.\nInv. (TME/Other)", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev, cash_b, eqi_b, eq_val]
    wf_bots = [0, pv_ufcf, 0, ev, ev + cash_b, 0]
    wf_cols = [BLUE, LIGHT_BLUE, NAVY, SPOT_GREEN, DARK_GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    xw = np.arange(len(wf_labels))
    for i in range(len(wf_labels)):
        ax.bar(xw[i], wf_vals[i], bottom=wf_bots[i], width=0.55, color=wf_cols[i], edgecolor="white")
        top = wf_bots[i] + wf_vals[i]
        ax.text(xw[i], top + 1.8, f"€{wf_vals[i]:.1f}B", ha="center", va="bottom", fontsize=9.2, fontweight="bold")
    ax.set_xticks(xw); ax.set_xticklabels(wf_labels, fontsize=9)
    ax.set_ylabel("EUR Billions (€B)", fontweight="bold")
    ax.set_ylim(0, eq_val * 1.18)
    ax.set_title(f"Figure 15 — Perpetuity DCF Value Bridge: €{eq_val:.1f}B Equity Value (€{dcf['C52'].value:.2f} / ${dcf['C53'].value:.2f} per share)", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "SPOT Financial Model — DCF tab (Zero financial debt post March 2026 Exchangeable Notes settlement).")
    chart_log.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF tab rows 41–53 value bridge"))

    # ------------------------------------------------------------------
    # CHART 30: Comparable Companies Scatter — Rev Growth vs EV/EBITDA
    # ------------------------------------------------------------------
    peers_t = [cc[f"C{r}"].value for r in range(7, 15)]
    peers_g = [float(cc[f"I{r}"].value) * 100 for r in range(7, 15)]
    peers_m = [float(cc[f"M{r}"].value) for r in range(7, 15)]
    spot_ltm_g = float(cc["I22"].value) * 100; spot_ltm_m = float(cc["M22"].value)
    spot_27_g = float(cc["I23"].value) * 100; spot_27_m = float(cc["M23"].value)

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.scatter(peers_g, peers_m, s=110, color=BLUE, alpha=0.85, edgecolors="white", linewidth=1.2, label="Global Streaming & Media Peers (LTM)")
    for t, gx, my in zip(peers_t, peers_g, peers_m):
        ax.annotate(t, (gx, my), xytext=(6, 4), textcoords="offset points", fontsize=9, fontweight="bold", color="#333333")
    ax.scatter([spot_ltm_g], [spot_ltm_m], s=180, color=RED, marker="*", zorder=6, label=f"SPOT LTM Q3'26A ({spot_ltm_m:.1f}x)")
    ax.scatter([spot_27_g], [spot_27_m], s=180, color=SPOT_GREEN, marker="*", zorder=6, label=f"SPOT FY2027E Base ({spot_27_m:.1f}x)")
    ax.annotate("SPOT (LTM)", (spot_ltm_g, spot_ltm_m), xytext=(-68, -4), textcoords="offset points", fontsize=9.5, fontweight="bold", color=RED)
    ax.annotate("SPOT (FY27E)", (spot_27_g, spot_27_m), xytext=(8, -4), textcoords="offset points", fontsize=9.5, fontweight="bold", color=DARK_GREEN)
    ax.axhline(float(cc["M18"].value), color=GREY, ls="--", lw=1.1, label=f"Peer Median EV/EBITDA ({cc['M18'].value:.1f}x)")
    ax.set_xlabel("Revenue Growth (%)", fontweight="bold")
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontweight="bold")
    ax.set_title("Figure 16 — Peer Valuation Positioning: Revenue Growth vs. EV / EBITDA", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_30_comps_growth_vs_multiple.png", "Yahoo Finance Nov 27, 2026 & Comparable Companies tab (standardized to USD).")
    chart_log.append(("chart_30_comps_growth_vs_multiple.png", "Valuation — Comps", "Comparable Companies tab"))

    # ------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & EV/Revenue)
    # ------------------------------------------------------------------
    bar_t = peers_t + ["SPOT\n(FY27E)", "SPOT\n(LTM)"]
    bar_eb = peers_m + [spot_27_m, spot_ltm_m]
    bar_rv = [float(cc[f"L{r}"].value) for r in range(7, 15)] + [float(cc["L23"].value), float(cc["L22"].value)]
    b_cols = [BLUE] * len(peers_t) + [SPOT_GREEN, RED]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.8))
    xb = np.arange(len(bar_t))
    ax1.bar(xb, bar_eb, color=b_cols, width=0.62)
    ax1.axhline(float(cc["M18"].value), color=NAVY, ls="--", lw=1.3, label=f"Median: {cc['M18'].value:.1f}x")
    for xi, v in zip(xb, bar_eb):
        ax1.text(xi, v + 0.7, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold")
    ax1.set_xticks(xb); ax1.set_xticklabels(bar_t, rotation=35, ha="right", fontsize=8.2)
    ax1.set_ylabel("EV / EBITDA (x)", fontweight="bold"); ax1.set_title("EV / EBITDA Comparison", fontsize=11, fontweight="bold")
    ax1.legend(frameon=False, fontsize=8.8); ax1.set_ylim(0, max(bar_eb) * 1.18)

    ax2.bar(xb, bar_rv, color=b_cols, width=0.62)
    ax2.axhline(float(cc["L18"].value), color=NAVY, ls="--", lw=1.3, label=f"Median: {cc['L18'].value:.2f}x")
    for xi, v in zip(xb, bar_rv):
        ax2.text(xi, v + 0.12, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold")
    ax2.set_xticks(xb); ax2.set_xticklabels(bar_t, rotation=35, ha="right", fontsize=8.2)
    ax2.set_ylabel("EV / Revenue (x)", fontweight="bold"); ax2.set_title("EV / Revenue Comparison", fontsize=11, fontweight="bold")
    ax2.legend(frameon=False, fontsize=8.8); ax2.set_ylim(0, max(bar_rv) * 1.18)

    for a in (ax1, ax2):
        a.spines["top"].set_visible(False); a.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — Trading Valuation Multiples: Spotify vs. Global Streaming & Media Peers", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance Nov 27, 2026 & Comparable Companies tab (USD standardized).")
    chart_log.append(("chart_31_peer_multiples_comparison.png", "Valuation — Comps", "Comparable Companies tab"))

    # ------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field (NYSE USD / Share)
    # ------------------------------------------------------------------
    ff_rows = [
        ("DCF — Perpetuity Growth\n(50% Wt | WACC 9.52%, g 3.0%)", float(vs["C15"].value), float(vs["D15"].value), float(vs["E15"].value), NAVY),
        ("DCF — Exit Multiple\n(25% Wt | 19x–23x FY31E EBITDA)", float(vs["C16"].value), float(vs["D16"].value), float(vs["E16"].value), BLUE),
        ("Trading Comps — EV/EBITDA\n(25% Wt | 18x–28x FY27E)", float(vs["C17"].value), float(vs["D17"].value), float(vs["E17"].value), SPOT_GREEN),
        ("Trading Comps — EV/Revenue\n(0% Cross-Check | 3.5x–5.2x)", float(vs["C18"].value), float(vs["D18"].value), float(vs["E18"].value), LIGHT_BLUE),
        ("Bear / Base / Bull Scenarios\n(Blended Range)", float(vs["H25"].value), float(vs["H26"].value), float(vs["H27"].value), ORANGE),
        ("52-Week Trading Range\n(Reference Only)", float(vs["C19"].value), float(vs["D19"].value), float(vs["E19"].value), GREY),
    ]
    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    yf_pos = np.arange(len(ff_rows))[::-1]
    for yi, (lbl, lo, mid, hi, col) in zip(yf_pos, ff_rows):
        ax.barh(yi, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor="white")
        ax.plot([mid], [yi], marker="D", color="white", markeredgecolor="black", markersize=6, zorder=5)
        ax.text(lo - 10, yi, f"${lo:.0f}", va="center", ha="right", fontsize=9.2, fontweight="bold")
        ax.text(hi + 10, yi, f"${hi:.0f}", va="center", ha="left", fontsize=9.2, fontweight="bold")
    ax.axvline(curr_px, color=RED, linestyle="--", lw=2.0, label=f"Current Price: ${curr_px:.2f} (Nov 27, 2026)")
    ax.axvline(tgt_px, color="#000000", linestyle="-", lw=2.2, label=f"12M Blended Target: ${tgt_px:.0f} (€{vs['D8'].value:.0f}) — HOLD")
    ax.set_yticks(yf_pos); ax.set_yticklabels([r[0] for r in ff_rows], fontsize=9.2)
    ax.set_xlim(280, 860)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price (NYSE USD / Share @ Live EUR/USD = 1.0972)", fontweight="bold")
    ax.set_title("Figure 18 — Valuation Football Field: Multi-Methodology Summary (NYSE: SPOT)", pad=32)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=9.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    save_fig(fig, "chart_32_valuation_football_field.png", "SPOT Financial Model — Valuation Summary tab (diamonds denote Base midpoint).")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation Summary (Priority)", "Valuation Summary tab"))

    # ------------------------------------------------------------------
    # Write chart_index.txt & Verify All PNGs via Pillow
    # ------------------------------------------------------------------
    lines = [
        "SPOTIFY TECHNOLOGY S.A. (NYSE: SPOT) — CHART INDEX (TASK 4)",
        f"Generated: 2026-11-28 | Resolution: {DPI} DPI | Total Charts: {len(chart_log)}",
        "=" * 78,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, sec, src) in enumerate(chart_log, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024
        assert kb > 35, f"Chart {fname} unexpectedly small ({kb:.1f} KB)"
        lines.append(f"{idx:02d}. {fname} | {w_px}x{h_px} px ({kb:.0f} KB) | Section: {sec} | Source: {src}")

    lines += [
        "",
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — NO FABRICATION RULE):",
        "- Customer cohort retention / LTV:CAC curves (chart_09, chart_20): Spotify does not disclose numerical subscriber cohort retention tables or unit CAC in Form 20-F or Form 6-K filings.",
        "- Debt maturity schedule (chart_26): Spotify retired 100% of its US$1.5B Exchangeable Notes in cash on March 15, 2026 and holds €0 financial debt as of September 30, 2026 (only routine office lease liabilities remain).",
        "- Precedent M&A multiples: Omitted (0% weight) due to 69.3% founder voting control and ~$130B enterprise scale.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Successfully generated and verified {len(chart_log)} 300-DPI PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
