#!/usr/bin/env python3
"""
Task 4: Institutional 300-DPI Chart Suite Generator for eBay Inc. (NASDAQ: EBAY)
Generates 24 institutional charts strictly sourced from:
  - research/companies/EBAY/models/EBAY_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/EBAY/data/model_snapshot.json
  - research/companies/EBAY/data/{ebay,sp500,xly}_price_history.csv
  - Primary SEC filings (FY2021-FY2025 10-Ks, Q3 2026 10-Q, Note 10 Debt Maturity Schedule)
Writes chart_index.txt alongside all 24 300-DPI PNGs in research/companies/EBAY/reports/charts/.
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
import matplotlib.dates as mdates
import seaborn as sns
import openpyxl
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/EBAY/data"
MODEL_XLSX = REPO_ROOT / "research/companies/EBAY/models/EBAY_Financial_Model_2026-11-30.xlsx"
CHART_DIR = REPO_ROOT / "research/companies/EBAY/reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2A9D8F"
GOLD = "#D99B26"
CORAL = "#C0504D"
SLATE = "#6C757D"
DARK = "#222222"
GREEN = "#38761D"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.facecolor": "white",
    "text.parse_math": False,
})


def add_footer(fig, text: str) -> None:
    fig.text(0.01, -0.03, text, fontsize=7.5, color="#555555", style="italic")


def save_chart(fig, fname: str, catalog: list[tuple[str, str, str]], section: str, source: str) -> None:
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.18)
    plt.close(fig)
    # Verify readability with Pillow
    with Image.open(out) as im:
        im.verify()
    catalog.append((fname, section, source))


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())

    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    ebay_px = pd.read_csv(DATA_DIR / "ebay_price_history.csv", parse_dates=["Date"])
    sp_px = pd.read_csv(DATA_DIR / "sp500_price_history.csv", parse_dates=["Date"])
    xly_px = pd.read_csv(DATA_DIR / "xly_price_history.csv", parse_dates=["Date"])
    for df in (ebay_px, sp_px, xly_px):
        df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_localize(None)

    # Annual columns (exclude LTM stub col 7 for clean 10-year annual time series FY21A..FY25A + FY26E..FY30E)
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    yrs = [str(ws_is.cell(4, c).value).replace("FY20", "FY") for c in ann_cols]
    x = np.arange(len(yrs))

    def get_ann(ws, r):
        return [float(ws.cell(r, c).value or 0.0) for c in ann_cols]

    catalog: list[tuple[str, str, str]] = []

    # 1. CHART 01 — 24M Stock Price Performance vs S&P 500 & XLY (Page 1 Figure 1)
    cutoff = pd.Timestamp("2024-11-30")
    e2 = ebay_px[ebay_px["Date"] >= cutoff].set_index("Date")["Close"]
    s2 = sp_px[sp_px["Date"] >= cutoff].set_index("Date")["Close"]
    x2 = xly_px[xly_px["Date"] >= cutoff].set_index("Date")["Close"]
    idx_common = e2.index.intersection(s2.index).intersection(x2.index)
    e_idx = e2.loc[idx_common] / e2.loc[idx_common].iloc[0] * 100
    s_idx = s2.loc[idx_common] / s2.loc[idx_common].iloc[0] * 100
    x_idx = x2.loc[idx_common] / x2.loc[idx_common].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.8, 5.2), gridspec_kw={"height_ratios": [2.8, 1.0]}, sharex=True)
    ax1.plot(idx_common, e_idx, color=NAVY, lw=2.2, label=f"eBay Inc. (EBAY): {e_idx.iloc[-1]-100:+.1f}% | Close $109.39")
    ax1.plot(idx_common, s_idx, color=SLATE, lw=1.4, ls="--", label=f"S&P 500 (^GSPC): {s_idx.iloc[-1]-100:+.1f}%")
    ax1.plot(idx_common, x_idx, color=TEAL, lw=1.4, ls=":", label=f"Consumer Disc. (XLY): {x_idx.iloc[-1]-100:+.1f}%")
    # Mark Depop Close & 52W High
    depop_dt = pd.Timestamp("2026-07-30")
    if depop_dt in e_idx.index:
        ax1.scatter([depop_dt], [e_idx.loc[depop_dt]], color=GOLD, s=45, zorder=5)
        ax1.annotate("Depop Close\n($1.4B, Jul 30)", xy=(depop_dt, e_idx.loc[depop_dt]),
                     xytext=(depop_dt - pd.Timedelta(days=110), e_idx.loc[depop_dt] + 15),
                     fontsize=7.5, fontweight="bold", color=DARK,
                     arrowprops=dict(arrowstyle="->", color=GOLD, lw=1.0))
    hi_dt = e2.idxmax()
    ax1.scatter([hi_dt], [e_idx.loc[hi_dt]], color=CORAL, s=45, zorder=5)
    ax1.annotate(f"52W High\n$127.74", xy=(hi_dt, e_idx.loc[hi_dt]),
                 xytext=(hi_dt - pd.Timedelta(days=95), e_idx.loc[hi_dt] - 28),
                 fontsize=7.5, fontweight="bold", color=CORAL,
                 arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.0))
    ax1.set_ylabel("Indexed Performance (Nov 2024 = 100)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Figure 1 — eBay Inc. (EBAY) 24-Month Relative Stock Performance", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(idx_common, e2.loc[idx_common], color=BLUE, lw=1.5)
    ax2.axhline(100.0, color=CORAL, lw=1.2, ls="--", label="12M Target: $100.00")
    ax2.set_ylabel("EBAY Price ($)", fontsize=9, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    add_footer(fig, "Source: Yahoo Finance daily closing prices through November 30, 2026; internal draft 12M target ($100.00).")
    save_chart(fig, "chart_01_stock_price_performance.png", catalog, "Page 1 Summary", "Yahoo Finance (2026-11-30)")

    # 2. CHART 02 — Consolidated Revenue & YoY Growth (FY21A–FY30E)
    rev = get_ann(ws_is, 6)
    rev_g = [None] + [(rev[i]/rev[i-1]-1)*100 for i in range(1, len(rev))]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    colors_bar = [NAVY]*5 + [LT_BLUE]*5
    bars = ax1.bar(x, [v/1000 for v in rev], width=0.58, color=colors_bar, zorder=3)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax1.text(4.65, max(rev)/1000*1.04, "Projected (Base Case) ->", fontsize=8.5, color=SLATE, style="italic")
    for b, v in zip(bars, rev):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.25, f"${v/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x[1:], rev_g[1:], color=CORAL, marker="o", lw=2.0, markersize=5, label="YoY Growth (%)")
    for xi, g in zip(x[1:], rev_g[1:]):
        ax2.text(xi, g+1.1, f"{g:+.1f}%", ha="center", va="bottom", fontsize=7.5, color=CORAL, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9)
    ax1.set_ylabel("Net Revenues ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=CORAL)
    ax1.set_ylim(0, max(rev)/1000*1.20)
    ax2.set_ylim(-10, 22)
    ax1.set_title("Figure 2 — Consolidated Net Revenues & YoY Growth Trajectory (FY21A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: eBay FY2021–FY2025 Form 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION] for FY26E–FY30E.")
    save_chart(fig, "chart_02_revenue_and_growth.png", catalog, "Financial Analysis", "eBay 10-K/10-Q & Draft Model")

    # 3. CHART 03 ⭐ — Revenue by Activity (Stacked Area: Marketplace vs Advertising)
    mkt_r = [v/1000 for v in get_ann(ws_rev, 18)]
    ads_r = [v/1000 for v in get_ann(ws_rev, 19)]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.stackplot(x, mkt_r, ads_r, labels=["Marketplace Revenues (Core Fees, Payments, Shipping)", "Advertising Revenues (1P Promoted Listings & 3P)"],
                 colors=[NAVY, TEAL], alpha=0.88)
    ax.axvline(4.5, color=DARK, ls="--", lw=1.1)
    ax.text(4.65, 16.5, "Projected ->", fontsize=8.5, color=DARK, style="italic")
    for xi in [0, 2, 4, 5, 9]:
        tot = mkt_r[xi] + ads_r[xi]
        ad_sh = ads_r[xi]/tot*100
        ax.text(xi, tot+0.35, f"${tot:.1f}B\n(Ads {ad_sh:.0f}%)", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=DARK)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 19.2)
    ax.set_title("Figure 3 — Revenue Mix by Activity: Marketplace vs. Advertising (FY21A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: eBay FY2023–FY2025 10-K Note 5, Q3 2026 10-Q; FY21-22 split est. & FY26E–FY30E [ASSUMPTION].")
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png", catalog, "Core Priority — Revenue Model", "eBay 10-K Note 5 & Draft Model")

    # 4. CHART 04 ⭐ — Revenue by Geography (Stacked Bar: US, UK, China, Germany & RoW)
    us_r = np.array(get_ann(ws_rev, 26))/1000
    uk_r = np.array(get_ann(ws_rev, 27))/1000
    cn_r = np.array(get_ann(ws_rev, 28))/1000
    rw_r = np.array(get_ann(ws_rev, 29))/1000
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    w = 0.60
    ax.bar(x, us_r, w, label="United States", color=NAVY)
    ax.bar(x, uk_r, w, bottom=us_r, label="United Kingdom", color=BLUE)
    ax.bar(x, cn_r, w, bottom=us_r+uk_r, label="China (Cross-Border)", color=GOLD)
    ax.bar(x, rw_r, w, bottom=us_r+uk_r+cn_r, label="Germany & Rest of World", color=LT_BLUE)
    ax.axvline(4.5, color=DARK, ls="--", lw=1.1)
    ax.text(4.65, 17.0, "Projected ->", fontsize=8.5, color=DARK, style="italic")
    for xi in range(len(yrs)):
        tot = us_r[xi]+uk_r[xi]+cn_r[xi]+rw_r[xi]
        ax.text(xi, tot+0.25, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
        ax.text(xi, us_r[xi]/2, f"{us_r[xi]/tot*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 19.0)
    ax.set_title("Figure 4 — Revenue Disaggregation by Geography (FY21A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: eBay FY2023 & FY2025 10-K Note 5, Q3 2026 10-Q; white labels show U.S. % share; FY26E–FY30E [ASSUMPTION].")
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", catalog, "Core Priority — Revenue Model", "eBay 10-K Note 5 & Draft Model")

    # 5. CHART 05 — GMV & Blended Take Rate
    gmv = [v/1000 for v in get_ann(ws_rev, 7)]
    tr = [v*100 for v in get_ann(ws_rev, 15)]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    bars = ax1.bar(x, gmv, width=0.58, color=[BLUE]*5+[PALE_BLUE]*5, edgecolor=NAVY, lw=0.6)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    for b, v in zip(bars, gmv):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+1.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, tr, color=NAVY, marker="s", lw=2.2, markersize=5.5, label="Blended Take Rate (%)")
    for xi, t in zip(x, tr):
        ax2.text(xi, t+0.18, f"{t:.2f}%", ha="center", va="bottom", fontsize=7.5, color=NAVY, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9)
    ax1.set_ylabel("Gross Merchandise Volume ($ Billions)", fontsize=10, fontweight="bold", color=BLUE)
    ax2.set_ylabel("Blended Take Rate (%)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 132); ax2.set_ylim(10.5, 15.6)
    ax1.set_title("Figure 5 — Gross Merchandise Volume (GMV) & Blended Take Rate (FY21A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: eBay 10-K Key Operating Metrics, Q3 2026 10-Q & Guidance ($91.5B-$91.9B FY26E); FY26E–FY30E [ASSUMPTION].")
    save_chart(fig, "chart_05_gmv_and_take_rate.png", catalog, "Marketplace Unit Economics", "eBay 10-K/10-Q & Draft Model")

    # 6. CHART 06 — GMV Mix: U.S. vs Intl & Strategic Priorities Share
    us_gmv = np.array(get_ann(ws_rev, 9))/1000
    in_gmv = np.array(get_ann(ws_rev, 10))/1000
    st_gmv = np.array(get_ann(ws_rev, 11))/1000
    st_pct = st_gmv / (us_gmv + in_gmv) * 100
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    ax1.bar(x, us_gmv, 0.56, label="U.S. GMV ($B)", color=NAVY)
    ax1.bar(x, in_gmv, 0.56, bottom=us_gmv, label="International GMV ($B)", color=LT_BLUE)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, st_pct, color=GOLD, marker="D", lw=2.2, markersize=5, label="Strategic Priorities % of GMV (Focus/C2C/Recommerce)")
    for xi, p in zip(x, st_pct):
        ax2.text(xi, p+2.2, f"{p:.0f}%", ha="center", va="bottom", fontsize=7.8, color="#996600", fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9)
    ax1.set_ylabel("GMV ($ Billions)", fontsize=10, fontweight="bold")
    ax2.set_ylabel("Strategic Priorities Share of GMV (%)", fontsize=10, fontweight="bold", color="#996600")
    ax1.set_ylim(0, 135); ax2.set_ylim(25, 100)
    lines1, labels1 = ax1.get_legend_handles_labels(); lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1+lines2, labels1+labels2, loc="upper left", frameon=True, facecolor="white", fontsize=8)
    ax1.set_title("Figure 6 — U.S. vs. International GMV & Strategic Priorities Penetration", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: eBay 10-K Item 1 (Intl GMV 49%-52%), Q3 2026 Earnings Call (72% ex-Depop); forward mix [ASSUMPTION].")
    save_chart(fig, "chart_06_gmv_us_vs_intl_and_focus.png", catalog, "Marketplace Unit Economics", "eBay 10-K & Q3 2026 Call")

    # 7. CHART 07 — Active Buyers & Annual GMV per Active Buyer
    ab = get_ann(ws_rev, 6)
    gpb = get_ann(ws_rev, 12)
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    bars = ax1.bar(x, ab, 0.56, color=[TEAL]*5+[LT_BLUE]*5, alpha=0.88, label="Active Buyers (Millions, EoP)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    for b, v in zip(bars, ab):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+2, f"{v:.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, gpb, color=NAVY, marker="o", lw=2.2, label="Annual GMV / Active Buyer ($)")
    for xi, v in zip(x, gpb):
        ax2.text(xi, v+15, f"${v:.0f}", ha="center", va="bottom", fontsize=7.8, color=NAVY, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9)
    ax1.set_ylabel("Active Buyers (Millions)", fontsize=10, fontweight="bold", color=TEAL)
    ax2.set_ylabel("Annual GMV per Active Buyer ($)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 195); ax2.set_ylim(450, 820)
    ax1.set_title("Figure 7 — Active Buyer Inflection (Depop + Focus) & GMV per Buyer", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: eBay 10-Ks & Q3 2026 10-Q (147M active buyers post-Depop acquisition); FY26E–FY30E [ASSUMPTION].")
    save_chart(fig, "chart_07_active_buyers_and_gmv_per_buyer.png", catalog, "Marketplace Unit Economics", "eBay 10-K/10-Q & Draft Model")

    # 8. CHART 08 — First-Party & Total Advertising Penetration
    ads_m = get_ann(ws_rev, 19)
    ads_pct = [v*100 for v in get_ann(ws_rev, 14)]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    bars = ax1.bar(x, ads_m, 0.56, color=[NAVY]*5+[TEAL]*5, label="Total Advertising Revenue ($M)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    for b, v in zip(bars, ads_m):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+60, f"${v:,.0f}M", ha="center", va="bottom", fontsize=7.6, fontweight="bold")
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, ads_pct, color=GOLD, marker="s", lw=2.2, label="Advertising % of GMV")
    for xi, p in zip(x, ads_pct):
        ax2.text(xi, p+0.12, f"{p:.2f}%", ha="center", va="bottom", fontsize=7.6, color="#996600", fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9)
    ax1.set_ylabel("Advertising Revenue ($ Millions)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Advertising % of GMV", fontsize=10, fontweight="bold", color="#996600")
    ax1.set_ylim(0, 4400); ax2.set_ylim(0.5, 4.0)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 8 — Advertising Revenue Engine (Promoted Listings) & GMV Penetration", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: eBay FY2023–FY2025 10-K Note 5, Q3 2026 10-Q ($575M 1P / $607M total Q3 ads); FY26E–FY30E [ASSUMPTION].")
    save_chart(fig, "chart_08_advertising_penetration.png", catalog, "Marketplace Unit Economics", "eBay 10-K/10-Q & Draft Model")

    # 9. CHART 09 — Strategic Transformation Timeline (2019–2026)
    fig, ax = plt.subplots(figsize=(9.2, 4.0))
    events = [
        (2019.2, "Activist Review\n(Elliott/Starboard)", 1.0, SLATE),
        (2020.2, "StubHub Sold ($4.05B)\nJamie Iannone CEO", -1.0, NAVY),
        (2021.5, "Classifieds & Korea\nDivested; Managed Pmts", 1.0, BLUE),
        (2022.8, "TCGplayer Acq.\n($295M)", -1.0, TEAL),
        (2023.7, "Certilogo & 3PM\nShield AI Acq.", 1.0, TEAL),
        (2024.5, "Adevinta/Aurelia ($3.4B)\nGoldin & UK C2C Shift", -1.0, GOLD),
        (2025.4, "Peggy Alford CFO\nCaramel & Tise Acq.", 1.0, BLUE),
        (2026.6, "Depop Closed ($1.4B)\nOct '26 9% Restr.", -1.0, CORAL),
    ]
    ax.axhline(0, color=NAVY, lw=2.2)
    for yr_v, txt, dy, col in events:
        ax.plot([yr_v, yr_v], [0, dy*0.65], color=col, lw=1.6)
        ax.scatter([yr_v], [0], color=col, s=75, zorder=5)
        ax.text(yr_v, dy*0.75, txt, ha="center", va="bottom" if dy > 0 else "top",
                fontsize=8, fontweight="bold", color=DARK,
                bbox=dict(boxstyle="round,pad=0.32", facecolor="#F8FAFC", edgecolor=col, lw=1.1))
    ax.set_xlim(2018.6, 2027.3); ax.set_ylim(-1.65, 1.65)
    ax.set_xticks(range(2019, 2027))
    ax.set_yticks([])
    for sp in ("top", "right", "left"): ax.spines[sp].set_visible(False)
    ax.grid(False)
    ax.set_title("Figure 9 — eBay Inc. Portfolio Simplification & Enthusiast Pivot Timeline (2019–2026)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    add_footer(fig, "Source: eBay Form 10-Ks (FY2019–FY2025), Q3 2026 Form 10-Q, Form 8-K filings (2020–2026).")
    save_chart(fig, "chart_09_corporate_milestones_timeline.png", catalog, "Company 101 — History", "eBay SEC Filings (2019–2026)")

    # 10. CHART 10 — Gross Profit & Gross Margin Evolution
    gp = [v/1000 for v in get_ann(ws_is, 9)]
    gm = [v*100 for v in get_ann(ws_is, 10)]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    bars = ax1.bar(x, gp, 0.56, color=[NAVY]*5+[LT_BLUE]*5, label="Gross Profit ($B)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    for b, v in zip(bars, gp):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.2, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, gm, color=TEAL, marker="o", lw=2.2, label="GAAP Gross Margin (%)")
    for xi, m in zip(x, gm):
        ax2.text(xi, m+0.35, f"{m:.1f}%", ha="center", va="bottom", fontsize=7.8, color=TEAL, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9)
    ax1.set_ylabel("Gross Profit ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylabel("GAAP Gross Margin (%)", fontsize=10, fontweight="bold", color=TEAL)
    ax1.set_ylim(0, 14.5); ax2.set_ylim(68, 77.5)
    ax1.set_title("Figure 10 — GAAP Gross Profit & Margin Expansion (1P Ads Mix & UK Shipping Shift)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: eBay FY2021–FY2025 10-Ks, Q3 2026 10-Q (ASU 2025-06 & UK gross-to-net shipping); FY26E–FY30E [ASSUMPTION].")
    save_chart(fig, "chart_10_gross_margin_evolution.png", catalog, "Financial Analysis", "eBay 10-K/10-Q & Draft Model")

    # 11. CHART 11 — GAAP vs Non-GAAP Operating Margin & GAAP EBITDA Margin (SBC Wedge!)
    g_ebit_m = [v*100 for v in get_ann(ws_is, 18)]
    ng_oi_m = [v*100 for v in get_ann(ws_is, 43)]
    g_ebitda_m = [v*100 for v in get_ann(ws_is, 38)]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(x, ng_oi_m, color=TEAL, marker="s", lw=2.2, label="Non-GAAP Operating Margin (Ex-SBC & Restr.)")
    ax.plot(x, g_ebitda_m, color=BLUE, marker="^", lw=2.0, ls="--", label="GAAP EBITDA Margin (Post-SBC)")
    ax.plot(x, g_ebit_m, color=NAVY, marker="o", lw=2.4, label="GAAP Operating Margin (EBIT — Post-SBC)")
    ax.fill_between(x, g_ebit_m, ng_oi_m, color=PALE_BLUE, alpha=0.35, label="GAAP-to-Non-GAAP Wedge (~5.5% SBC + Restr./Amort)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    for xi in [0, 4, 5, 6, 9]:
        ax.text(xi, ng_oi_m[xi]+0.7, f"{ng_oi_m[xi]:.1f}%", ha="center", fontsize=7.8, color=TEAL, fontweight="bold")
        ax.text(xi, g_ebit_m[xi]-1.6, f"{g_ebit_m[xi]:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylabel("Margin (% of Net Revenues)", fontsize=10, fontweight="bold")
    ax.set_ylim(14, 38)
    ax.set_title("Figure 11 — Explicit GAAP (Post-SBC) vs. Non-GAAP Profitability Margins", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: eBay 10-Ks, Q4 2025 & Q3 2026 8-K Non-GAAP Reconciliations; FY26E–FY30E Base Case [ASSUMPTION].")
    save_chart(fig, "chart_11_gaap_vs_nongaap_margins.png", catalog, "Financial Analysis", "eBay 10-K/8-K & Draft Model")

    # 12. CHART 12 — Operating Expense Structure (% of Revenue)
    rev_arr = np.array(rev)
    sm_p = np.array(get_ann(ws_is, 11))/rev_arr*100
    rd_p = np.array(get_ann(ws_is, 12))/rev_arr*100
    ga_p = np.array(get_ann(ws_is, 13))/rev_arr*100
    tx_p = np.array(get_ann(ws_is, 14))/rev_arr*100
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(x, sm_p, 0.56, label="Sales & Marketing", color=NAVY)
    ax.bar(x, rd_p, 0.56, bottom=sm_p, label="Product Development (R&D)", color=BLUE)
    ax.bar(x, ga_p, 0.56, bottom=sm_p+rd_p, label="General & Administrative", color=GOLD)
    ax.bar(x, tx_p, 0.56, bottom=sm_p+rd_p+ga_p, label="Transaction Losses", color=CORAL)
    ax.axvline(4.5, color=DARK, ls="--", lw=1.1)
    for xi in range(len(yrs)):
        tot = sm_p[xi]+rd_p[xi]+ga_p[xi]+tx_p[xi]
        ax.text(xi, tot+0.8, f"{tot:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylabel("Operating Expenses (% of Revenue)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 62)
    ax.set_title("Figure 12 — Operating Expense Structure & Post-Restructuring Leverage (FY21A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: eBay 10-Ks & Q3 2026 10-Q; FY26E G&A reflects ~$140M Oct 2026 9% workforce restructuring; FY26E–FY30E [ASSUMPTION].")
    save_chart(fig, "chart_12_opex_structure_leverage.png", catalog, "Financial Analysis", "eBay 10-K/10-Q & Draft Model")

    # 13. CHART 13 — Continuing FCF vs Post-SBC FCF & FCF Margin
    fcf = get_ann(ws_cf, 36)
    psbc_fcf = get_ann(ws_cf, 39)
    fcf_m = [v*100 for v in get_ann(ws_cf, 37)]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    w = 0.36
    b1 = ax1.bar(x - w/2, fcf, w, color=NAVY, label="Continuing FCF (CFO - CapEx, $M)")
    b2 = ax1.bar(x + w/2, psbc_fcf, w, color=TEAL, label="Post-SBC FCF (FCF - SBC, $M)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax1.annotate("FY25A depressed by\n-$985M Adevinta tax", xy=(4-w/2, fcf[4]), xytext=(2.6, 800),
                 fontsize=7.5, fontweight="bold", color=CORAL, arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.0))
    for xi in [0, 4, 5, 9]:
        ax1.text(xi-w/2, fcf[xi]+70, f"${fcf[xi]:,.0f}", ha="center", fontsize=7.3, fontweight="bold", color=NAVY)
        ax1.text(xi+w/2, psbc_fcf[xi]+70, f"${psbc_fcf[xi]:,.0f}", ha="center", fontsize=7.3, fontweight="bold", color=TEAL)
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, fcf_m, color=GOLD, marker="o", lw=2.0, label="Continuing FCF Margin (%)")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9)
    ax1.set_ylabel("Free Cash Flow ($ Millions)", fontsize=10, fontweight="bold")
    ax2.set_ylabel("FCF Margin (%)", fontsize=10, fontweight="bold", color="#996600")
    ax1.set_ylim(0, 5200); ax2.set_ylim(8, 32)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8)
    ax1.set_title("Figure 13 — Continuing Free Cash Flow vs. Post-SBC Economic FCF (FY21A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: eBay 10-Ks, Q3 2026 10-Q & 8-K FCF reconciliations; SBC ($607M FY25A -> $847M FY30E) deducted in Post-SBC FCF [ASSUMPTION].")
    save_chart(fig, "chart_13_free_cash_flow_and_post_sbc.png", catalog, "Cash Flow & SBC Discipline", "eBay 10-K/10-Q & Draft Model")

    # 14. CHART 14 — Buyback Cannibal: Diluted Share Count vs GAAP & Non-GAAP EPS
    sh = get_ann(ws_is, 30)
    geps = get_ann(ws_is, 31) # Continuing ops GAAP EPS (avoids FY21 $20.54 discontinued ops distortion)
    ngeps = get_ann(ws_is, 47)
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    bars = ax1.bar(x, sh, 0.52, color=PALE_BLUE, edgecolor=BLUE, lw=0.8, label="Weighted-Avg Diluted Shares (M)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    for b, v in zip(bars, sh):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+10, f"{v:.0f}M", ha="center", fontsize=7.8, color=BLUE, fontweight="bold")
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, ngeps, color=NAVY, marker="o", lw=2.3, label="Non-GAAP Diluted EPS ($)")
    ax2.plot(x[2:], geps[2:], color=TEAL, marker="s", lw=2.0, ls="--", label="GAAP Cont. Ops Diluted EPS ($)")
    for xi in [0, 4, 5, 6, 9]:
        ax2.text(xi, ngeps[xi]+0.35, f"${ngeps[xi]:.2f}", ha="center", fontsize=8, color=NAVY, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9)
    ax1.set_ylabel("Diluted Shares (Millions)", fontsize=10, fontweight="bold", color=BLUE)
    ax2.set_ylabel("Diluted EPS ($/share)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 800); ax2.set_ylim(0, 12.8)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper center", ncol=2, frameon=True, facecolor="white", fontsize=8)
    ax1.set_title("Figure 14 — Buyback Cannibal Engine: -40% Share Count Reduction & EPS Compounding", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: eBay 10-Ks (FY21-22 GAAP cont. ops EPS distorted by Adevinta FV losses); FY26E–FY30E Base Case [ASSUMPTION].")
    save_chart(fig, "chart_14_buyback_cannibal_and_eps.png", catalog, "Capital Allocation", "eBay 10-K/10-Q & Draft Model")

    # 15. CHART 15 — Capital Allocation Deployment (Buybacks, Dividends, CapEx, M&A)
    bb = [-v/1000 for v in get_ann(ws_cf, 23)]
    dv = [-v/1000 for v in get_ann(ws_cf, 24)]
    cx = [-v/1000 for v in get_ann(ws_cf, 17)]
    ma = [-v/1000 for v in get_ann(ws_cf, 18)]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(x, bb, 0.58, label="Share Repurchases", color=NAVY)
    ax.bar(x, dv, 0.58, bottom=bb, label="Cash Dividends", color=TEAL)
    ax.bar(x, cx, 0.58, bottom=np.array(bb)+np.array(dv), label="Capital Expenditures", color=LT_BLUE)
    ax.bar(x, ma, 0.58, bottom=np.array(bb)+np.array(dv)+np.array(cx), label="Acquisitions (TCGplayer / Caramel / Depop)", color=GOLD)
    ax.axvline(4.5, color=DARK, ls="--", lw=1.1)
    for xi in range(len(yrs)):
        tot = bb[xi]+dv[xi]+cx[xi]+ma[xi]
        ax.text(xi, tot+0.15, f"${tot:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylabel("Capital Deployed ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 9.2)
    ax.set_title("Figure 15 — Capital Allocation Priorities: Buybacks, Dividends, CapEx & M&A (FY21A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: eBay 10-K/10-Q Cash Flow Statements (FY21 $7.1B buybacks funded by divestitures; FY26E incl. $1.32B net Depop); FY26E-30E [ASSUMPTION].")
    save_chart(fig, "chart_15_capital_allocation_waterfall.png", catalog, "Capital Allocation", "eBay 10-K/10-Q & Draft Model")

    # 16. CHART 16 — Debt Maturity Schedule (Q3 2026 Note 10) vs Liquidity & Equity Stakes
    mat_labels = ["CP\n(2026)", "2027\n(3.6/5.95%)", "2029\n(4.25%)", "2030\n(2.70%)", "2031\n(2.60%)", "2032\n(6.30%)", "2035\n(5.13%)", "2042\n(4.00%)", "2051\n(3.65%)"]
    mat_vals = [750, 1150, 600, 950, 750, 425, 400, 750, 1000]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4), gridspec_kw={"width_ratios": [1.8, 1.0]})
    mx = np.arange(len(mat_labels))
    bars = ax1.bar(mx, mat_vals, 0.58, color=[CORAL, GOLD]+[NAVY]*7)
    for b, v in zip(bars, mat_vals):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+25, f"${v:,}M", ha="center", fontsize=7.5, fontweight="bold")
    ax1.set_xticks(mx); ax1.set_xticklabels(mat_labels, fontsize=7.5)
    ax1.set_ylabel("Principal Amount ($M)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 1380)
    ax1.set_title("Senior Notes & CP Maturity Wall ($6.78B Face)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    liq_labels = ["Cash &\nEquiv.", "ST Debt\nInv.", "LT Debt\nInv.", "Equity\nStakes*", "Undrawn\nRevolver"]
    liq_vals = [1166, 809, 1372, 799, 2000]
    lx = np.arange(len(liq_labels))
    lcols = [TEAL, BLUE, LT_BLUE, GOLD, SLATE]
    lbars = ax2.bar(lx, liq_vals, 0.58, color=lcols)
    for b, v in zip(lbars, liq_vals):
        ax2.text(b.get_x()+b.get_width()/2, b.get_height()+45, f"${v:,}M", ha="center", fontsize=7.5, fontweight="bold")
    ax2.set_xticks(lx); ax2.set_xticklabels(liq_labels, fontsize=7.5)
    ax2.set_ylim(0, 2400)
    ax2.set_title("Q3 2026 Liquidity & Non-Op Assets", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 16 — Balance Sheet Debt Maturity Schedule vs. Liquidity & Equity Investments (Q3 2026)", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
    add_footer(fig, "Source: eBay Q3 2026 Form 10-Q Note 6 & Note 10 (as of Sept 30, 2026). *Equity stakes include $473M Aurelia (8.3% Adevinta) + $326M other.")
    save_chart(fig, "chart_16_debt_maturity_and_liquidity.png", catalog, "Balance Sheet & Credit", "eBay Q3 2026 10-Q Notes 6 & 10")

    # 17. CHART 17 — TAM / SAM / SOM Market Opportunity
    fig, ax = plt.subplots(figsize=(8.8, 4.4))
    cats = ["Global Retail\nE-Commerce (TAM)", "Enthusiast & Recommerce\nFocus Verticals (SAM)", "Core Western Markets\n(US/UK/DE/AU/FR/IT SOM)", "eBay FY2026E\nGMV Footprint"]
    vals_b = [6800, 800, 420, 91.7]
    y_pos = np.arange(len(cats))
    bars = ax.barh(y_pos, vals_b, height=0.55, color=[PALE_BLUE, LT_BLUE, BLUE, NAVY])
    ax.set_xscale("log")
    for b, v, note in zip(bars, vals_b, ["~$6.8T (~8.5% CAGR)", "~$800B (~11% CAGR)", "~$420B (~10% CAGR)", "$91.7B (~19% of SOM / ~1.3% of TAM)"]):
        ax.text(v*1.12, b.get_y()+b.get_height()/2, note, va="center", ha="left", fontsize=9, fontweight="bold", color=DARK)
    ax.set_yticks(y_pos); ax.set_yticklabels(cats, fontsize=9.5, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(10, 45000)
    ax.set_xlabel("Market Size ($ Billions, Log Scale)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 17 — eBay Inc. Addressable Market Funnel: TAM / SAM / SOM [ASSUMPTION]", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Internal draft market sizing [ASSUMPTION] synthesized from eBay FY2025 10-K, Q3 2026 Guidance, and global e-commerce benchmarks.")
    save_chart(fig, "chart_17_tam_sam_som_opportunity.png", catalog, "Industry & Market Opportunity", "Internal Draft Market Sizing [ASSUMPTION]")

    # 18. CHART 18 — Competitive Positioning Matrix (LTM Rev Growth vs GAAP EBITDA Margin across Peers)
    peers_plot = []
    for r in range(6, 17):
        tk = ws_cmp.cell(r, 2).value
        rg = float(ws_cmp.cell(r, 7).value)*100
        em = float(ws_cmp.cell(r, 9).value)*100
        mc = float(ws_cmp.cell(r, 4).value)
        peers_plot.append((tk, rg, em, mc))
    eb_rg = float(ws_cmp.cell(24, 7).value)*100
    eb_em = float(ws_cmp.cell(24, 9).value)*100
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for tk, rg, em, mc in peers_plot:
        sz = np.clip(np.sqrt(mc)*0.85, 55, 420)
        ax.scatter(rg, em, s=sz, color=LT_BLUE, edgecolor=NAVY, alpha=0.80, lw=1.1, zorder=3)
        dx, dy = (0.7, 0.8) if tk not in ("BABA", "ETSY", "PDD") else (0.7, -1.6)
        ax.text(rg+dx, em+dy, tk, fontsize=8.5, fontweight="bold", color=DARK)
    ax.scatter(eb_rg, eb_em, s=220, color=CORAL, edgecolor=DARK, lw=1.5, marker="*", zorder=5, label="eBay Inc. (LTM Q3 26A)")
    ax.text(eb_rg+0.9, eb_em+0.9, "EBAY (LTM)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax.axhline(float(ws_cmp.cell(20, 9).value)*100, color=SLATE, ls="--", lw=1.0, label=f"Peer Median GAAP EBITDA Mgn ({float(ws_cmp.cell(20,9).value)*100:.1f}%)")
    ax.axvline(float(ws_cmp.cell(20, 7).value)*100, color=TEAL, ls=":", lw=1.1, label=f"Peer Median Rev Growth ({float(ws_cmp.cell(20,7).value)*100:.1f}%)")
    ax.set_xlabel("LTM Revenue Growth (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("LTM GAAP EBITDA Margin (Post-SBC, %)", fontsize=10, fontweight="bold")
    ax.set_xlim(3, 49); ax.set_ylim(-6, 40)
    ax.set_title("Figure 18 — Competitive Positioning: Revenue Growth vs. Post-SBC GAAP EBITDA Margin", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: SEC EDGAR XBRL LTM Q3 2026 / FY25-26 filings, Yahoo Finance (2026-11-30). Bubble size reflects Market Cap.")
    save_chart(fig, "chart_18_competitive_positioning_matrix.png", catalog, "Competitive Landscape", "SEC XBRL & Yahoo Finance (2026-11-30)")

    # 19. CHART 19 — Bear / Base / Bull Scenario Revenue & Blended Target Comparison
    # Recompute exact Bear/Base/Bull trajectories from Scenarios tab drivers!
    ws_sc = wb["Scenarios"]
    def sim_rev(start_row):
        gmv_v = 79609.0
        revs = [11100.0]
        for j in range(5):
            g = float(ws_sc.cell(start_row+0, 3+j).value)
            tr_m = float(ws_sc.cell(start_row+1, 3+j).value)
            ad_m = float(ws_sc.cell(start_row+2, 3+j).value)
            gmv_v = gmv_v * (1 + g)
            revs.append(gmv_v * (tr_m + ad_m))
        return [v/1000 for v in revs]
    bear_r = sim_rev(9)
    base_r = sim_rev(28)
    bull_r = sim_rev(47)
    sc_yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    sx = np.arange(len(sc_yrs))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5), gridspec_kw={"width_ratios": [1.45, 1.0]})
    ax1.plot(sx, bull_r, color=TEAL, marker="^", lw=2.3, label=f"Bull Case (11.2% CAGR -> ${bull_r[-1]:.1f}B)")
    ax1.plot(sx, base_r, color=NAVY, marker="o", lw=2.5, label=f"Base Case (8.0% CAGR -> ${base_r[-1]:.1f}B)")
    ax1.plot(sx, bear_r, color=CORAL, marker="v", lw=2.2, ls="--", label=f"Bear Case (3.9% CAGR -> ${bear_r[-1]:.1f}B)")
    ax1.fill_between(sx, bear_r, bull_r, color=PALE_BLUE, alpha=0.25)
    ax1.set_xticks(sx); ax1.set_xticklabels(sc_yrs, fontsize=8.5)
    ax1.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(10, 20.5)
    ax1.set_title("Revenue Scenarios (FY25A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=7.8)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    sc_names = ["Bear\n(25% Prob)", "Base\n(50% Prob)", "Bull\n(25% Prob)", "Prob-Wtd\nExpected"]
    sc_vals = [snap["bear_target"], snap["target_raw"], snap["bull_target"], snap["prob_weighted_ev"]]
    sb = ax2.bar(np.arange(4), sc_vals, 0.56, color=[CORAL, NAVY, TEAL, BLUE])
    ax2.axhline(snap["spot_price"], color=GOLD, ls="--", lw=1.8, label=f"Spot: ${snap['spot_price']:.2f}")
    for b, v in zip(sb, sc_vals):
        ret = (v/snap["spot_price"]-1)*100
        ax2.text(b.get_x()+b.get_width()/2, b.get_height()+2.5, f"${v:.0f}\n({ret:+.0f}%)", ha="center", fontsize=8, fontweight="bold")
    ax2.set_xticks(np.arange(4)); ax2.set_xticklabels(sc_names, fontsize=8)
    ax2.set_ylabel("Implied Target ($/share)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 152)
    ax2.set_title("Scenario Blended Targets ($/sh)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 19 — Bear / Base / Bull Scenario Trajectories & Probability-Weighted Valuation", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
    add_footer(fig, "Source: Internal draft financial model Scenarios & Valuation Summary tabs [ASSUMPTION]; Spot $109.39 (2026-11-30).")
    save_chart(fig, "chart_19_scenarios_bear_base_bull_rev.png", catalog, "Scenario Analysis", "Draft Model Scenarios Tab")

    # 20. CHART 28 ⭐ — Live 5x5 DCF Sensitivity Heatmap (WACC x Terminal Growth g) — FLOAT-SAFE!
    w_vals = [w*100 for w in snap["sensitivity_wacc"]]
    g_vals = [g*100 for g in snap["sensitivity_g"]]
    mat = np.array(snap["sensitivity_matrix"], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=snap["spot_price"],
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
                annot_kws={"size": 9.5, "weight": "bold"})
    ax.grid(False)
    # Highlight center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title(f"Figure 20 — DCF Sensitivity Heatmap ($/sh): WACC vs. Terminal Growth (Spot: ${snap['spot_price']:.2f})", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    add_footer(fig, "Source: Live SUMPRODUCT 5x5 sensitivity matrix on DCF!C68:G72 (Post-SBC UFCF); Base Case box = $86.95 at 10.21% WACC / 2.50% g.")
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", catalog, "Core Priority — DCF Valuation", "Draft Model DCF Sensitivity Matrix")

    # 21. CHART 29 — DCF Enterprise-to-Equity Valuation Bridge Waterfall
    wf_labels = ["PV Explicit\nUFCFs", "PV Terminal\nValue", "Implied\nEV", "Less:\nGross Debt", "Plus: Cash\n& ST Bonds", "Plus: LT\nDebt Inv.", "Plus: Equity\nStakes", "Implied\nEquity Val."]
    wf_vals = [snap["dcf_pv_ufcf_m"]/1000, snap["dcf_pv_tv_m"]/1000, snap["dcf_ev_m"]/1000,
               -snap["gross_debt_m"]/1000, snap["cash_st_inv_m"]/1000, snap["lt_fixed_inc_m"]/1000,
               snap["equity_inv_m"]/1000, snap["dcf_eq_val_m"]/1000]
    bottoms = [0, wf_vals[0], 0, wf_vals[2]+wf_vals[3], wf_vals[2]+wf_vals[3],
               wf_vals[2]+wf_vals[3]+wf_vals[4], wf_vals[2]+wf_vals[3]+wf_vals[4]+wf_vals[5], 0]
    heights = [abs(v) for v in wf_vals]
    wcols = [BLUE, LT_BLUE, NAVY, CORAL, TEAL, TEAL, GOLD, GREEN]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    wx = np.arange(len(wf_labels))
    bars = ax.bar(wx, heights, bottom=bottoms, width=0.56, color=wcols, edgecolor=DARK, lw=0.6)
    for i, (b, v, bot) in enumerate(zip(bars, wf_vals, bottoms)):
        y_txt = bot + abs(v) + 0.9
        sign = "+" if (v > 0 and i in (4,5,6)) else ""
        lbl = f"{sign}${v:.1f}B" if i != 7 else f"${v:.1f}B\n($86.95/sh)"
        ax.text(b.get_x()+b.get_width()/2, y_txt, lbl, ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.set_xticks(wx); ax.set_xticklabels(wf_labels, fontsize=8.3)
    ax.set_ylabel("Value ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 50)
    ax.set_title("Figure 21 — Base Case DCF Enterprise-to-Equity Valuation Bridge ($B)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Audited DCF tab (Post-SBC UFCF, WACC 10.21%, g 2.50%, 448.0M TSM diluted shares); Q3 2026 BS bridge.")
    save_chart(fig, "chart_29_dcf_ev_to_equity_bridge.png", catalog, "DCF Valuation", "Draft Model DCF Bridge")

    # 22. CHART 30 — Trading Comps Scatter: Revenue Growth vs EV / GAAP EBITDA
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    for r in range(6, 17):
        tk = ws_cmp.cell(r, 2).value
        rg = float(ws_cmp.cell(r, 7).value)*100
        mult = ws_cmp.cell(r, 13).value
        if isinstance(mult, (int, float)) and mult < 50:  # exclude SHOP 82.2x extreme outlier from scatter zoom (note in footer)
            ax.scatter(rg, mult, s=110, color=BLUE, edgecolor=NAVY, alpha=0.85, zorder=3)
            off_y = 0.8 if tk not in ("BABA", "BKNG") else -1.5
            ax.text(rg+0.6, mult+off_y, f"{tk} ({mult:.1f}x)", fontsize=8.3, fontweight="bold", color=DARK)
    eb_ltm_m = float(ws_cmp.cell(24, 13).value)
    eb_27_m = float(ws_cmp.cell(25, 13).value)
    ax.scatter(eb_rg, eb_ltm_m, s=220, color=CORAL, marker="*", edgecolor=DARK, zorder=5, label=f"EBAY LTM ({eb_ltm_m:.1f}x)")
    ax.scatter(float(ws_cmp.cell(25, 7).value)*100, eb_27_m, s=150, color=GOLD, marker="D", edgecolor=DARK, zorder=5, label=f"EBAY FY27E ({eb_27_m:.1f}x)")
    ax.axhline(float(ws_cmp.cell(20, 13).value), color=SLATE, ls="--", lw=1.1, label=f"Peer Median EV/GAAP EBITDA ({float(ws_cmp.cell(20,13).value):.1f}x)")
    ax.set_xlabel("Revenue Growth (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("EV / GAAP EBITDA (Post-SBC, x)", fontsize=10, fontweight="bold")
    ax.set_xlim(4, 48); ax.set_ylim(2, 35)
    ax.set_title("Figure 22 — Global Marketplace Comps: Revenue Growth vs. EV / GAAP EBITDA", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: SEC EDGAR XBRL & Yahoo Finance (2026-11-30). Note: SHOP (82.2x) omitted from y-axis scale for readability; CPNG is NM.")
    save_chart(fig, "chart_30_comps_growth_vs_multiple.png", catalog, "Comparable Companies", "SEC XBRL & Yahoo Finance (2026-11-30)")

    # 23. CHART 31 — Peer Multiples Bar Comparison: GAAP EV/EBITDA vs Ex-SBC Adj EV/EBITDA
    comp_rows = []
    for r in range(6, 17):
        tk = ws_cmp.cell(r, 2).value
        m_g = ws_cmp.cell(r, 13).value
        m_a = ws_cmp.cell(r, 14).value
        if isinstance(m_g, (int, float)) and m_g < 50:
            comp_rows.append((tk, float(m_g), float(m_a)))
    comp_rows.append(("EBAY (LTM)", eb_ltm_m, float(ws_cmp.cell(24, 14).value)))
    comp_rows.append(("EBAY (27E)", eb_27_m, float(ws_cmp.cell(25, 14).value)))
    comp_rows.sort(key=lambda t: t[1], reverse=True)
    tks = [t[0] for t in comp_rows]
    mg_v = [t[1] for t in comp_rows]
    ma_v = [t[2] for t in comp_rows]
    cx_p = np.arange(len(tks))
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    w = 0.38
    c1 = [CORAL if "EBAY" in t else NAVY for t in tks]
    c2 = [GOLD if "EBAY" in t else LT_BLUE for t in tks]
    ax.bar(cx_p - w/2, mg_v, w, color=c1, label="EV / GAAP EBITDA (Post-SBC)")
    ax.bar(cx_p + w/2, ma_v, w, color=c2, label="EV / Adj. EBITDA (Ex-SBC)")
    ax.axhline(float(ws_cmp.cell(20, 13).value), color=NAVY, ls="--", lw=1.0, alpha=0.7, label=f"Peer Median GAAP ({float(ws_cmp.cell(20,13).value):.1f}x)")
    for i, (g_v, a_v) in enumerate(zip(mg_v, ma_v)):
        ax.text(i-w/2, g_v+0.4, f"{g_v:.1f}x", ha="center", fontsize=7.2, fontweight="bold")
        ax.text(i+w/2, a_v+0.4, f"{a_v:.1f}x", ha="center", fontsize=7.0, color=SLATE)
    ax.set_xticks(cx_p); ax.set_xticklabels(tks, rotation=28, ha="right", fontsize=8.5, fontweight="bold")
    ax.set_ylabel("Enterprise Value / EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 35)
    ax.set_title("Figure 23 — Peer Valuation Benchmarking: GAAP (Post-SBC) vs. Ex-SBC EV/EBITDA", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: SEC EDGAR XBRL & Yahoo Finance (2026-11-30). SHOP (82.2x GAAP / 66.0x Adj) excluded from chart scale; CPNG is NM.")
    save_chart(fig, "chart_31_peer_multiples_comparison.png", catalog, "Comparable Companies", "SEC XBRL & Yahoo Finance (2026-11-30)")

    # 24. CHART 32 ⭐ — Valuation Football Field (Horizontal Range Bars)
    ff_methods = [
        "DCF — Perpetuity Growth\n(50% Wt | WACC ±50bp, g ±50bp)",
        "Trading Comps — FY27E\nGAAP EV/EBITDA (25% Wt | 13x–16x)",
        "Trading Comps — FY27E\nNon-GAAP P/E (25% Wt | 14.5x–17.5x)",
        "Cross-Check: DCF Exit\nMultiple (0% Wt | 11.5x–13.5x)",
        "Cross-Check: FY27E\nPost-SBC P/FCF (0% Wt | 18x–23x)",
        "Reference: 52-Week\nTrading Range (0% Wt)",
    ]
    ff_lows = [snap["dcf_low"], snap["comps_ebitda_low"], snap["comps_pe_low"],
               round(float(ws_val["B20"].value), 2), snap["comps_pfcf_low"], snap["week52_low"]]
    ff_mids = [snap["dcf_perp_price"], snap["comps_ebitda_base"], snap["comps_pe_base"],
               snap["dcf_exit_price"], snap["comps_pfcf_base"], snap["spot_price"]]
    ff_highs = [snap["dcf_high"], snap["comps_ebitda_high"], snap["comps_pe_high"],
                round(float(ws_val["D20"].value), 2), snap["comps_pfcf_high"], snap["week52_high"]]
    ff_cols = [NAVY, BLUE, TEAL, LT_BLUE, GOLD, SLATE]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    y_ff = np.arange(len(ff_methods))
    for i, (lo, mid, hi, col) in enumerate(zip(ff_lows, ff_mids, ff_highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor=DARK, lw=0.6)
        ax.scatter([mid], [i], color="white", edgecolor=DARK, s=42, zorder=5)
        ax.text(lo - 1.4, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.5, fontweight="bold")
        ax.text(hi + 1.4, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.5, fontweight="bold")

    ax.axvline(snap["spot_price"], color=CORAL, ls="--", lw=2.0, label=f"Current Price (11/30/26): ${snap['spot_price']:.2f}")
    ax.axvline(snap["target_rounded"], color=DARK, ls="-", lw=2.2, label=f"12M Blended Target (HOLD): ${snap['target_rounded']:.2f} (-8.6%)")
    ax.set_yticks(y_ff); ax.set_yticklabels(ff_methods, fontsize=8.8, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(58, 146)
    ax.set_xlabel("Implied Equity Value Per Share ($)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 24 — eBay Inc. (EBAY) Valuation Football Field ($/share)", fontsize=12, fontweight="bold", color=NAVY, pad=36)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    add_footer(fig, "Source: Audited EBAY_Financial_Model_2026-11-30.xlsx (Valuation Summary, DCF, Comps); white dots mark Base midpoint per method.")
    save_chart(fig, "chart_32_valuation_football_field.png", catalog, "Core Priority — Valuation Summary", "Draft Model Valuation Summary Tab")

    # Write chart_index.txt
    lines = [
        "EBAY INC. (NASDAQ: EBAY) — INSTITUTIONAL CHART INDEX (TASK 4)",
        "Date: 2026-11-30 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        f"Total Charts Generated: {len(catalog)}",
        "=" * 95,
        "",
    ]
    for idx, (fname, sec, src) in enumerate(catalog, 1):
        sz_kb = (CHART_DIR / fname).stat().st_size / 1024
        lines.append(f"Figure {idx:2d} | {fname:46s} | {sec:32s} | {sz_kb:5.1f} KB | {src}")

    lines.extend([
        "",
        "=" * 95,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer Cohort Retention Curves: Omitted — eBay does not disclose annual buyer/seller cohort LTV or NDR tables in 10-K/10-Q filings.",
        "- Individual Focus Category Dollar GMV Breakdown (Collectibles vs. Motors vs. Luxury vs. Refurbished): Omitted — eBay discloses aggregate Focus Category growth (+24% FXN Q3 26) and Strategic Priorities share (~72% ex-Depop), not exact annual audited dollar GMV per sub-category.",
        "- Precedent M&A Transactions Chart: Omitted — assigned 0% valuation weight (near-term buyout of $49B market cap issuer unlikely).",
        "- Sell-Side Consensus Target Distribution: Omitted — Yahoo Finance analyst quote API returned HTTP 401; only verified primary SEC/market data charted.",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(catalog)} 300-DPI PNG charts + chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
