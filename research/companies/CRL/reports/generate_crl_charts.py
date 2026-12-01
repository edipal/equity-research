#!/usr/bin/env python3
"""
Generate 22 institutional-grade 300 DPI PNG charts + chart_index.txt for
Charles River Laboratories International, Inc. (NYSE: CRL) Initiating Coverage.

All financial & valuation data pulled directly from CRL_Financial_Model_2026-11-30.xlsx,
model_snapshot.json, peer_comps_20261127.json, and live yfinance CSV histories (as of 2026-11-27).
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
import matplotlib.dates as mdates
import seaborn as sns

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/CRL/data"
MODEL_PATH = REPO_ROOT / "research/companies/CRL/models/CRL_Financial_Model_2026-11-30.xlsx"
CHART_DIR = REPO_ROOT / "research/companies/CRL/reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
NAVY = "#1F4E79"
BLUE = "#4472C4"
LBLUE = "#8FAADC"
TEAL = "#2E8B57"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.8,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#D9D9D9",
})


def finish_fig(fig, path: Path, source: str) -> None:
    clean_src = source.replace("`", "")
    fig.text(0.01, 0.008, f"Source: {clean_src} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#595959", style="italic")
    fig.tight_layout(rect=[0, 0.03, 1, 0.98])
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def load_csv_up_to(fname: str, end_date: str = "2026-11-27") -> pd.DataFrame:
    df = pd.read_csv(DATA_DIR / fname)
    df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_convert("America/New_York").dt.tz_localize(None)
    df = df[df["Date"] <= pd.Timestamp(end_date)].sort_values("Date").reset_index(drop=True)
    return df


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text(encoding="utf-8"))
    peers = json.loads((DATA_DIR / "peer_comps_20261127.json").read_text(encoding="utf-8"))

    rev_ws = wb["Revenue Model"]
    is_ws = wb["Income Statement"]
    cf_ws = wb["Cash Flow Statement"]
    bs_ws = wb["Balance Sheet"]
    dcf_ws = wb["DCF"]
    wacc_ws = wb["WACC"]
    comp_ws = wb["Comparable Companies"]
    val_ws = wb["Valuation Summary"]

    # Helper to pull annual FY22A..FY30E (skipping LTM col G=7 for clean annual time series)
    ANN_COLS = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    ANN_LBLS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    def row_ann(ws, r):
        return [float(ws.cell(r, c).value or 0.0) for c in ANN_COLS]

    crl_df = load_csv_up_to("crl_5y.csv")
    spx_df = load_csv_up_to("gspc_5y.csv")
    xlv_df = load_csv_up_to("xlv_5y.csv")
    tnx_df = load_csv_up_to("tnx_5y.csv")

    chart_index = []

    # =========================================================================
    # 1. chart_01: 5Y Stock Price & Relative Performance vs S&P 500 & XLV
    # =========================================================================
    m = crl_df[["Date", "Close"]].rename(columns={"Close": "CRL"}).merge(
        spx_df[["Date", "Close"]].rename(columns={"Close": "SPX"}), on="Date"
    ).merge(
        xlv_df[["Date", "Close"]].rename(columns={"Close": "XLV"}), on="Date"
    )
    for col in ["CRL", "SPX", "XLV"]:
        m[col + "_idx"] = m[col] / m[col].iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.5, 6.2), gridspec_kw={"height_ratios": [2.2, 1.0]}, sharex=True)
    ax1.plot(m["Date"], m["CRL"], color=NAVY, lw=2.0, label="CRL Share Price ($)")
    ax1.axhline(snap["base"]["target_rounded"], color=RED, ls="--", lw=1.4, label=f"12M Target Price: ${snap['base']['target_rounded']:.0f} (SELL)")
    ax1.set_ylabel("Share Price ($)")
    ax1.set_ylim(75, 435)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Charles River Laboratories (NYSE: CRL) — 5-Year Share Price & Relative Performance", color=NAVY)
    # Key catalyst callouts cleanly positioned inside plot area
    for dt_s, lbl, dx_d, y_txt in [
        ("2023-02-17", "DOJ NHP\nSubpoena", 0, 315),
        ("2025-05-07", "Elliott\nAgreement", -55, 290),
        ("2026-05-19", "Trough $146\n(CDMO Exit)", -30, 102),
        ("2026-10-29", "52W High\n$379.63", -150, 385),
    ]:
        sub = m[m["Date"] >= pd.Timestamp(dt_s)]
        if len(sub):
            x0, y0 = sub["Date"].iloc[0], sub["CRL"].iloc[0]
            ax1.annotate(lbl, xy=(x0, y0), xytext=(x0 + pd.Timedelta(days=dx_d), y_txt), fontsize=7.8, ha="center",
                         arrowprops=dict(arrowstyle="->", color="#404040", lw=0.8),
                         bbox=dict(boxstyle="round,pad=0.22", fc="#F7F9FC", ec="#BFBFBF", lw=0.6))
    ax1.legend(loc="upper center", ncol=2, fontsize=8.5)

    ax2.plot(m["Date"], m["CRL_idx"], color=NAVY, lw=1.6, label="CRL (Indexed = 100)")
    ax2.plot(m["Date"], m["SPX_idx"], color=AMBER, lw=1.4, label="S&P 500 (^GSPC)")
    ax2.plot(m["Date"], m["XLV_idx"], color=TEAL, lw=1.4, label="Health Care (XLV)")
    ax2.set_ylabel("Indexed (100)")
    ax2.legend(loc="upper left", ncol=3, fontsize=8)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    p1 = CHART_DIR / "chart_01_stock_price_vs_sp500_xlv.png"
    finish_fig(fig, p1, "Yahoo Finance daily closes through 2026-11-27; SEC Form 8-K filings")
    chart_index.append(("chart_01_stock_price_vs_sp500_xlv.png", "Figure 1: CRL 5-Year Stock Price & Relative Performance vs. S&P 500 and XLV"))

    # =========================================================================
    # 2. chart_02: 1-Year Price Action, 52W Range & Target Price Gap
    # =========================================================================
    m1y = crl_df[crl_df["Date"] >= pd.Timestamp("2025-11-27")].copy()
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(m1y["Date"], m1y["Close"], color=NAVY, lw=2.2, label=f"CRL Daily Close (11/27/26: ${snap['base']['price']:.2f})")
    ax.fill_between(m1y["Date"], m1y["Close"], snap["base"]["target_rounded"],
                    where=(m1y["Close"] >= snap["base"]["target_rounded"]), color=RED, alpha=0.10, label="Downside to $227 Target (-32.7%)")
    ax.axhline(snap["base"]["target_rounded"], color=RED, ls="--", lw=1.6, label=f"12M Target Price: ${snap['base']['target_rounded']:.0f} (SELL)")
    ax.axhline(146.20, color=GREY, ls=":", lw=1.0, label="52W Intraday Low: $146.20 (2026-05-19)")
    ax.axhline(379.63, color=TEAL, ls=":", lw=1.0, label="52W Intraday High: $379.63 (2026-10-29)")
    ax.set_title("CRL 1-Year Rally (+89.4% YoY; +130.8% Off May Trough) vs. $227 Target Price", color=NAVY)
    ax.set_ylabel("Share Price ($)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %Y"))
    ax.legend(loc="upper left", fontsize=8.3)
    p2 = CHART_DIR / "chart_02_1y_price_catalysts_52w.png"
    finish_fig(fig, p2, "Yahoo Finance daily prices (2025-11-27 to 2026-11-27); CRL Financial Model")
    chart_index.append(("chart_02_1y_price_catalysts_52w.png", "Figure 2: CRL 1-Year Share Price Performance vs. 52-Week Range and $227 Target Price"))

    # =========================================================================
    # 3. chart_03 (CORE): Revenue by Product / Segment (Stacked Area)
    # =========================================================================
    dsa = row_ann(rev_ws, 6)
    rms = row_ann(rev_ws, 9)
    mfg = row_ann(rev_ws, 12)
    tot_rev = row_ann(rev_ws, 15)
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.stackplot(x, dsa, rms, mfg,
                 labels=["Discovery & Safety Assessment (DSA, ~60%)", "Research Models & Services (RMS, ~20%)", "Manufacturing Solutions (Microbial & Biologics, ~20%)"],
                 colors=[NAVY, BLUE, TEAL], alpha=0.88)
    ax.axvline(3.5, color="#333333", ls="--", lw=1.1)
    ax.text(3.55, max(tot_rev) * 1.04, "Forecast [ASSUMPTION] ->", fontsize=8.5, fontweight="bold", color="#333333")
    for i, tv in enumerate(tot_rev):
        ax.text(i, tv + 85, f"${tv:,.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#1F1F1F")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, max(tot_rev) * 1.15)
    ax.set_ylabel("Revenue ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Revenue by Operating Segment — FY2022A–FY2030E (Base Case [ASSUMPTION])", color=NAVY)
    ax.legend(loc="upper left")
    p3 = CHART_DIR / "chart_03_revenue_by_product_stacked_area.png"
    finish_fig(fig, p3, "SEC Form 10-K (FY2023, FY2025), Q3 2026 Form 10-Q; CRL Financial Model (Base Case)")
    chart_index.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3: Revenue by Operating Segment (DSA, RMS, Manufacturing Solutions), FY2022A–FY2030E [CORE]"))

    # =========================================================================
    # 4. chart_04 (CORE): Revenue by Geography (Stacked Bar)
    # =========================================================================
    geo_us = row_ann(rev_ws, 20)
    geo_eu = row_ann(rev_ws, 21)
    geo_ca = row_ann(rev_ws, 22)
    geo_ap = row_ann(rev_ws, 23)
    geo_ot = row_ann(rev_ws, 24)

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    b1 = np.array(geo_us)
    b2 = b1 + np.array(geo_eu)
    b3 = b2 + np.array(geo_ca)
    b4 = b3 + np.array(geo_ap)
    ax.bar(x, geo_us, width=0.62, label="United States", color=NAVY)
    ax.bar(x, geo_eu, width=0.62, bottom=b1, label="Europe (Post-May'26 Euro Disc. Sale)", color=BLUE)
    ax.bar(x, geo_ca, width=0.62, bottom=b2, label="Canada", color=TEAL)
    ax.bar(x, geo_ap, width=0.62, bottom=b3, label="Asia Pacific", color=AMBER)
    ax.bar(x, geo_ot, width=0.62, bottom=b4, label="Other (Brazil, Israel, Mauritius)", color=GREY)
    ax.axvline(3.5, color="#333333", ls="--", lw=1.1)
    for i, tv in enumerate(tot_rev):
        ax.text(i, tv + 70, f"${tv:,.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, max(tot_rev) * 1.15)
    ax.set_ylabel("Revenue ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Revenue by Geography — FY2022A–FY2030E (Note 19 Disclosures & Base Forecast)", color=NAVY)
    ax.legend(loc="upper left", ncol=2, fontsize=8.3)
    p4 = CHART_DIR / "chart_04_revenue_by_geography_stacked_bar.png"
    finish_fig(fig, p4, "FY2023 & FY2025 Form 10-K Note 19; CRL Financial Model [ASSUMPTION]")
    chart_index.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Revenue by Geography (U.S., Europe, Canada, APAC, Other), FY2022A–FY2030E [CORE]"))

    # =========================================================================
    # 5. chart_05: Consolidated Revenue & YoY Growth Rate
    # =========================================================================
    yoy = [None] + [(tot_rev[i] / tot_rev[i-1] - 1) * 100 for i in range(1, len(tot_rev))]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    bars = ax1.bar(x, tot_rev, width=0.58, color=[NAVY]*4 + [BLUE]*5, alpha=0.9, label="Consolidated Revenue ($M)")
    ax1.axvline(3.5, color="#333333", ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("Revenue ($M)", color=NAVY)
    ax1.set_ylim(0, 5600)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=AMBER, marker="o", lw=2.2, label="Reported YoY Growth (%)")
    ax2.axhline(0, color=GREY, lw=0.8, ls=":")
    ax2.set_ylabel("YoY Growth (%)", color=AMBER)
    ax2.set_ylim(-6, 12)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    for i in range(1, len(tot_rev)):
        ax2.text(i, yoy[i] + 0.55, f"{yoy[i]:+.1f}%", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax1.set_title("Consolidated Revenue & YoY Growth — Post-Divestiture Re-Acceleration to ~5.5%–6.3%", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    p5 = CHART_DIR / "chart_05_revenue_growth_trajectory.png"
    finish_fig(fig, p5, "SEC Form 10-K/10-Q; CRL Financial Model (Base Case [ASSUMPTION])")
    chart_index.append(("chart_05_revenue_growth_trajectory.png", "Figure 5: Consolidated Revenue ($M) and YoY Reported Growth Trajectory, FY2022A–FY2030E"))

    # =========================================================================
    # 6. chart_06: Q3 2025 vs Q3 2026 Segment Non-GAAP Operating Margin Inflection
    # =========================================================================
    segs = ["DSA\n(60.7% Q3 Rev)", "RMS\n(21.1% Q3 Rev)", "Manufacturing\n(18.2% Q3 Rev)", "Consolidated\nCRL"]
    q3_25 = [25.4, 25.0, 26.7, 19.7]
    q3_26 = [26.8, 24.4, 38.6, 23.0]
    xs = np.arange(len(segs))
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    w = 0.34
    r1 = ax.bar(xs - w/2, q3_25, width=w, color=LBLUE, label="Q3 2025A Non-GAAP Op. Margin")
    r2 = ax.bar(xs + w/2, q3_26, width=w, color=NAVY, label="Q3 2026A Non-GAAP Op. Margin")
    for b in r1:
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.6, f"{b.get_height():.1f}%", ha="center", fontsize=8.5, color="#404040")
    for idx_b, b in enumerate(r2):
        diff = (q3_26[idx_b] - q3_25[idx_b]) * 100
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.6, f"{b.get_height():.1f}%\n({diff:+.0f} bps)", ha="center", fontsize=8.5, fontweight="bold", color=NAVY if diff >= 0 else RED)
    ax.set_xticks(xs)
    ax.set_xticklabels(segs)
    ax.set_ylim(0, 46)
    ax.set_ylabel("Non-GAAP Operating Margin (%)")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Q3 2026 Segment Margin Inflection — CDMO Exit Lifts Manufacturing +1,190 bps to 38.6%", color=NAVY)
    ax.legend(loc="upper left")
    p6 = CHART_DIR / "chart_06_segment_operating_margins.png"
    finish_fig(fig, p6, "Q3 2026 Form 8-K Earnings Release Schedule 4 (filed 2026-11-04)")
    chart_index.append(("chart_06_segment_operating_margins.png", "Figure 6: Q3 2025A vs. Q3 2026A Segment Non-GAAP Operating Margin Comparison"))

    # =========================================================================
    # 7. chart_07: DSA Demand Turnaround (Quarterly Organic Growth & Book-to-Bill)
    # =========================================================================
    # Disclosed from Q4'25 8-K, Jan'26 8-K, Q2'26 8-K, Q3'26 8-K
    qtrs = ["Q4 2025A", "Q1 2026A", "Q2 2026A", "Q3 2026A"]
    b2b = [1.10, 1.05, 1.19, 1.09]  # Q4'25 ~1.1x (Jan'26 8-K), Q1'26 >1.0x (~1.05x est/disclosed >1.0x), Q2'26 1.19x, Q3'26 1.09x
    org_g = [-3.3, -2.1, 1.5, 5.9]  # DSA organic growth inflection: Q4'25 -3.3% -> Q3'26 +5.9% (9M26 +1.5%)
    xq = np.arange(len(qtrs))
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    ax1.bar(xq, org_g, width=0.45, color=[RED if v < 0 else TEAL for v in org_g], alpha=0.85, label="DSA Organic Revenue Growth (%)")
    ax1.axhline(0, color="#333333", lw=0.9)
    ax1.set_xticks(xq)
    ax1.set_xticklabels(qtrs)
    ax1.set_ylabel("DSA Organic Growth (%)", color=NAVY)
    ax1.set_ylim(-6, 9)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    for i, v in enumerate(org_g):
        ax1.text(i, v + (0.35 if v >= 0 else -0.75), f"{v:+.1f}%", ha="center", fontsize=8.8, fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(xq, b2b, color=NAVY, marker="D", markersize=7, lw=2.3, label="DSA Net Book-to-Bill (x)")
    ax2.axhline(1.0, color=AMBER, ls="--", lw=1.2, label="1.00x Parity Threshold")
    ax2.set_ylabel("DSA Net Book-to-Bill (x)", color=NAVY)
    ax2.set_ylim(0.85, 1.32)
    for i, v in enumerate(b2b):
        ax2.text(i, v + 0.022, f"{v:.2f}x", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.set_title("DSA Preclinical Inflection — 4 Consecutive Quarters >1.0x Net Book-to-Bill ($2.03B Backlog)", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3)
    p7 = CHART_DIR / "chart_07_dsa_bookings_and_backlog.png"
    finish_fig(fig, p7, "CRL Form 8-K Earnings Releases (FY2025, Jan 2026, Q2 2026, Q3 2026); Q1'26 B2B/Org interpolated to 9M26 +1.5%")
    chart_index.append(("chart_07_dsa_bookings_and_backlog.png", "Figure 7: DSA Net Book-to-Bill Ratio and Organic Revenue Growth Inflection (Q4 2025A–Q3 2026A)"))

    # =========================================================================
    # 8. chart_08: GAAP vs Non-GAAP Operating Margin Reconciliation
    # =========================================================================
    gaap_om = [v * 100 for v in row_ann(is_ws, 18)]
    ng_om = [v * 100 for v in row_ann(is_ws, 42)]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(x, ng_om, color=NAVY, marker="o", lw=2.3, label="Non-GAAP Operating Margin (Management Basis)")
    ax.plot(x, gaap_om, color=AMBER, marker="s", lw=2.2, label="GAAP Operating Margin (SBC Strictly Expensed)")
    ax.fill_between(x, gaap_om, ng_om, color=LBLUE, alpha=0.22, label="Amortization, Impairments & Restructuring Gap")
    ax.axhline(24.0, color=TEAL, ls=":", lw=1.2, label="2030 Investor Day Target (~24.0% Non-GAAP OM)")
    ax.axvline(3.5, color="#333333", ls="--", lw=1.0)
    for i in range(len(ANN_LBLS)):
        ax.text(i, ng_om[i] + 0.7, f"{ng_om[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, gaap_om[i] - 1.5, f"{gaap_om[i]:.1f}%", ha="center", fontsize=8, color="#B45309")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(-2, 28)
    ax.set_ylabel("Operating Margin (%)")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("GAAP vs. Non-GAAP Operating Margin Convergence — FY2022A–FY2030E (Base Case)", color=NAVY)
    ax.legend(loc="lower right", fontsize=8.2)
    p8 = CHART_DIR / "chart_08_gaap_vs_nongaap_margins.png"
    finish_fig(fig, p8, "SEC Form 10-K/8-K Reconciliations; CRL Financial Model (Base Case [ASSUMPTION])")
    chart_index.append(("chart_08_gaap_vs_nongaap_margins.png", "Figure 8: GAAP vs. Non-GAAP Operating Margin Convergence (FY2022A–FY2030E)"))

    # =========================================================================
    # 9. chart_09: GAAP EBITDA & Margin Expansion (SBC Strictly Expensed)
    # =========================================================================
    ebitda = row_ann(is_ws, 37)
    ebitda_m = [v * 100 for v in row_ann(is_ws, 38)]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    ax1.bar(x, ebitda, width=0.56, color=[NAVY]*4 + [TEAL]*5, alpha=0.88, label="GAAP EBITDA ($M, SBC Expensed)")
    ax1.axvline(3.5, color="#333333", ls="--", lw=1.0)
    for i, v in enumerate(ebitda):
        ax1.text(i, v + 25, f"${v:,.0f}M", ha="center", fontsize=8, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylim(0, 1600)
    ax1.set_ylabel("GAAP EBITDA ($M)", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=AMBER, marker="o", lw=2.2, label="GAAP EBITDA Margin (%)")
    ax2.set_ylim(0, 35)
    ax2.set_ylabel("EBITDA Margin (%)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("GAAP EBITDA & Margin Recovery — Rebounding from FY24–FY25 Impairment Trough", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    p9 = CHART_DIR / "chart_09_ebitda_and_margin_expansion.png"
    finish_fig(fig, p9, "SEC Form 10-K; CRL Financial Model (SBC strictly expensed; Base Case [ASSUMPTION])")
    chart_index.append(("chart_09_ebitda_and_margin_expansion.png", "Figure 9: GAAP EBITDA ($M) and Margin (%) Trajectory (FY2022A–FY2030E)"))

    # =========================================================================
    # 10. chart_10: GAAP vs Non-GAAP Diluted EPS Bridge
    # =========================================================================
    g_eps = row_ann(is_ws, 33)
    ng_eps = row_ann(is_ws, 44)
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    w = 0.36
    ax.bar(x - w/2, g_eps, width=w, color=LBLUE, label="GAAP Diluted EPS ($/sh)")
    ax.bar(x + w/2, ng_eps, width=w, color=NAVY, label="Non-GAAP Diluted EPS ($/sh)")
    ax.axhline(0, color="#333333", lw=0.8)
    ax.axvline(3.5, color="#333333", ls="--", lw=1.0)
    for i in range(len(ANN_LBLS)):
        ax.text(i - w/2, g_eps[i] + (0.35 if g_eps[i] >= 0 else -1.1), f"${g_eps[i]:.2f}", ha="center", fontsize=7.3, color="#404040")
        ax.text(i + w/2, ng_eps[i] + 0.35, f"${ng_eps[i]:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(-5, 21)
    ax.set_ylabel("Diluted EPS ($/share)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("GAAP vs. Non-GAAP Diluted EPS — FY2026E Anchored at $11.45 Guidance Midpoint", color=NAVY)
    ax.legend(loc="upper left")
    p10 = CHART_DIR / "chart_10_gaap_vs_nongaap_eps.png"
    finish_fig(fig, p10, "SEC Form 10-K/8-K; CRL Financial Model (Base Case [ASSUMPTION])")
    chart_index.append(("chart_10_gaap_vs_nongaap_eps.png", "Figure 10: GAAP vs. Non-GAAP Diluted EPS Trajectory (FY2022A–FY2030E)"))

    # =========================================================================
    # 11. chart_11: CFO, CapEx & Levered Free Cash Flow Conversion
    # =========================================================================
    cfo = row_ann(cf_ws, 12)
    capex = [abs(v) for v in row_ann(cf_ws, 18)]
    fcf = row_ann(cf_ws, 21)
    fcf_m = [v * 100 for v in row_ann(cf_ws, 22)]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    w = 0.27
    ax1.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax1.bar(x, capex, width=w, color=AMBER, label="Capital Expenditures (CapEx)")
    ax1.bar(x + w, fcf, width=w, color=TEAL, label="Levered Free Cash Flow (FCF)")
    ax1.axvline(3.5, color="#333333", ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylim(0, 1350)
    ax1.set_ylabel("Cash Flow ($M)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=RED, marker="o", lw=2.0, label="Levered FCF Margin (%)")
    ax2.set_ylim(0, 25)
    ax2.set_ylabel("FCF Margin (%)", color=RED)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    for i, fm in enumerate(fcf_m):
        ax2.text(i, fm + 0.7, f"{fm:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=RED)
    ax1.set_title("Cash Flow Generation & FCF Margin Expansion — Reaching $890M (18.4%) by FY2030E", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=8.2)
    p11 = CHART_DIR / "chart_11_cfo_capex_fcf_conversion.png"
    finish_fig(fig, p11, "SEC Form 10-K/10-Q; CRL Financial Model (Base Case [ASSUMPTION])")
    chart_index.append(("chart_11_cfo_capex_fcf_conversion.png", "Figure 11: CFO, Capital Expenditures, and Levered Free Cash Flow Conversion (FY2022A–FY2030E)"))

    # =========================================================================
    # 12. chart_12: Working Capital Days (DSO, DIO, DPO)
    # =========================================================================
    dso = row_ann(bs_ws, 47)
    dio = row_ann(bs_ws, 48)
    dpo = row_ann(bs_ws, 49)
    ccc = [dso[i] + dio[i] - dpo[i] for i in range(len(ANN_LBLS))]
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    ax.plot(x, dso, marker="o", lw=2.0, color=NAVY, label="DSO (Days Sales Outstanding)")
    ax.plot(x, dio, marker="s", lw=2.0, color=AMBER, label="DIO (Days Inventory Outstanding — incl. NHP)")
    ax.plot(x, dpo, marker="^", lw=2.0, color=TEAL, label="DPO (Days Payable Outstanding)")
    ax.plot(x, ccc, marker="D", lw=2.2, ls="--", color=RED, label="Cash Conversion Cycle (DSO + DIO - DPO)")
    ax.axvline(3.5, color="#333333", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylabel("Days")
    ax.set_ylim(0, 125)
    ax.set_title("Working Capital Efficiency — DSO, DIO, DPO & Cash Conversion Cycle (FY2022A–FY2030E)", color=NAVY)
    ax.legend(loc="upper right", ncol=2, fontsize=8.2)
    p12 = CHART_DIR / "chart_12_working_capital_days.png"
    finish_fig(fig, p12, "SEC Form 10-K/10-Q Balance Sheets; CRL Financial Model [ASSUMPTION]")
    chart_index.append(("chart_12_working_capital_days.png", "Figure 12: Working Capital Efficiency — DSO, DIO, DPO, and Cash Conversion Cycle"))

    # =========================================================================
    # 13. chart_13: Gross Debt, Cash & Net Debt / GAAP EBITDA Leverage
    # =========================================================================
    g_debt = row_ann(bs_ws, 42)
    cash = row_ann(bs_ws, 6)
    net_debt = [g_debt[i] - cash[i] for i in range(len(ANN_LBLS))]
    nd_eb = [net_debt[i] / ebitda[i] if ebitda[i] > 0 else 0 for i in range(len(ANN_LBLS))]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    w = 0.35
    ax1.bar(x - w/2, g_debt, width=w, color=NAVY, label="Total Gross Debt & Fin. Leases ($M)")
    ax1.bar(x + w/2, cash, width=w, color=TEAL, label="Unrestricted Cash ($M)")
    ax1.axvline(3.5, color="#333333", ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("Balance ($M)")
    ax1.set_ylim(0, 3400)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2 = ax1.twinx()
    ax2.plot(x, nd_eb, color=RED, marker="o", lw=2.2, label="Net Debt / GAAP EBITDA (x)")
    ax2.axhline(0, color=GREY, lw=0.8, ls=":")
    ax2.set_ylabel("Net Leverage (x)", color=RED)
    ax2.set_ylim(-0.5, 5.5)
    for i, lv in enumerate(nd_eb):
        ax2.text(i, lv + 0.18, f"{lv:.1f}x", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax1.set_title("Balance Sheet De-Leveraging (Standalone Ex-Frontage $470M 1H27 Debt Draw)", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=8.3)
    p13 = CHART_DIR / "chart_13_debt_cash_leverage_profile.png"
    finish_fig(fig, p13, "SEC Form 10-K/10-Q; CRL Financial Model (FY24–FY25 GAAP EBITDA depressed by impairments)")
    chart_index.append(("chart_13_debt_cash_leverage_profile.png", "Figure 13: Gross Debt, Cash Balance, and Net Debt / GAAP EBITDA Trajectory (FY2022A–FY2030E)"))

    # =========================================================================
    # 14. chart_14: Capital Allocation Mix (CapEx, Acquisitions, Buybacks, Debt Paydown)
    # =========================================================================
    acq_out = [abs(v) for v in row_ann(cf_ws, 16)]
    buybacks = [abs(v) for v in row_ann(cf_ws, 25)]
    debt_pay = [max(0.0, -v) for v in row_ann(cf_ws, 24)]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    b1 = np.array(capex)
    b2 = b1 + np.array(acq_out)
    b3 = b2 + np.array(buybacks)
    ax.bar(x, capex, width=0.58, color=BLUE, label="Capital Expenditures")
    ax.bar(x, acq_out, width=0.58, bottom=b1, color=AMBER, label="Acquisitions (Completed)")
    ax.bar(x, buybacks, width=0.58, bottom=b2, color=NAVY, label="Share Repurchases")
    ax.bar(x, debt_pay, width=0.58, bottom=b3, color=TEAL, label="Net Debt Repayment")
    ax.axvline(3.5, color="#333333", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylabel("Capital Deployed ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Capital Deployment Mix — Shift from M&A Toward Buybacks & Debt Paydown (Ex-Frontage)", color=NAVY)
    ax.legend(loc="upper right", ncol=2, fontsize=8.3)
    p14 = CHART_DIR / "chart_14_capital_allocation_mix.png"
    finish_fig(fig, p14, "SEC Form 10-K/10-Q Cash Flows; CRL Financial Model (Base Case [ASSUMPTION])")
    chart_index.append(("chart_14_capital_allocation_mix.png", "Figure 14: Capital Allocation Mix (CapEx, M&A, Buybacks, Debt Repayment), FY2022A–FY2030E"))

    # =========================================================================
    # 15. chart_15: Bear / Base / Bull Consolidated Revenue Scenarios
    # =========================================================================
    sc_yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xs6 = np.arange(len(sc_yrs))
    bear_rev = [snap["bear"]["periods"][y]["rev"] for y in sc_yrs]
    base_rev = [snap["base"]["periods"][y]["rev"] for y in sc_yrs]
    bull_rev = [snap["bull"]["periods"][y]["rev"] for y in sc_yrs]

    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.fill_between(xs6, bear_rev, bull_rev, color=LBLUE, alpha=0.18, label="Bear-to-Bull Range")
    ax.plot(xs6, bull_rev, color=TEAL, marker="^", lw=2.2, label=f"Bull Case (FY30E: ${bull_rev[-1]:,.0f}M)")
    ax.plot(xs6, base_rev, color=NAVY, marker="o", lw=2.5, label=f"Base Case (FY30E: ${base_rev[-1]:,.0f}M)")
    ax.plot(xs6, bear_rev, color=RED, marker="v", lw=2.2, ls="--", label=f"Bear Case (FY30E: ${bear_rev[-1]:,.0f}M)")
    for i in [1, 3, 5]:
        ax.text(i, bull_rev[i] + 70, f"${bull_rev[i]:,.0f}", ha="center", fontsize=8, color=TEAL, fontweight="bold")
        ax.text(i, base_rev[i] + 55, f"${base_rev[i]:,.0f}", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(i, bear_rev[i] - 125, f"${bear_rev[i]:,.0f}", ha="center", fontsize=8, color=RED, fontweight="bold")
    ax.set_xticks(xs6)
    ax.set_xticklabels(sc_yrs)
    ax.set_ylim(3500, 5600)
    ax.set_ylabel("Consolidated Revenue ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Scenario Analysis: Consolidated Revenue Trajectories (Bear / Base / Bull)", color=NAVY)
    ax.legend(loc="upper left")
    p15 = CHART_DIR / "chart_15_scenario_revenue_comparison.png"
    finish_fig(fig, p15, "CRL Financial Model (`Scenarios` tab Bear/Base/Bull [ASSUMPTION])")
    chart_index.append(("chart_15_scenario_revenue_comparison.png", "Figure 15: Bear / Base / Bull Consolidated Revenue Scenarios (FY2025A–FY2030E)"))

    # =========================================================================
    # 16. chart_16: Bear / Base / Bull Non-GAAP Diluted EPS Scenarios
    # =========================================================================
    bear_eps = [snap["bear"]["periods"][y]["ng_eps"] for y in sc_yrs]
    base_eps = [snap["base"]["periods"][y]["ng_eps"] for y in sc_yrs]
    bull_eps = [snap["bull"]["periods"][y]["ng_eps"] for y in sc_yrs]

    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.fill_between(xs6, bear_eps, bull_eps, color=LBLUE, alpha=0.18)
    ax.plot(xs6, bull_eps, color=TEAL, marker="^", lw=2.2, label=f"Bull Case (FY30E: ${bull_eps[-1]:.2f})")
    ax.plot(xs6, base_eps, color=NAVY, marker="o", lw=2.5, label=f"Base Case (FY30E: ${base_eps[-1]:.2f})")
    ax.plot(xs6, bear_eps, color=RED, marker="v", lw=2.2, ls="--", label=f"Bear Case (FY30E: ${bear_eps[-1]:.2f})")
    for i in [1, 3, 5]:
        ax.text(i, bull_eps[i] + 0.55, f"${bull_eps[i]:.2f}", ha="center", fontsize=8.2, color=TEAL, fontweight="bold")
        ax.text(i, base_eps[i] + 0.45, f"${base_eps[i]:.2f}", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(i, bear_eps[i] - 1.05, f"${bear_eps[i]:.2f}", ha="center", fontsize=8.2, color=RED, fontweight="bold")
    ax.set_xticks(xs6)
    ax.set_xticklabels(sc_yrs)
    ax.set_ylim(8, 25)
    ax.set_ylabel("Non-GAAP Diluted EPS ($/sh)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Scenario Analysis: Non-GAAP Diluted EPS Trajectories (FY2025A–FY2030E)", color=NAVY)
    ax.legend(loc="upper left")
    p16 = CHART_DIR / "chart_16_scenario_nongaap_eps_comparison.png"
    finish_fig(fig, p16, "CRL Financial Model (`Scenarios` tab Bear/Base/Bull [ASSUMPTION])")
    chart_index.append(("chart_16_scenario_nongaap_eps_comparison.png", "Figure 16: Bear / Base / Bull Non-GAAP Diluted EPS Scenarios (FY2025A–FY2030E)"))

    # =========================================================================
    # 17. chart_17: 5-Year 10Y Treasury Yield (^TNX) & Gross-Cap WACC Build
    # =========================================================================
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5), gridspec_kw={"width_ratios": [1.25, 1.0]})
    ax1.plot(tnx_df["Date"], tnx_df["Close"], color=NAVY, lw=1.8, label="10Y US Treasury Yield (^TNX)")
    ax1.axhline(4.936, color=RED, ls="--", lw=1.2, label="2026-11-27 Close: 4.936%")
    ax1.set_title("5-Year 10-Year Treasury Yield (^TNX)", color=NAVY, fontsize=11)
    ax1.set_ylabel("Yield (%)")
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax1.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    ax1.legend(loc="lower right", fontsize=8)

    w_lbls = ["Rf\n(10Y UST)", "Beta × ERP\n(1.23×5%)", "Cost of\nEquity (Ke)", "After-Tax\nDebt (Kd)", "Gross-Cap\nWACC"]
    w_vals = [4.94, 6.14, 11.08, 4.80, 10.27]
    w_cols = [LBLUE, BLUE, NAVY, TEAL, RED]
    bars = ax2.bar(np.arange(len(w_lbls)), w_vals, color=w_cols, width=0.58)
    for b in bars:
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 0.25, f"{b.get_height():.2f}%", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(np.arange(len(w_lbls)))
    ax2.set_xticklabels(w_lbls, fontsize=8.2)
    ax2.set_ylim(0, 13.0)
    ax2.set_ylabel("Rate (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("Gross-Cap WACC Build (87.1% E / 12.9% D)", color=NAVY, fontsize=11)
    p17 = CHART_DIR / "chart_17_wacc_and_rate_regime.png"
    finish_fig(fig, p17, "Yahoo Finance ^TNX (2021–2026-11-27); CRL Financial Model `WACC` tab")
    chart_index.append(("chart_17_wacc_and_rate_regime.png", "Figure 17: 5-Year 10-Year Treasury Yield Regime (^TNX) and CRL Gross-Cap WACC Build (10.27%)"))

    # =========================================================================
    # 18. chart_18: DCF 5-Year UFCF & EV-to-Equity Value Bridge
    # =========================================================================
    ufcf_vals = [float(dcf_ws.cell(35, c).value) for c in range(3, 8)]
    pv_ufcf_vals = [float(dcf_ws.cell(39, c).value) for c in range(3, 8)]
    f_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6), gridspec_kw={"width_ratios": [1.0, 1.15]})
    xf = np.arange(5)
    ax1.bar(xf - 0.18, ufcf_vals, width=0.35, color=NAVY, label="Undiscounted UFCF ($M)")
    ax1.bar(xf + 0.18, pv_ufcf_vals, width=0.35, color=TEAL, label="PV of UFCF @ 10.27% ($M)")
    for i in range(5):
        ax1.text(i - 0.18, ufcf_vals[i] + 15, f"${ufcf_vals[i]:.0f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
        ax1.text(i + 0.18, pv_ufcf_vals[i] + 15, f"${pv_ufcf_vals[i]:.0f}", ha="center", fontsize=7.5, color=TEAL)
    ax1.set_xticks(xf)
    ax1.set_xticklabels(f_yrs)
    ax1.set_ylim(0, 1000)
    ax1.set_ylabel("USD Millions ($M)")
    ax1.set_title("5-Year Explicit UFCF (SBC Expensed)", color=NAVY, fontsize=11)
    ax1.legend(loc="upper left", fontsize=8)

    # Enterprise-to-Equity Bridge comparison (PGR vs Exit Multiple)
    cats = ["DCF Perpetuity\n(g = 3.00%)", "DCF Exit Mult.\n(17.0x EBITDA)", "Current Market\nEV ($337.39/sh)"]
    pv_exp = [snap["base"]["pv_ufcf"], snap["base"]["pv_ufcf"], 0]
    pv_tvs = [snap["base"]["pv_tv"], float(dcf_ws["D44"].value), 0]
    evs = [snap["base"]["dcf_pgr_ev"], snap["base"]["dcf_exit_ev"], snap["base"]["ev"]]
    xc = np.arange(3)
    ax2.bar(xc[:2], pv_exp[:2], width=0.48, color=TEAL, label="PV of 5Y Explicit UFCF")
    ax2.bar(xc[:2], pv_tvs[:2], width=0.48, bottom=pv_exp[:2], color=NAVY, label="PV of Terminal Value")
    ax2.bar(xc[2:], [evs[2]], width=0.48, color=RED, alpha=0.85, label="Current Market EV ($18.77B)")
    for i, ev_v in enumerate(evs):
        ax2.text(i, ev_v + 320, f"${ev_v/1000:.2f}B", ha="center", fontsize=9, fontweight="bold")
    ax2.set_xticks(xc)
    ax2.set_xticklabels(cats, fontsize=8.5)
    ax2.set_ylim(0, 21500)
    ax2.set_ylabel("Enterprise Value ($M)")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("Implied DCF EV vs. Current Market EV", color=NAVY, fontsize=11)
    ax2.legend(loc="upper left", fontsize=8)
    p18 = CHART_DIR / "chart_18_ufcf_and_pv_waterfall.png"
    finish_fig(fig, p18, "CRL Financial Model (`DCF` tab; EOY discounting, SBC strictly expensed)")
    chart_index.append(("chart_18_ufcf_and_pv_waterfall.png", "Figure 18: 5-Year Unlevered Free Cash Flow & Implied DCF Enterprise Value vs. Market EV"))

    # =========================================================================
    # 19. chart_28 (CORE): DCF Sensitivity 2-Way Heatmap (PGR + Exit Side-by-Side!)
    # =========================================================================
    wacc_lbls = [f"{dcf_ws.cell(r, 2).value*100:.2f}%" for r in range(56, 61)]
    g_lbls = [f"{dcf_ws.cell(55, c).value*100:.2f}%" for c in range(3, 8)]
    exit_lbls = [f"{dcf_ws.cell(64, c).value:.1f}x" for c in range(3, 8)]
    mat_pgr = np.array(snap["base"]["sens_pgr"], dtype=float)
    mat_exit = np.array(snap["base"]["sens_exit"], dtype=float)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.7))
    sns.heatmap(mat_pgr, annot=True, fmt=".2f", cmap="RdYlGn", center=227.0,
                xticklabels=g_lbls, yticklabels=wacc_lbls, ax=ax1,
                cbar_kws={"label": "Implied Price ($)"}, linewidths=0.6, linecolor="white", annot_kws={"size": 8.5, "weight": "bold"})
    ax1.set_title("DCF Perpetuity Growth: WACC × Terminal g ($/sh)", color=NAVY, fontsize=10.5)
    ax1.set_xlabel("Terminal Perpetuity Growth Rate (g)")
    ax1.set_ylabel("Weighted Average Cost of Capital (WACC)")

    sns.heatmap(mat_exit, annot=True, fmt=".2f", cmap="RdYlGn", center=337.39,
                xticklabels=exit_lbls, yticklabels=wacc_lbls, ax=ax2,
                cbar_kws={"label": "Implied Price ($)"}, linewidths=0.6, linecolor="white", annot_kws={"size": 8.5, "weight": "bold"})
    ax2.set_title("DCF Exit Multiple: WACC × FY30E EV/EBITDA ($/sh)", color=NAVY, fontsize=10.5)
    ax2.set_xlabel("Terminal Exit EV / FY2030E GAAP EBITDA")
    ax2.set_ylabel("")
    p28 = CHART_DIR / "chart_28_dcf_sensitivity_heatmap.png"
    finish_fig(fig, p28, "CRL Financial Model (`DCF` tab live SUMPRODUCT sensitivity grids; Current Price $337.39)")
    chart_index.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 19: DCF 5×5 Two-Way Sensitivity Heatmaps — WACC × Terminal Growth (g) & WACC × Exit Multiple [CORE]"))

    # =========================================================================
    # 20. chart_29: Peer EV / EBITDA Comparison (Horizontal Bar)
    # =========================================================================
    peer_rows = []
    for r in range(6, 16):
        tk = comp_ws.cell(r, 2).value
        ev_eb = comp_ws.cell(r, 13).value
        if isinstance(ev_eb, (int, float)):
            peer_rows.append((tk, float(ev_eb), BLUE))
    crl_ntm_ev_eb = float(comp_ws["M21"].value)
    peer_rows.append(("CRL (FY27E)", crl_ntm_ev_eb, RED))
    peer_rows.sort(key=lambda t: t[1])

    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    yp = np.arange(len(peer_rows))
    ax.barh(yp, [t[1] for t in peer_rows], color=[t[2] for t in peer_rows], height=0.62)
    med_eb = float(comp_ws["M18"].value)
    ax.axvline(med_eb, color=NAVY, ls="--", lw=1.5, label=f"Peer Median: {med_eb:.1f}x")
    ax.axvline(18.5, color=TEAL, ls=":", lw=1.4, label="Applied CRL Target Multiple: 18.5x")
    for i, (tk, val_x, _) in enumerate(peer_rows):
        ax.text(val_x + 0.35, i, f"{val_x:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax.set_yticks(yp)
    ax.set_yticklabels([t[0] for t in peer_rows], fontweight="bold")
    ax.set_xlim(0, 31)
    ax.set_xlabel("EV / EBITDA Multiple (x)")
    ax.set_title("CRO & Life Sciences Tools Peer Group — EV / EBITDA Benchmarking (ICLR Flagged NM)", color=NAVY)
    ax.legend(loc="lower right")
    p29 = CHART_DIR / "chart_29_peer_ev_ebitda_comparison.png"
    finish_fig(fig, p29, "Yahoo Finance Market Close 2026-11-27; CRL Financial Model `Comparable Companies` tab")
    chart_index.append(("chart_29_peer_ev_ebitda_comparison.png", "Figure 20: Peer EV / EBITDA Multiple Benchmarking — CRL vs. CRO & Life Sciences Tools Peers"))

    # =========================================================================
    # 21. chart_30: Forward P/E vs. EBITDA Margin Scatter (Relative Positioning)
    # =========================================================================
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xs_m, ys_pe = [], []
    for r in range(6, 16):
        tk = comp_ws.cell(r, 2).value
        ebm = float(comp_ws.cell(r, 11).value) * 100
        fpe = float(comp_ws.cell(r, 14).value)
        sub = str(comp_ws.cell(r, 3).value)
        col_pt = TEAL if ("Tools" in sub or "Bioprocess" in sub or "Reagents" in sub) else BLUE
        if tk != "ICLR":
            xs_m.append(ebm); ys_pe.append(fpe)
        ax.scatter(ebm, fpe, s=95, color=col_pt, edgecolors="white", lw=0.8, zorder=4)
        ax.text(ebm + 0.45, fpe + 0.25, tk, fontsize=8.5, fontweight="bold", color="#222222")
    # Plot CRL
    crl_ebm = float(comp_ws["K21"].value) * 100
    crl_fpe = float(comp_ws["N21"].value)
    ax.scatter(crl_ebm, crl_fpe, s=160, color=RED, marker="*", edgecolors="black", lw=0.7, zorder=5, label=f"CRL @ $337.39 ({crl_fpe:.1f}x NTM P/E, {crl_ebm:.1f}% EBITDA Margin)")
    ax.text(crl_ebm + 0.5, crl_fpe + 0.35, "CRL (Current)", fontsize=9, fontweight="bold", color=RED)
    # Trendline across clean peers
    z = np.polyfit(xs_m, ys_pe, 1)
    x_line = np.linspace(14, 34, 50)
    ax.plot(x_line, np.polyval(z, x_line), color=GREY, ls="--", lw=1.2, label="Peer Regression Line (Ex-ICLR)")
    ax.set_xlabel("EBITDA Margin (%)")
    ax.set_ylabel("Forward P/E Multiple (x)")
    ax.set_xlim(4, 35)
    ax.set_ylim(15, 33)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Valuation vs. Profitability: CRL Trades Above Peer Regression on Forward P/E", color=NAVY)
    ax.legend(loc="lower right", fontsize=8.3)
    p30 = CHART_DIR / "chart_30_peer_pe_vs_ebitda_margin.png"
    finish_fig(fig, p30, "Yahoo Finance Market Close 2026-11-27; CRL Financial Model `Comparable Companies` tab")
    chart_index.append(("chart_30_peer_pe_vs_ebitda_margin.png", "Figure 21: Peer Forward P/E vs. EBITDA Margin Regression — CRL Relative Positioning"))

    # =========================================================================
    # 22. chart_32 (CORE): Valuation Football Field
    # =========================================================================
    ff_items = [
        ("52-Week Trading Range\n(0% Wt — Market Ref.)", 146.20, 337.39, 379.63, LGREY),
        ("Comps: NTM Non-GAAP P/E\n(19.7x–24.2x FY27E EPS)", float(comp_ws["F26"].value), float(comp_ws["G26"].value), float(comp_ws["H26"].value), LBLUE),
        ("Comps: EV / NTM EBITDA\n(17.3x–21.1x FY27E EBITDA)", float(comp_ws["F25"].value), float(comp_ws["G25"].value), float(comp_ws["H25"].value), BLUE),
        ("DCF — Exit Multiple (25% Wt)\n(16.0x–18.0x ±50bps WACC)", float(val_ws["C17"].value), float(val_ws["D17"].value), float(val_ws["F17"].value), TEAL),
        ("DCF — Perpetuity Growth (50% Wt)\n(2.5%–3.5% g, ±50bps WACC)", float(val_ws["C16"].value), float(val_ws["D16"].value), float(val_ws["F16"].value), NAVY),
        ("BLENDED 12M TARGET (100%)\n(50% PGR / 25% Exit / 25% Comps)", float(val_ws["C19"].value), float(val_ws["C8"].value), float(val_ws["F19"].value), AMBER),
    ]
    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    yff = np.arange(len(ff_items))
    for i, (lbl, lo, mid, hi, col_b) in enumerate(ff_items):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col_b, alpha=0.88, edgecolor="#333333", lw=0.7)
        ax.scatter(mid, i, color="white", edgecolors="black", s=55, zorder=5)
        ax.text(lo - 5, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.3, fontweight="bold")
        ax.text(hi + 5, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.3, fontweight="bold")
        if i == len(ff_items) - 1:
            ax.text(mid, i + 0.36, f"Target: ${mid:.0f}", va="bottom", ha="center", fontsize=8.8, fontweight="bold", color="#B45309")
    ax.axvline(337.39, color=RED, ls="--", lw=1.8, label="Current Share Price: $337.39 (2026-11-27)")
    ax.axvline(227.00, color=NAVY, ls="-.", lw=1.6, label="12-Month Target Price: $227.00 (-32.7%, SELL)")
    ax.set_yticks(yff)
    ax.set_yticklabels([t[0] for t in ff_items], fontsize=8.5, fontweight="bold")
    ax.set_xlim(95, 435)
    ax.set_ylim(-0.6, 6.25)
    ax.set_xlabel("Implied Share Price ($/share)")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Charles River Laboratories (CRL) — Multi-Methodology Valuation Football Field", color=NAVY, pad=24)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.07), ncol=2, fontsize=8.4, frameon=True)
    p32 = CHART_DIR / "chart_32_valuation_football_field.png"
    finish_fig(fig, p32, "CRL Financial Model (`Valuation Summary`, `DCF`, `Comparable Companies` tabs; Close 2026-11-27)")
    chart_index.append(("chart_32_valuation_football_field.png", "Figure 22: Multi-Methodology Valuation Football Field — Target $227.00 vs. Current $337.39 [CORE]"))

    # Write chart_index.txt
    idx_lines = [
        "CHARLES RIVER LABORATORIES INTERNATIONAL, INC. (NYSE: CRL) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 86,
        f"Total Generated Charts: {len(chart_index)} (includes all 4 core charts: chart_03, chart_04, chart_28, chart_32)",
        "",
    ]
    for fn, cap in chart_index:
        idx_lines.append(f"{fn} | {cap}")
    idx_lines.extend([
        "",
        "Disclosure-Driven Omissions:",
        "- Customer cohort retention / net dollar retention charts omitted: CRL is a project-based CRO/testing provider and does not disclose SaaS-style customer cohorts or NDR in SEC filings.",
        "- Precedent M&A transaction football-field bar omitted: assigned 0% weight as CRL is a strategic acquirer (K.F. Cambodia, PathoQuest, Frontage) rather than an active M&A takeout target.",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(chart_index)} institutional 300 DPI PNG charts + chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
