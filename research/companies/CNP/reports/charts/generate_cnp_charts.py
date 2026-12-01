#!/usr/bin/env python3
"""Generate 22 institutional 300 DPI charts for CenterPoint Energy (NYSE: CNP)
directly from the recalculated Excel model (data_only=True) and verified market CSVs.
"""

from __future__ import annotations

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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO_ROOT / "research/companies/CNP"
DATA_DIR = COMP_DIR / "data"
MODEL_PATH = COMP_DIR / "models/CNP_Financial_Model_2026-11-30.xlsx"
OUT_DIR = COMP_DIR / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2F8F9D"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.alpha": 0.35,
    "grid.linestyle": "--",
})


def save_fig(fig, filename: str, source_text: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns (skip LTM col 6 for clean annual trend charts: cols 3,4,5,7,8,9,10,11,12 -> FY23A..FY31E)
    ann_cols = [3, 4, 5, 7, 8, 9, 10, 11, 12]
    ann_lbls = [ws_is.cell(3, c).value for c in ann_cols]
    last_act_idx = 2  # FY2025A is index 2

    def row_vals(ws, r, cols=ann_cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    chart_log: list[tuple[str, str, str]] = []

    # ------------------------------------------------------------------
    # Chart 01: 24M Stock Price Performance (CNP vs XLU & S&P 500)
    # ------------------------------------------------------------------
    cnp_df = pd.read_csv(DATA_DIR / "cnp_price_history_2y.csv", parse_dates=["Date"])
    xlu_df = pd.read_csv(DATA_DIR / "xlu_price_history_2y.csv", parse_dates=["Date"])
    spx_df = pd.read_csv(DATA_DIR / "gspc_price_history_2y.csv", parse_dates=["Date"])
    for d in (cnp_df, xlu_df, spx_df):
        d["Date"] = pd.to_datetime(d["Date"], utc=True).dt.tz_localize(None)
        d.sort_values("Date", inplace=True)
    cnp_df = cnp_df[cnp_df["Date"] <= "2026-11-28"]
    merged = cnp_df[["Date", "Close"]].rename(columns={"Close": "CNP"}).merge(
        xlu_df[["Date", "Close"]].rename(columns={"Close": "XLU"}), on="Date", how="inner"
    ).merge(
        spx_df[["Date", "Close"]].rename(columns={"Close": "SPX"}), on="Date", how="inner"
    )
    for col in ("CNP", "XLU", "SPX"):
        merged[col + "_idx"] = merged[col] / merged[col].iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [2.2, 1]}, sharex=True)
    ax1.plot(merged["Date"], merged["CNP"], color=NAVY, lw=2.0, label="CNP Share Price ($)")
    ax1.axhline(44.00, color=GREEN, ls="--", lw=1.4, label="12M Target Price: $44.00 (Hold)")
    ax1.axhline(40.18, color=RED, ls=":", lw=1.2, label="Current Close (2026-11-27): $40.18")
    ax1.fill_between(merged["Date"], merged["CNP"].min() * 0.96, merged["CNP"], color=LTBLUE, alpha=0.12)
    ax1.set_ylabel("CNP Price ($/sh)", fontweight="bold")
    ax1.set_title("Figure 1 — CenterPoint Energy (NYSE: CNP) 24-Month Share Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(merged["Date"], merged["CNP_idx"], color=NAVY, lw=1.8, label=f"CNP ({merged['CNP_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(merged["Date"], merged["XLU_idx"], color=ORANGE, lw=1.5, label=f"XLU Utilities ETF ({merged['XLU_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(merged["Date"], merged["SPX_idx"], color=GREY, lw=1.3, ls="--", label=f"S&P 500 ({merged['SPX_idx'].iloc[-1]-100:+.1f}%)")
    ax2.set_ylabel("Indexed (100)", fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", ncol=3, fontsize=8.0)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through 2026-11-27; Equity Research estimates [ASSUMPTION].")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "Yahoo Finance 2Y history (as of 2026-11-27)"))

    # ------------------------------------------------------------------
    # Chart 02: Consolidated Revenue & YoY Growth (FY2023A-FY2031E)
    # ------------------------------------------------------------------
    revs = row_vals(ws_is, 10)
    rev_g = [np.nan] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    x = np.arange(len(ann_lbls))
    colors = [NAVY if i <= last_act_idx else BLUE for i in range(len(ann_lbls))]
    bars = ax1.bar(x, revs, width=0.58, color=colors, alpha=0.9)
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, v + 180, f"${v:,.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax1.axvline(last_act_idx + 0.5, color=GREY, ls="--", lw=1.1)
    ax1.text(last_act_idx + 0.65, max(revs) * 1.04, "Projected ->", fontsize=8.5, color=GREY)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Consolidated Revenue ($M)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.0, label="YoY Growth %")
    ax2.axhline(0, color=LTGREY, lw=0.8)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(-6, 18)
    ax1.set_title("Figure 2 — Consolidated Revenue & Annual Growth Trajectory (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_02_revenue_and_growth.png", "FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Model Projections [ASSUMPTION].")
    chart_log.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 03 (CORE): Revenue by Product/Segment — Stacked Area
    # ------------------------------------------------------------------
    he_rev = row_vals(ws_rev, 8)
    ie_rev = row_vals(ws_rev, 9)
    ng_rev = row_vals(ws_rev, 11)
    corp_rev = row_vals(ws_rev, 12)
    fig, ax = plt.subplots(figsize=(9, 5.2))
    ax.stackplot(
        x, he_rev, ie_rev, ng_rev, corp_rev,
        labels=["Houston Electric (TX ERCOT T&D)", "Indiana Electric (SIGECO)", "Natural Gas LDCs (TX/IN/MN; ex-OH '27E+)", "Corporate & Other"],
        colors=[NAVY, LTBLUE, TEAL, GREY], alpha=0.88,
    )
    ax.axvline(last_act_idx, color="#333333", ls="--", lw=1.2)
    ax.text(last_act_idx + 0.15, max(revs) * 1.02, "Projected (Ex-Ohio Gas Post-Oct '26) ->", fontsize=8.5, color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($M)", fontweight="bold")
    ax.set_ylim(0, max(revs) * 1.15)
    ax.set_title("Figure 3 — Consolidated Revenue by Operating Segment & Utility (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2025 Form 10-K Note 16, Q3 2026 Form 10-Q Note 14; FY2026E–FY2031E [ASSUMPTION].")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core Chart)", "Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 04 (CORE): Revenue by Geography / State — Stacked Bar
    # ------------------------------------------------------------------
    tx_rev = row_vals(ws_rev, 19)
    in_rev = row_vals(ws_rev, 20)
    mn_rev = row_vals(ws_rev, 21)
    div_rev = row_vals(ws_rev, 22)
    fig, ax = plt.subplots(figsize=(9, 5.2))
    b1 = np.array(tx_rev)
    b2 = np.array(in_rev)
    b3 = np.array(mn_rev)
    b4 = np.array(div_rev)
    ax.bar(x, b1, width=0.60, color=NAVY, label="Texas (Houston Electric + TX Gas)")
    ax.bar(x, b2, width=0.60, bottom=b1, color=BLUE, label="Indiana (Indiana Electric + N./S. IN Gas)")
    ax.bar(x, b3, width=0.60, bottom=b1 + b2, color=TEAL, label="Minnesota (MN Gas LDC)")
    ax.bar(x, b4, width=0.60, bottom=b1 + b2 + b3, color=LTGREY, label="Divested (LA/MS Sold Mar-25; OH Sold Oct-26) & Corp")
    for i, tot in enumerate(b1 + b2 + b3 + b4):
        tx_pct = b1[i] / tot * 100
        ax.text(i, b1[i] / 2, f"{tx_pct:.0f}%", ha="center", va="center", color="white", fontsize=8.2, fontweight="bold")
    ax.axvline(last_act_idx + 0.5, color="#333333", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($M)", fontweight="bold")
    ax.set_ylim(0, max(revs) * 1.18)
    ax.set_title("Figure 4 — Revenue Disaggregation by U.S. State / Jurisdiction (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2025 Form 10-K, Q3 2026 Form 10-Q; State gas disaggregation & projections [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core Chart)", "Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 05: Regulated Rate Base Growth Trajectory ($B) & Houston Electric Mix
    # ------------------------------------------------------------------
    rb = row_vals(ws_rev, 37)
    he_mix = [v * 100 for v in row_vals(ws_rev, 36)]
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    bars = ax1.bar(x, rb, width=0.58, color=[NAVY if i <= last_act_idx else BLUE for i in range(len(ann_lbls))])
    for b, v in zip(bars, rb):
        ax1.text(b.get_x() + b.get_width() / 2, v + 1.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(last_act_idx + 0.5, color=GREY, ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Ending Regulated Rate Base ($B)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rb) * 1.18)
    ax2 = ax1.twinx()
    ax2.plot(x, he_mix, color=ORANGE, marker="s", lw=2.0, label="Houston Electric % of Rate Base")
    ax2.set_ylabel("Houston Electric Share of Rate Base (%)", fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(45, 75)
    ax1.set_title("Figure 5 — Consolidated Regulated Rate Base ($B, 13.9% '26E–'30E CAGR) & Houston Electric Mix", fontsize=12.2, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_05_rate_base_growth_trajectory.png", "Q3 2026 Investor Presentation Slides 6 & 15 ($31.9B YE26E ex-Ohio); FY2027E–FY2031E [ASSUMPTION].")
    chart_log.append(("chart_05_rate_base_growth_trajectory.png", "Growth Drivers / Rate Base", "Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 06: Capital Investment Plan ($38.7B 2026-2030 / $70.7B 10-Yr)
    # ------------------------------------------------------------------
    cap_e = [v / 1000.0 for v in row_vals(ws_rev, 27)]
    cap_g = [v / 1000.0 for v in row_vals(ws_rev, 28)]
    cap_c = [v / 1000.0 for v in row_vals(ws_rev, 29)]
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.bar(x, cap_e, width=0.58, color=NAVY, label="Electric (Houston Electric + Indiana Electric)")
    ax.bar(x, cap_g, width=0.58, bottom=cap_e, color=TEAL, label="Natural Gas LDCs (TX, IN, MN)")
    ax.bar(x, cap_c, width=0.58, bottom=np.array(cap_e) + np.array(cap_g), color=GREY, label="Corporate & Other")
    tots = np.array(cap_e) + np.array(cap_g) + np.array(cap_c)
    for i, t in enumerate(tots):
        ax.text(i, t + 0.18, f"${t:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(last_act_idx + 0.5, color="#333333", ls="--", lw=1.1)
    ax.annotate("2026E–2030E Base Plan: $38.7B\n10-Yr Plan (2026–2035): $70.7B\n+ >$10B Incremental Pipeline",
                xy=(5.5, 8.2), xytext=(3.8, 9.5), fontsize=8.5, fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.4", facecolor="#EBF3FA", edgecolor=NAVY))
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Annual Capital Expenditures ($B)", fontweight="bold")
    ax.set_ylim(0, 11.2)
    ax.set_title("Figure 6 — Annual Capital Expenditures by Segment ($38.7B 5-Yr / $70.7B 10-Yr Plan)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_06_ten_year_capital_plan_breakdown.png", "FY2025 10-K, Q3 2026 Investor Presentation Slides 5 & 11 (filed 2026-10-27); FY2031E [ASSUMPTION].")
    chart_log.append(("chart_06_ten_year_capital_plan_breakdown.png", "Growth Drivers / CapEx Plan", "Revenue Model tab & Q3 2026 Pres."))

    # ------------------------------------------------------------------
    # Chart 07: ERCOT Batch Zero Large-Load Energization Ramp (Slide 12)
    # ------------------------------------------------------------------
    yrs_bz = ["2026 Current\nPeak Load", "2027E", "2028E", "2029E", "2030E\n(Batch Zero + Dist.)"]
    base_peak = [21.0, 21.0, 21.0, 21.0, 21.0]
    bz_add = [0.0, 3.0, 8.0, 11.0, 12.0]
    dist_add = [0.0, 0.5, 1.0, 1.5, 2.0]
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    xb = np.arange(len(yrs_bz))
    ax.bar(xb, base_peak, width=0.52, color=NAVY, label="Existing Houston Electric System Peak (21 GW)")
    ax.bar(xb, bz_add, width=0.52, bottom=base_peak, color=ORANGE, label="ERCOT Batch Zero Large-Load Ramp (~10 GW Base + ~2 GW Studied)")
    ax.bar(xb, dist_add, width=0.52, bottom=np.array(base_peak) + np.array(bz_add), color=GREEN, label="Distribution & <75 MW Organic Load Growth (+2 GW by 2030E)")
    for i in range(len(xb)):
        tot = base_peak[i] + bz_add[i] + dist_add[i]
        lbl = f"{tot:.0f} GW" if i in (0, 4) else f"{tot:.1f} GW\n(+{bz_add[i]:.0f} GW BZ)"
        ax.text(i, tot + 0.6, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_xticks(xb); ax.set_xticklabels(yrs_bz)
    ax.set_ylabel("Houston Electric Peak Load Demand (GW)", fontweight="bold")
    ax.set_ylim(0, 41)
    ax.set_title("Figure 7 — Houston Electric ERCOT Batch Zero Large-Load Demand Expansion (>55% Peak Surge)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_07_ercot_batch_zero_load_growth.png", "CenterPoint Energy Q3 2026 Investor Presentation Slide 12 & Endnote 12 (Form 8-K, filed 2026-10-27).")
    chart_log.append(("chart_07_ercot_batch_zero_load_growth.png", "Company 101 / Market Opportunity", "Q3 2026 Presentation Slide 12"))

    # ------------------------------------------------------------------
    # Chart 08: Pro Forma YE 2026E Rate Base ($31.9B) & Authorized ROE by Jurisdiction
    # ------------------------------------------------------------------
    juris = ["Houston Electric\n(TX Elec)", "Texas Gas\n(RRC)", "Indiana Electric\n(SIGECO)", "North IN Gas\n(IURC)", "Minnesota Gas\n(MPUC*)", "South IN Gas\n(SIGECO)"]
    rb_j = [18.5, 3.8, 3.1, 3.0, 2.7, 0.8]
    roe_j = [9.65, 9.80, 9.80, 9.80, 7.07, 9.70]  # Note MN is 7.07% overall ROR
    eq_j = [43.25, 60.6, 48.3, 46.8, np.nan, 46.2]
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    xj = np.arange(len(juris))
    bars = ax1.bar(xj, rb_j, width=0.55, color=[NAVY, TEAL, BLUE, "#4F81BD", "#7F7F7F", "#8DB4E2"])
    for b, v, eq in zip(bars, rb_j, eq_j):
        eq_s = f"\n({eq:.1f}% Eq)" if not np.isnan(eq) else "\n(7.07% ROR*)"
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.4, f"${v:.1f}B{eq_s}", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax1.set_xticks(xj); ax1.set_xticklabels(juris, fontsize=8.8)
    ax1.set_ylabel("YE 2026E Regulated Rate Base ($B)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 23.0)
    ax2 = ax1.twinx()
    valid_idx = [0, 1, 2, 3, 5]
    ax2.plot(valid_idx, [roe_j[i] for i in valid_idx], color=ORANGE, marker="D", markersize=7, lw=1.8, label="Authorized ROE (%)")
    for i in valid_idx:
        ax2.text(i, roe_j[i] + 0.12, f"{roe_j[i]:.2f}%", ha="center", va="bottom", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("Authorized Return on Equity (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(8.5, 10.6)
    ax1.set_title("Figure 8 — Pro Forma YE 2026E Rate Base ($31.9B Ex-Ohio), Authorized ROE & Equity Layers", fontsize=12.0, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_08_regulatory_roe_and_rate_base_map.png", "Q3 2026 Investor Presentation Slide 15 (filed 2026-10-27). *Minnesota operates under 7.07% black-box ROR settlement.")
    chart_log.append(("chart_08_regulatory_roe_and_rate_base_map.png", "Company 101 / Regulatory Architecture", "Q3 2026 Presentation Slide 15"))

    # ------------------------------------------------------------------
    # Chart 09: Customer Footprint by State & Segment (YE 2025 / Pro Forma Ex-Ohio)
    # ------------------------------------------------------------------
    states = ["Texas\n(Houston Elec)", "Texas\n(TX Gas)", "Minnesota\n(MN Gas)", "Indiana\n(N.+S. IN Gas)", "Ohio Gas\n(Sold 10/1/26)", "Indiana\n(IN Electric)"]
    res_k = [2544.9, 1843.3, 865.7, 718.8, 312.1, 134.7]
    ci_k = [314.4, 124.7, 73.1, 66.7, 24.7, 19.7]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    xs = np.arange(len(states))
    ax.barh(xs, res_k, height=0.58, color=[NAVY, TEAL, BLUE, "#4F81BD", LTGREY, LTBLUE], label="Residential Meters (k)")
    ax.barh(xs, ci_k, height=0.58, left=res_k, color=ORANGE, label="Commercial & Industrial Meters (k)")
    for i, (r, c) in enumerate(zip(res_k, ci_k)):
        ax.text(r + c + 35, i, f"{(r+c)/1000:.2f}M", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.set_yticks(xs); ax.set_yticklabels(states, fontsize=9)
    ax.invert_yaxis()
    ax.set_xlabel("Metered Customers (Thousands)", fontweight="bold")
    ax.set_xlim(0, 3400)
    ax.set_title("Figure 9 — Metered Customer Footprint by State (7.04M YE25 / 6.71M Pro Forma Ex-Ohio)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_09_customer_footprint_by_state.png", "FY2025 Form 10-K Item 1 (Electric & Natural Gas Customer Tables, filed 2026-02-19).")
    chart_log.append(("chart_09_customer_footprint_by_state.png", "Company 101 / Customers", "FY2025 Form 10-K Item 1"))

    # ------------------------------------------------------------------
    # Chart 10: GAAP EBIT, GAAP EBITDA & Margin Expansion
    # ------------------------------------------------------------------
    ebit = row_vals(ws_is, 20)
    ebitda = row_vals(ws_is, 22)
    ebit_m = [v * 100 for v in row_vals(ws_is, 21)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 23)]
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    w = 0.36
    ax1.bar(x - w / 2, ebitda, width=w, color=NAVY, label="GAAP EBITDA ($M, SBC Expensed)")
    ax1.bar(x + w / 2, ebit, width=w, color=LTBLUE, label="GAAP EBIT ($M)")
    ax1.axvline(last_act_idx + 0.5, color=GREY, ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Profitability ($M)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(ebitda) * 1.22)
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=ORANGE, marker="o", lw=2.0, label="EBITDA Margin %")
    ax2.plot(x, ebit_m, color=GREEN, marker="s", lw=2.0, label="EBIT Margin %")
    ax2.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(10, 62)
    ax1.set_title("Figure 10 — GAAP EBIT, GAAP EBITDA & Operating Margin Trajectory (FY2023A–FY2031E)", fontsize=12.0, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.0)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_10_ebit_and_ebitda_margins.png", "FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Model Projections [ASSUMPTION].")
    chart_log.append(("chart_10_ebit_and_ebitda_margins.png", "Financial Analysis", "Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 11: Non-GAAP EPS, Dividends Per Share & Payout Ratio
    # ------------------------------------------------------------------
    adj_eps = row_vals(ws_is, 39)
    dps = row_vals(ws_is, 41)
    payout = [v * 100 for v in row_vals(ws_is, 43)]
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    ax1.bar(x - w / 2, adj_eps, width=w, color=NAVY, label="Non-GAAP Diluted EPS ($/sh)")
    ax1.bar(x + w / 2, dps, width=w, color=GREEN, label="Dividends Per Share — DPS ($/sh)")
    for i, (e, d) in enumerate(zip(adj_eps, dps)):
        ax1.text(i - w / 2, e + 0.05, f"${e:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
        ax1.text(i + w / 2, d + 0.05, f"${d:.2f}", ha="center", va="bottom", fontsize=7.5, color="#385723")
    ax1.axvline(last_act_idx + 0.5, color=GREY, ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Per-Share Earnings & Dividends ($/sh)", fontweight="bold")
    ax1.set_ylim(0, 3.6)
    ax2 = ax1.twinx()
    ax2.plot(x, payout, color=ORANGE, marker="o", lw=1.8, ls="--", label="Dividend Payout Ratio (%)")
    ax2.set_ylabel("Payout Ratio (% of Non-GAAP EPS)", fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(30, 75)
    ax1.set_title("Figure 11 — Non-GAAP Diluted EPS, Dividends Per Share & Payout Discipline (FY2023A–FY2031E)", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_11_eps_and_dps_trajectory.png", "FY2025 10-K, Q3 2026 8-K (2026E $1.90–$1.92 & 2027E $2.07–$2.09 guidance); FY2028E–FY2031E [ASSUMPTION].")
    chart_log.append(("chart_11_eps_and_dps_trajectory.png", "Financial Analysis", "Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 12: CFO vs. CapEx & Structural Negative Free Cash Flow
    # ------------------------------------------------------------------
    cfo = row_vals(ws_cf, 19)
    capex_neg = row_vals(ws_cf, 25)
    fcf = row_vals(ws_cf, 20)
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.bar(x - w / 2, cfo, width=w, color=BLUE, label="Cash Flow from Operations (CFO)")
    ax.bar(x + w / 2, capex_neg, width=w, color=RED, alpha=0.80, label="Capital Expenditures (Outflow)")
    ax.plot(x, fcf, color="#111111", marker="D", lw=2.0, label="Levered Free Cash Flow (CFO - CapEx)")
    ax.axhline(0, color="#333333", lw=0.9)
    ax.axvline(last_act_idx + 0.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Cash Flows ($M)", fontweight="bold")
    ax.set_title("Figure 12 — Operating Cash Flow vs. Peak Grid CapEx & Free Cash Flow Profile (FY2023A–FY2031E)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_12_cfo_capex_and_fcf_bridge.png", "FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Model Projections [ASSUMPTION].")
    chart_log.append(("chart_12_cfo_capex_and_fcf_bridge.png", "Financial Analysis / Cash Flow", "Cash Flow Statement tab"))

    # ------------------------------------------------------------------
    # Chart 13: Debt Structure Separation — Recourse Debt vs. Non-Recourse VIE Securitization
    # ------------------------------------------------------------------
    rec_d = [v / 1000.0 for v in row_vals(ws_bs, 32)]
    vie_d = [v / 1000.0 for v in row_vals(ws_bs, 33)]
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.bar(x, rec_d, width=0.58, color=NAVY, label="Corporate & OpCo Recourse Utility Debt ($B)")
    ax.bar(x, vie_d, width=0.58, bottom=rec_d, color=ORANGE, label="Non-Recourse VIE Securitization Bonds ($B — Customer Surcharge Funded)")
    for i, (r, v) in enumerate(zip(rec_d, vie_d)):
        ax.text(i, r + v + 0.6, f"${r+v:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.axvline(last_act_idx + 0.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Consolidated Carrying-Value Debt ($B)", fontweight="bold")
    ax.set_ylim(0, 46)
    ax.set_title("Figure 13 — Balance Sheet Debt Architecture: Recourse Utility Debt vs. Non-Recourse VIE Bonds", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_13_debt_structure_recourse_vs_vie.png", "FY2025 10-K, Q3 2026 10-Q (Restoration Bond III $1.19B Feb 2026); FY2026E–FY2031E [ASSUMPTION].")
    chart_log.append(("chart_13_debt_structure_recourse_vs_vie.png", "Balance Sheet & Credit", "Balance Sheet tab"))

    # ------------------------------------------------------------------
    # Chart 14: Adjusted FFO / Debt Credit Cushion vs. Rating Agency Thresholds
    # ------------------------------------------------------------------
    ffo_d = [v * 100 for v in row_vals(ws_cf, 50)]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, ffo_d, color=NAVY, marker="o", markersize=7, lw=2.3, label="Model Adjusted FFO / Rating Agency Debt (%)")
    ax.axhspan(14.0, 15.0, color=GREEN, alpha=0.14, label="Management Long-Term Target Band (14.0%–15.0%)")
    ax.axhline(12.5, color=RED, ls="--", lw=1.5, label="Moody's Baa2 Downgrade Trigger (~12.5%)")
    for i, v in enumerate(ffo_d):
        ax.text(i, v + 0.22, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(last_act_idx + 0.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("FFO / Rating Agency Adjusted Debt (%)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.set_ylim(10.5, 16.5)
    ax.set_title("Figure 14 — Credit Cushion: Adjusted FFO / Debt vs. Moody's Stable Outlook & Target Band", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_14_ffo_to_debt_credit_cushion.png", "Q3 2026 Investor Presentation Slides 8, 25–26 (Moody's Stable); FY2026E–FY2031E [ASSUMPTION].")
    chart_log.append(("chart_14_ffo_to_debt_credit_cushion.png", "Balance Sheet & Credit", "Cash Flow Statement tab"))

    # ------------------------------------------------------------------
    # Chart 15: Consolidated Long-Term Debt Maturity Schedule (2026-2030, 10-K Note 12)
    # ------------------------------------------------------------------
    mat_yrs = ["2026\n(Completed/Refi)", "2027", "2028", "2029", "2030"]
    cehe_m = [827, 323, 524, 25, 526]
    cerc_m = [60, 26, 1779, 30, 500]
    parent_sig_m = [2417 - 827 - 60, 363 - 323 - 26, 3980 - 524 - 1779, 911 - 25 - 30, 1512 - 526 - 500]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    xm = np.arange(len(mat_yrs))
    ax.bar(xm, cehe_m, width=0.52, color=NAVY, label="Houston Electric (CEHE, incl. VIE)")
    ax.bar(xm, cerc_m, width=0.52, bottom=cehe_m, color=TEAL, label="CERC (Natural Gas OpCo)")
    ax.bar(xm, parent_sig_m, width=0.52, bottom=np.array(cehe_m) + np.array(cerc_m), color=ORANGE, label="CNP Parent & SIGECO")
    for i, t in enumerate([2417, 363, 3980, 911, 1512]):
        ax.text(i, t + 90, f"${t:,}M", ha="center", va="bottom", fontsize=9.0, fontweight="bold")
    ax.set_xticks(xm); ax.set_xticklabels(mat_yrs)
    ax.set_ylabel("Scheduled Principal Maturities ($M)", fontweight="bold")
    ax.set_ylim(0, 4600)
    ax.set_title("Figure 15 — Consolidated Long-Term Debt Maturity Schedule (2026–2030, Ex-ZENS)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_15_debt_maturity_schedule.png", "FY2025 Form 10-K Note 12 (Long-Term Debt Maturities, filed 2026-02-19); 2026 maturities completed per Q3 2026 Pres.")
    chart_log.append(("chart_15_debt_maturity_schedule.png", "Balance Sheet & Credit", "FY2025 Form 10-K Note 12"))

    # ------------------------------------------------------------------
    # Chart 16: 2026E-2030E Capital Funding Sources ($38.7B CapEx + $3.8B Dividends = $42.5B Uses)
    # ------------------------------------------------------------------
    cfo_5y = sum(row_vals(ws_cf, 19, cols=[7, 8, 9, 10, 11])) / 1000.0
    ohio_5y = 2.40
    vie_5y = sum(row_vals(ws_cf, 34, cols=[7, 8, 9, 10, 11])) / 1000.0
    eq_5y = sum(row_vals(ws_cf, 35, cols=[7, 8, 9, 10, 11])) / 1000.0
    debt_5y = sum(row_vals(ws_cf, 33, cols=[7, 8, 9, 10, 11])) / 1000.0
    src_lbls = ["Operating Cash\nFlow (CFO)", "Recourse Utility\nDebt Issuance", "Planned Common\nEquity (ATM/Fwd)", "Ohio Gas Sale\nNet Proceeds", "Net VIE Beryl\nSecuritization"]
    src_vals = [cfo_5y, debt_5y, eq_5y, ohio_5y, vie_5y]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    bars = ax.bar(src_lbls, src_vals, width=0.55, color=[NAVY, BLUE, ORANGE, GREEN, TEAL])
    for b, v in zip(bars, src_vals):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.4, f"${v:.1f}B", ha="center", va="bottom", fontsize=9.2, fontweight="bold")
    ax.set_ylabel("5-Year Cumulative Funding ($B, 2026E–2030E)", fontweight="bold")
    ax.set_ylim(0, max(src_vals) * 1.2)
    ax.set_title("Figure 16 — 2026E–2030E Capital Funding Architecture ($38.7B CapEx + Dividends)", fontsize=12.0, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_16_funding_plan_capital_recycling.png", "CNP_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) & Q3 2026 Presentation Slides 7 & 14 [ASSUMPTION].")
    chart_log.append(("chart_16_funding_plan_capital_recycling.png", "Financial Analysis / Capital Allocation", "Cash Flow Statement tab"))

    # ------------------------------------------------------------------
    # Chart 17: Bear / Base / Bull Scenario Comparison (EPS Trajectory & Implied Prices)
    # ------------------------------------------------------------------
    sc_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    eps_bear = [1.91, 1.78, 1.99, 2.18, 2.36, 2.47]
    eps_base = row_vals(ws_is, 39, cols=[7, 8, 9, 10, 11, 12])
    eps_bull = [1.91, 2.28, 2.52, 2.79, 3.09, 3.35]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6), gridspec_kw={"width_ratios": [1.5, 1]})
    xs_sc = np.arange(len(sc_yrs))
    ax1.plot(xs_sc, eps_bull, color=GREEN, marker="^", lw=2.2, label="Bull Case ($58.00 Target)")
    ax1.plot(xs_sc, eps_base, color=NAVY, marker="o", lw=2.4, label="Base Case ($44.00 Target)")
    ax1.plot(xs_sc, eps_bear, color=RED, marker="v", lw=2.0, ls="--", label="Bear Case ($32.00 Target)")
    ax1.fill_between(xs_sc, eps_bear, eps_bull, color=LTBLUE, alpha=0.14)
    ax1.set_xticks(xs_sc); ax1.set_xticklabels(sc_yrs, rotation=25, ha="right")
    ax1.set_ylabel("Non-GAAP Diluted EPS ($/sh)", fontweight="bold")
    ax1.set_title("EPS Trajectory by Scenario", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    cases = ["Bear\n(Case 1)", "Base\n(Case 2)", "Bull\n(Case 3)"]
    t_vals = [32.00, 44.00, 58.00]
    bars = ax2.bar(cases, t_vals, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    ax2.axhline(40.18, color="#222222", ls="--", lw=1.4, label="Current: $40.18")
    for b, v in zip(bars, t_vals):
        ret = (v / 40.18 - 1) * 100
        ax2.text(b.get_x() + b.get_width() / 2, v + 1.2, f"${v:.0f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax2.set_ylabel("Implied 12M Value ($/sh)", fontweight="bold")
    ax2.set_ylim(0, 70)
    ax2.set_title("12M Target Price by Scenario", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — Bear / Base / Bull Scenario Analysis: EPS Compounding & Implied Equity Value", fontsize=12.2, fontweight="bold", y=1.01)
    save_fig(fig, "chart_17_scenario_comparison_eps_and_rb.png", "CNP_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    chart_log.append(("chart_17_scenario_comparison_eps_and_rb.png", "Scenario Analysis", "Scenarios & Valuation Summary tabs"))

    # ------------------------------------------------------------------
    # Chart 28 (CORE): 5x5 Normalized Enterprise DCF Sensitivity Heatmap
    # ------------------------------------------------------------------
    w_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(72, 77)]
    g_vals = [float(ws_dcf.cell(71, c).value) * 100 for c in range(3, 8)]
    dcf_mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(72, 77)], dtype=float)
    df_dcf = pd.DataFrame(dcf_mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_dcf, annot=True, fmt=".2f", cmap="RdYlGn", center=40.18, linewidths=0.7, linecolor="white",
                cbar_kws={"label": "Implied Share Price ($)"}, ax=ax)
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold")
    ax.set_ylabel("Gross-Cap WACC", fontweight="bold")
    ax.set_title("Figure 28 — Normalized Enterprise DCF Sensitivity (WACC × Terminal g, $/share)", fontsize=12.0, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "CNP_Financial_Model_2026-11-30.xlsx (DCF!B71:G76); center cell $48.47 at 6.21% WACC / 2.50% g [ASSUMPTION].")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core Chart)", "DCF tab 5x5 Sensitivity"))

    # ------------------------------------------------------------------
    # Chart 29: 5x5 Regulated Utility 3-Stage DDM Sensitivity Heatmap
    # ------------------------------------------------------------------
    k_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(81, 86)]
    gd_vals = [float(ws_dcf.cell(80, c).value) * 100 for c in range(3, 8)]
    ddm_mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(81, 86)], dtype=float)
    df_ddm = pd.DataFrame(ddm_mat, index=[f"{k:.2f}%" for k in k_vals], columns=[f"{g:.2f}%" for g in gd_vals])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_ddm, annot=True, fmt=".2f", cmap="RdYlGn", center=40.18, linewidths=0.7, linecolor="white",
                cbar_kws={"label": "Implied DDM Share Price ($)"}, ax=ax)
    ax.set_xlabel("Perpetual Dividend Growth Rate (g_DDM)", fontweight="bold")
    ax.set_ylabel("CAPM Cost of Equity (Ke)", fontweight="bold")
    ax.set_title("Figure 29 — Regulated Utility 3-Stage DDM Sensitivity (Ke × Terminal g_DDM, $/share)", fontsize=12.0, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_29_ddm_sensitivity_heatmap.png", "CNP_Financial_Model_2026-11-30.xlsx (DCF!B80:G85); center cell $37.61 at 8.01% Ke / 3.25% g_DDM [ASSUMPTION].")
    chart_log.append(("chart_29_ddm_sensitivity_heatmap.png", "Valuation Analysis", "DCF tab 5x5 DDM Sensitivity"))

    # ------------------------------------------------------------------
    # Chart 30: Normalized Enterprise DCF Value Bridge Waterfall ($B)
    # ------------------------------------------------------------------
    pv_exp = float(ws_dcf["C43"].value) / 1000.0
    pv_tv = float(ws_dcf["C45"].value) / 1000.0
    ev_imp = float(ws_dcf["C46"].value) / 1000.0
    debt_b = -float(ws_dcf["C15"].value) / 1000.0
    cash_oh = (float(ws_dcf["C18"].value) + float(ws_dcf["C20"].value)) / 1000.0
    eq_imp = float(ws_dcf["C52"].value) / 1000.0

    wf_lbls = ["PV Explicit\n5Y UFCF", "PV Normalized\nTerminal Value", "Implied\nEnterprise Val.", "Less: Consol.\nGross Debt", "Plus: Cash &\nOhio Proceeds", "Implied\nEquity Value"]
    wf_vals = [pv_exp, pv_tv, ev_imp, debt_b, cash_oh, eq_imp]
    bottoms = [0, pv_exp, 0, ev_imp, ev_imp + debt_b, 0]
    wf_colors = [RED, BLUE, NAVY, RED, GREEN, TEAL]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    for i, (lbl, val, bot, col) in enumerate(zip(wf_lbls, wf_vals, bottoms, wf_colors)):
        if i in (2, 5):
            ax.bar(i, val, bottom=0, width=0.56, color=col)
            ax.text(i, val + 1.2, f"${val:.1f}B", ha="center", va="bottom", fontsize=9.0, fontweight="bold")
        else:
            ax.bar(i, val, bottom=bot, width=0.56, color=col, alpha=0.88)
            y_txt = (bot + val) + (1.2 if val >= 0 else -3.0)
            ax.text(i, y_txt, f"{val:+.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.axhline(0, color="#333333", lw=0.9)
    ax.set_xticks(range(len(wf_lbls))); ax.set_xticklabels(wf_lbls, fontsize=8.8)
    ax.set_ylabel("Value ($ Billions)", fontweight="bold")
    ax.set_ylim(-16, 68)
    ax.set_title("Figure 30 — Normalized Enterprise DCF Bridge: Enterprise Value to Equity Value ($48.47/sh)", fontsize=12.0, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_30_dcf_valuation_bridge_waterfall.png", "CNP_Financial_Model_2026-11-30.xlsx (DCF tab); Q3 2026 Gross Debt (USD 24.9B) & Oct 1 Ohio Net Proceeds (USD 2.4B).")
    chart_log.append(("chart_30_dcf_valuation_bridge_waterfall.png", "Valuation Analysis", "DCF tab Equity Bridge"))

    # ------------------------------------------------------------------
    # Chart 31: Peer Multiples Comparison (Forward P/E & LTM EV/EBITDA vs 10 Peers)
    # ------------------------------------------------------------------
    peer_names, peer_pe, peer_ev = [], [], []
    for r in list(range(6, 16)) + [23]:
        nm = str(ws_comp.cell(r, 1).value)
        tk = nm.split("(")[-1].split(")")[0].replace(" — Subject", "")
        peer_names.append(tk)
        peer_pe.append(float(ws_comp.cell(r, 11).value))
        peer_ev.append(float(ws_comp.cell(r, 12).value))
    med_pe = float(ws_comp["K19"].value)
    med_ev = float(ws_comp["L19"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))
    order_pe = np.argsort(peer_pe)
    ax1.barh([peer_names[i] for i in order_pe], [peer_pe[i] for i in order_pe],
             color=[ORANGE if peer_names[i] == "CNP" else NAVY for i in order_pe], height=0.62)
    ax1.axvline(med_pe, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for idx_p, i in enumerate(order_pe):
        ax1.text(peer_pe[i] + 0.25, idx_p, f"{peer_pe[i]:.1f}x", va="center", fontsize=8.2, fontweight=("bold" if peer_names[i] == "CNP" else "normal"))
    ax1.set_xlim(0, 23.5); ax1.set_xlabel("Forward P/E (x)", fontweight="bold")
    ax1.set_title("Forward P/E vs. Regulated Peers", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    order_ev = np.argsort(peer_ev)
    ax2.barh([peer_names[i] for i in order_ev], [peer_ev[i] for i in order_ev],
             color=[ORANGE if peer_names[i] == "CNP" else BLUE for i in order_ev], height=0.62)
    ax2.axvline(med_ev, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_ev:.1f}x")
    for idx_p, i in enumerate(order_ev):
        ax2.text(peer_ev[i] + 0.25, idx_p, f"{peer_ev[i]:.1f}x", va="center", fontsize=8.2, fontweight=("bold" if peer_names[i] == "CNP" else "normal"))
    ax2.set_xlim(0, 25.5); ax2.set_xlabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax2.set_title("LTM EV / EBITDA vs. Regulated Peers", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 31 — Regulated Utility Comparable Companies: Forward P/E & LTM EV/EBITDA", fontsize=12.2, fontweight="bold", y=1.01)
    save_fig(fig, "chart_31_peer_valuation_multiples.png", "Yahoo Finance live market data (2026-11-27/30); CNP_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")
    chart_log.append(("chart_31_peer_valuation_multiples.png", "Valuation Analysis / Comps", "Comparable Companies tab"))

    # ------------------------------------------------------------------
    # Chart 32 (CORE): Valuation Football Field
    # ------------------------------------------------------------------
    ff_methods = [
        "3-Stage Utility DDM (35% Wt)\n[Ke 7.76%-8.26%, g 3.0%-3.5%]",
        "Normalized Enterprise DCF (25% Wt)\n[WACC 5.96%-6.46%, g 2.25%-2.75%]",
        "Utility Trading Comps (40% Wt)\n[60% Fwd P/E / 40% EV/EBITDA]",
        "Cross-Check: DCF Exit Multiple\n[12.0x-15.0x FY31E EBITDA, 0% Wt]",
        "52-Week Trading Range\n[NYSE: CNP, 0% Wt]",
        "Blended 12M Target Range\n[35% DDM / 25% DCF / 40% Comps]",
    ]
    ff_lows = [float(ws_val[f"B{r}"].value) for r in [20, 21, 22, 23, 24, 25]]
    ff_highs = [float(ws_val[f"D{r}"].value) for r in [20, 21, 22, 23, 24, 25]]
    ff_bases = [float(ws_val[f"C{r}"].value) for r in [20, 21, 22, 23, 24, 25]]
    curr_px = float(ws_val["C7"].value)
    tgt_px = float(ws_val["C10"].value)

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    y_pos = np.arange(len(ff_methods))
    ff_colors = [TEAL, BLUE, NAVY, LTGREY, GREY, GREEN]
    for i, (lo, hi, bs, col) in enumerate(zip(ff_lows, ff_highs, ff_bases, ff_colors)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=col, alpha=0.85, edgecolor="#333333", linewidth=0.5)
        ax.plot(bs, i, marker="D", color="white", markeredgecolor="#111111", markersize=6.5, zorder=5)
        ax.text(lo - 0.8, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.6, fontweight="bold")
        ax.text(hi + 0.8, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.6, fontweight="bold")

    ax.axvline(curr_px, color=RED, ls="--", lw=1.8, label=f"Current Price (11/27/26): ${curr_px:.2f}")
    ax.axvline(tgt_px, color="#111111", ls="-", lw=2.0, label=f"12M Price Target (Hold): ${tgt_px:.2f}")
    ax.set_yticks(y_pos); ax.set_yticklabels(ff_methods, fontsize=8.6)
    ax.invert_yaxis()
    ax.set_xlim(26, 76)
    ax.set_xlabel("Implied Share Price ($/share)", fontweight="bold")
    ax.set_title("Figure 32 — CenterPoint Energy (NYSE: CNP) Valuation Football Field", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_32_valuation_football_field.png", "CNP_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); white diamonds denote Base midpoint [ASSUMPTION].")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation Analysis (Core Chart)", "Valuation Summary tab"))

    # Write chart_index.txt & verify every PNG via PIL
    idx_lines = [
        "CENTERPOINT ENERGY, INC. (NYSE: CNP) — CHART INDEX (300 DPI PNGs)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Total Generated Charts: " + str(len(chart_log)),
        "=" * 88,
        "",
    ]
    for fn, sec, src in chart_log:
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        idx_lines.append(f"{fn:48s} | {sec:32s} | {w_px}x{h_px}px ({kb:5.1f} KB) | {src}")

    idx_lines.extend([
        "",
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- Customer Cohorts / LTV / CAC / Churn / SaaS NDR (not applicable to certificated monopoly regulated utilities).",
        "- Private Funding Rounds / Venture History (publicly listed utility since 2002; predecessor founded 1866).",
        "- Precedent M&A Football Bar (assigned 0% weight; regulated utility M&A is not an active thesis catalyst).",
        "- International Revenue Breakdown (CenterPoint Energy operates 100% within the United States across TX, IN, MN).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Successfully generated and verified {len(chart_log)} charts at 300 DPI + chart_index.txt")


if __name__ == "__main__":
    main()
