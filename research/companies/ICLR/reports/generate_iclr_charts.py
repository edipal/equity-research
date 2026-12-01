#!/usr/bin/env python3
"""
Generate 22 institutional-grade 300 DPI PNG charts + chart_index.txt for ICON plc (NASDAQ: ICLR).
Reads cached values directly from research/companies/ICLR/models/ICLR_Financial_Model_2026-11-30.xlsx
and verified market CSVs in research/companies/ICLR/data/.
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
DATA_DIR = REPO_ROOT / "research/companies/ICLR/data"
MODEL_PATH = REPO_ROOT / "research/companies/ICLR/models/ICLR_Financial_Model_2026-11-30.xlsx"
OUT_DIR = REPO_ROOT / "research/companies/ICLR/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2F8F9D"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GRAY = "#7F7F7F"
DK_GRAY = "#404040"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.alpha": 0.35,
    "grid.linestyle": "--",
})


def save_fig(fig, filename: str, source: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.04, 1, 0.98))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def style_ax(ax) -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    cols = ["B", "C", "D", "E", "F", "G", "H", "I", "J"]
    yr_all = ["FY23A", "FY24A", "FY25A", "LTM Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    # Annual-only indices (exclude LTM Q3 26A stub index 3 when plotting clean annual series)
    ann_idx = [0, 1, 2, 4, 5, 6, 7, 8]
    ann_cols = [cols[i] for i in ann_idx]
    ann_lbls = [yr_all[i] for i in ann_idx]

    def row_vals(ws, row, col_list):
        return [float(ws[f"{c}{row}"].value or 0.0) for c in col_list]

    catalog: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: 24M Stock Price Performance vs. S&P 500 & XLV
    # -------------------------------------------------------------------------
    iclr_df = pd.read_csv(DATA_DIR / "iclr_price_history.csv", parse_dates=["Date"]).set_index("Date")
    spx_df = pd.read_csv(DATA_DIR / "spx_price_history.csv", parse_dates=["Date"]).set_index("Date")
    xlv_df = pd.read_csv(DATA_DIR / "xlv_price_history.csv", parse_dates=["Date"]).set_index("Date")
    # Strip timezone & anchor through 2026-11-27
    for df in (iclr_df, spx_df, xlv_df):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    iclr_s = iclr_df.loc[: "2026-11-27", "Close"]
    spx_s = spx_df.loc[iclr_s.index.min() : "2026-11-27", "Close"]
    xlv_s = xlv_df.loc[iclr_s.index.min() : "2026-11-27", "Close"]
    # Rebase to 100
    iclr_idx = iclr_s / iclr_s.iloc[0] * 100
    spx_idx = spx_s / spx_s.iloc[0] * 100
    xlv_idx = xlv_s / xlv_s.iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3.2, 1.0]}, sharex=True)
    ax1.plot(iclr_s.index, iclr_s.values, color=NAVY, lw=2.0, label="ICLR Price ($)")
    ax1.axhline(201.87, color=BLUE, ls=":", lw=1.0, alpha=0.8)
    ax1.axhline(227.00, color=GREEN, ls="--", lw=1.3, label="12M Target: $227.00 (Hold)")
    # Annotate key 2026 events
    min_dt = iclr_s.idxmin()
    min_px = iclr_s.min()
    ax1.annotate(f"Probe Close Trough\n(${min_px:.2f}; Intraday $66.57)", xy=(min_dt, min_px), xytext=(min_dt - pd.Timedelta(days=195), min_px + 12),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.1), fontsize=8.2, fontweight="bold", color=RED)
    ax1.annotate("Nov 27, 2026\nClose: $201.87", xy=(iclr_s.index[-1], 201.87), xytext=(iclr_s.index[-1] - pd.Timedelta(days=165), 130),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.1), fontsize=8.4, fontweight="bold", color=NAVY)
    ax1.set_ylim(65, 242)
    ax1.set_ylabel("Share Price (USD)", fontweight="bold")
    ax1.set_title("Figure 1 — ICON plc (ICLR) 24-Month Share Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax1)

    ax2.plot(iclr_idx.index, iclr_idx.values, color=NAVY, lw=1.6, label="ICLR (Indexed=100)")
    ax2.plot(spx_idx.index, spx_idx.values, color=GRAY, lw=1.3, ls="--", label="S&P 500")
    ax2.plot(xlv_idx.index, xlv_idx.values, color=TEAL, lw=1.3, ls="-.", label="XLV Healthcare")
    ax2.set_ylabel("Indexed (100)", fontsize=9, fontweight="bold")
    ax2.legend(loc="lower left", ncol=3, frameon=False, fontsize=8)
    style_ax(ax2)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily close through Nov 27, 2026; Equity Research Model.")
    catalog.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "24M ICLR Share Price & Relative Performance vs. S&P 500 & XLV", "yfinance (Nov 27, 2026)"))

    # -------------------------------------------------------------------------
    # CHART 02: Revenue Trajectory & YoY Growth (FY2021A-FY2030E)
    # -------------------------------------------------------------------------
    rev_yr = ["FY21A*", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_vals = [5480.8, 7741.4] + row_vals(ws_is, 5, ann_cols)
    rev_gr = [None] + [(rev_vals[i] / rev_vals[i - 1] - 1) * 100 for i in range(1, len(rev_vals))]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(rev_yr))
    bar_cols = [NAVY if i < 5 else LT_BLUE for i in range(len(rev_yr))]
    bars = ax1.bar(x, rev_vals, width=0.58, color=bar_cols, alpha=0.92, label="Consolidated Revenue ($M)")
    ax1.axvline(4.5, color=DK_GRAY, ls="--", lw=1.1)
    ax1.text(4.65, max(rev_vals) * 1.04, "Projected [ASSUMPTION] →", fontsize=8.5, color=DK_GRAY, fontweight="bold")
    for b in bars:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 180, f"${b.get_height():,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DK_GRAY)
    ax1.set_ylim(0, max(rev_vals) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(rev_yr, fontsize=9)
    ax1.set_ylabel("Revenue ($M)", fontweight="bold")
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x[2:], rev_gr[2:], color=ORANGE, marker="o", lw=2.0, markersize=5, label="YoY Growth % (ex-FY22 PRA jump)")
    ax2.axhline(0, color=GRAY, lw=0.8, ls=":")
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(-5, 14)
    ax2.spines["top"].set_visible(False)
    for xi, gv in zip(x[2:], rev_gr[2:]):
        ax2.text(xi, gv + 0.65, f"{gv:+.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax1.set_title("Figure 2 — Consolidated Revenue Trajectory ($M) & YoY Growth (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_02_revenue_trajectory_growth.png", "SEC XBRL (FY21-22), FY2025 Form 20-F Restated (FY23-25), Model Base Case (FY26E-30E). *PRA merger closed Jul 1, 2021.")
    catalog.append(("chart_02_revenue_trajectory_growth.png", "Financial Analysis", "Consolidated Revenue Trajectory ($M) & YoY Growth (FY21A–FY30E)", "20-F & Model"))

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Customer Concentration Tier (Stacked Area)
    # -------------------------------------------------------------------------
    tiers = {
        "Clients 1–5 (Top-5 Large Pharma)": row_vals(ws_rev, 19, ann_cols),
        "Clients 6–10 (Large Pharma)": row_vals(ws_rev, 20, ann_cols),
        "Clients 11–25 (Mid/Large Biopharma)": row_vals(ws_rev, 21, ann_cols),
        "Other Clients (Biotech & Emerging)": row_vals(ws_rev, 22, ann_cols),
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    x = np.arange(len(ann_lbls))
    ax.stackplot(x, *tiers.values(), labels=list(tiers.keys()), colors=[NAVY, BLUE, TEAL, LT_BLUE], alpha=0.88)
    ax.axvline(2.5, color=DK_GRAY, ls="--", lw=1.2)
    ax.text(2.6, 10800, "Projected [ASSUMPTION] →", fontsize=8.5, fontweight="bold", color=DK_GRAY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, 12000)
    ax.set_ylabel("Revenue ($M)", fontweight="bold")
    ax.set_title("Figure 3 — Revenue Disaggregation by Customer Concentration Tier (Note 3, FY23A–FY30E)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "ICON FY2025 Form 20-F Note 3 (Restated) & Model Revenue Model Tab. Single reportable segment; Note 3 customer tiers are primary disaggregation.")
    catalog.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis", "Revenue by Customer Concentration Tier (Stacked Area, FY23A–FY30E)", "20-F Note 3 & Model"))

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    geos = {
        "Ireland (Global Entrepreneur Hub)": row_vals(ws_rev, 34, ann_cols),
        "United States": row_vals(ws_rev, 35, ann_cols),
        "Rest of Europe": row_vals(ws_rev, 36, ann_cols),
        "Rest of World": row_vals(ws_rev, 37, ann_cols),
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    x = np.arange(len(ann_lbls))
    bottom = np.zeros(len(ann_lbls))
    pal = [NAVY, BLUE, TEAL, ORANGE]
    for idx, (gname, vals) in enumerate(geos.items()):
        arr = np.array(vals)
        ax.bar(x, arr, width=0.58, bottom=bottom, label=gname, color=pal[idx], alpha=0.9)
        bottom += arr
    ax.axvline(2.5, color=DK_GRAY, ls="--", lw=1.2)
    ax.text(2.6, 11000, "Projected [ASSUMPTION] →", fontsize=8.5, fontweight="bold", color=DK_GRAY)
    for xi, tot in zip(x, bottom):
        ax.text(xi, tot + 180, f"${tot:,.0f}", ha="center", fontsize=8, fontweight="bold", color=DK_GRAY)
    ax.set_ylim(0, 12200)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls)
    ax.set_ylabel("Revenue ($M)", fontweight="bold")
    ax.set_title("Figure 4 — Revenue by Geography (Note 22 Transfer-Pricing Basis, FY23A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "ICON FY2025 Form 20-F Note 22 & Q3 2026 6-K Note 15 (OECD transfer-pricing basis) & Model Revenue Model Tab.")
    catalog.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis", "Revenue by Geography (Stacked Bar, FY23A–FY30E)", "20-F Note 22 & Model"))

    # -------------------------------------------------------------------------
    # CHART 05: Quarterly CRO Commercial Inflection (Q4 25 – Q3 26)
    # -------------------------------------------------------------------------
    q_lbls = ["Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026"]
    gross_w = [3233, 3263, 3681, 3789]
    cancels = [-365, -383, -562, -639]
    net_w = [2868, 2880, 3120, 3150]
    btb = [1.36, 1.42, 1.51, 1.56]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(q_lbls))
    ax1.bar(x - 0.18, gross_w, width=0.34, color=LT_BLUE, label="Gross Business Wins ($M)")
    ax1.bar(x + 0.18, net_w, width=0.34, color=NAVY, label="Net Business Wins ($M)")
    ax1.bar(x - 0.18, cancels, width=0.34, color=RED, alpha=0.78, label="Cancellations ($M)")
    ax1.axhline(0, color=DK_GRAY, lw=0.8)
    for xi, nw in zip(x, net_w):
        ax1.text(xi + 0.18, nw + 80, f"${nw:,}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(-950, 4600)
    ax1.set_xticks(x)
    ax1.set_xticklabels(q_lbls, fontweight="bold")
    ax1.set_ylabel("Awards / Cancellations ($M)", fontweight="bold")
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, btb, color=ORANGE, marker="D", lw=2.3, markersize=6.5, label="Net Book-to-Bill (x)")
    ax2.set_ylim(0.8, 1.85)
    ax2.set_ylabel("Net Book-to-Bill Ratio (x)", fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    for xi, b in zip(x, btb):
        ax2.text(xi, b + 0.055, f"{b:.2f}x", ha="center", fontsize=9, fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 5 — Quarterly CRO Bookings Inflection: Gross Wins, Cancellations & Book-to-Bill", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", ncol=2, frameon=True, facecolor="white", fontsize=8.2)
    save_fig(fig, "chart_05_cro_backlog_book_to_bill.png", "ICON plc Q4 2025, Q1 2026, Q2 2026 & Q3 2026 Earnings Releases (Form 6-K, under Oct 1, 2025 backlog policy).")
    catalog.append(("chart_05_cro_backlog_book_to_bill.png", "Commercial KPIs", "Quarterly Gross Wins, Cancellations & Net Book-to-Bill (Q4 25–Q3 26)", "Q4 25–Q3 26 6-Ks"))

    # -------------------------------------------------------------------------
    # CHART 06: Closing Backlog & Signed ASC 606 RPO Trajectory (FY25A–FY30E)
    # -------------------------------------------------------------------------
    bk_cols = ["D", "E", "F", "G", "H", "I", "J"]
    bk_lbls = ["FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bk_vals = [v / 1000.0 for v in row_vals(ws_rev, 14, bk_cols)]
    rpo_vals = [v / 1000.0 for v in row_vals(ws_rev, 16, bk_cols)]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(bk_lbls))
    ax.bar(x - 0.19, bk_vals, width=0.36, color=NAVY, label="Closing Backlog ($B)")
    ax.bar(x + 0.19, rpo_vals, width=0.36, color=TEAL, label="Signed ASC 606 RPO ($B)")
    ax.axvline(1.5, color=DK_GRAY, ls="--", lw=1.1)
    for xi, (bv, rv) in enumerate(zip(bk_vals, rpo_vals)):
        ax.text(xi - 0.19, bv + 0.5, f"${bv:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(xi + 0.19, rv + 0.5, f"${rv:.1f}B", ha="center", fontsize=8, color=TEAL)
    ax.set_ylim(0, max(bk_vals) * 1.18)
    ax.set_xticks(x)
    ax.set_xticklabels(bk_lbls)
    ax.set_ylabel("Contracted Backlog / RPO ($ Billions)", fontweight="bold")
    ax.set_title("Figure 6 — Closing Backlog & Signed ASC 606 RPO Trajectory (FY2025A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    style_ax(ax)
    save_fig(fig, "chart_06_backlog_rpo_forecast.png", "ICON FY2025 20-F Note 4, Q3 2026 6-K Note 4 & Model Revenue Model Tab [ASSUMPTION for FY26E–FY30E].")
    catalog.append(("chart_06_backlog_rpo_forecast.png", "Commercial KPIs", "Closing Backlog & Signed ASC 606 RPO Trajectory ($B)", "20-F, Q3 26 6-K & Model"))

    # -------------------------------------------------------------------------
    # CHART 07: Core Direct Service Fees vs. Reimbursable Pass-Through Decomposition
    # -------------------------------------------------------------------------
    df_fees = row_vals(ws_rev, 48, ann_cols)
    pt_rev = row_vals(ws_rev, 47, ann_cols)
    pt_pct = [v * 100 for v in row_vals(ws_rev, 46, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(ann_lbls))
    ax1.bar(x, df_fees, width=0.56, color=NAVY, label="Est. Core Direct Service Fees ($M) [ASSUMPTION]")
    ax1.bar(x, pt_rev, width=0.56, bottom=df_fees, color=PALE_BLUE, label="Est. Reimbursable Pass-Throughs ($M) [ASSUMPTION]")
    ax1.axvline(2.5, color=DK_GRAY, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls)
    ax1.set_ylabel("Revenue ($M)", fontweight="bold")
    ax1.set_ylim(0, 12200)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, pt_pct, color=RED, marker="s", lw=2.0, label="Pass-Through Share (% of Rev)")
    ax2.set_ylim(20, 40)
    ax2.set_ylabel("Pass-Through Share (%)", fontweight="bold", color=RED)
    ax2.spines["top"].set_visible(False)
    for xi, pp in zip(x, pt_pct):
        ax2.text(xi, pp + 0.7, f"{pp:.1f}%", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax1.set_title("Figure 7 — Analytical Mix: Direct Service Fees vs. Pass-Through Costs [ASSUMPTION]", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    save_fig(fig, "chart_07_direct_fee_vs_passthrough.png", "Analytical decomposition calibrated to 20-F Note 4 investigator accruals & Q1-Q3 2026 management commentary [ASSUMPTION].")
    catalog.append(("chart_07_direct_fee_vs_passthrough.png", "Business Model", "Direct Service Fees vs. Reimbursable Pass-Through Revenue Mix [ASSUMPTION]", "20-F Note 4 & Model"))

    # -------------------------------------------------------------------------
    # CHART 08: ICON Strategic Evolution Timeline (1990–2026)
    # -------------------------------------------------------------------------
    events = [
        (1990, "Founded in Dublin\n(Climax & Lambe)"),
        (1998, "NASDAQ IPO\n(ICLR)"),
        (2017, "Accellacare Site\nNetwork Launch"),
        (2021, "$12B PRA Health\nSciences Merger"),
        (2023, "BioTel ($68M) &\nOncacare Acquired"),
        (2024, "KCR ($93M) &\nIG Credit Rating"),
        (2025, "Barry Balfe CEO;\nOct Backlog Reset"),
        (2026, "Restatement Cleared;\nSymphony Exit;\n$2.15B IG Refi"),
    ]
    fig, ax = plt.subplots(figsize=(9.4, 4.2))
    pos = np.arange(len(events))
    ax.hlines(0, -0.4, len(events) - 0.6, color=NAVY, lw=3.0)
    for i, (yr, desc) in enumerate(events):
        y_off = 1.0 if i % 2 == 0 else -1.0
        ax.plot([i, i], [0, y_off * 0.65], color=BLUE, lw=1.4)
        ax.scatter(i, 0, s=110, color=ORANGE if yr >= 2025 else NAVY, zorder=5)
        ax.text(i, y_off * 0.72, f"{yr}\n{desc}", ha="center", va="bottom" if y_off > 0 else "top",
                fontsize=8.2, fontweight="bold" if yr in (2021, 2026) else "normal",
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#F2F6FA" if yr < 2025 else "#FFF2CC", edgecolor=BLUE, lw=0.8))
    ax.set_ylim(-1.95, 1.95)
    ax.set_xlim(-0.7, len(events) - 0.3)
    ax.axis("off")
    ax.set_title("Figure 8 — ICON plc Corporate Evolution & 2025–2026 Strategic Reset Milestones", fontsize=12, fontweight="bold", pad=10)
    save_fig(fig, "chart_08_company_scale_milestones.png", "ICON plc FY2025 Form 20-F (Item 4 & Note 6) and 2026 Form 6-K filings.")
    catalog.append(("chart_08_company_scale_milestones.png", "Company 101", "Corporate Evolution & Strategic Milestones Timeline (1990–2026)", "20-F & 2026 6-Ks"))

    # -------------------------------------------------------------------------
    # CHART 09: Customer Concentration Mix Shift & Top-Client De-Risking
    # -------------------------------------------------------------------------
    mix_lbls = ["Clients 1–5\n(Top-5 Pharma)", "Clients 6–10\n(Large Pharma)", "Clients 11–25\n(Mid/Large)", "Other Clients\n(Biotech/Device)"]
    m23 = [ws_rev[f"B{28+i}"].value * 100 for i in range(4)]
    m25 = [ws_rev[f"D{28+i}"].value * 100 for i in range(4)]
    m30 = [ws_rev[f"J{28+i}"].value * 100 for i in range(4)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(4)
    w = 0.25
    ax.bar(x - w, m23, w, color=GRAY, label="FY2023A")
    ax.bar(x, m25, w, color=NAVY, label="FY2025A")
    ax.bar(x + w, m30, w, color=LT_BLUE, label="FY2030E [ASSUMPTION]")
    for xi in x:
        ax.text(xi - w, m23[xi] + 0.6, f"{m23[xi]:.1f}%", ha="center", fontsize=8)
        ax.text(xi, m25[xi] + 0.6, f"{m25[xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(xi + w, m30[xi] + 0.6, f"{m30[xi]:.1f}%", ha="center", fontsize=8, color=BLUE)
    ax.set_xticks(x)
    ax.set_xticklabels(mix_lbls, fontsize=9.5)
    ax.set_ylim(0, 46)
    ax.set_ylabel("% of Consolidated Revenue", fontweight="bold")
    ax.set_title("Figure 9 — Customer Mix Evolution & Top-Client De-Risking (Top Client: 8.7% → 7.0%)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    style_ax(ax)
    save_fig(fig, "chart_09_customer_tier_mix_shift.png", "ICON FY2025 Form 20-F Note 3 (Restated) & Model Revenue Model Tab.")
    catalog.append(("chart_09_customer_tier_mix_shift.png", "Customers & GTM", "Customer Concentration Tier Mix Shift (FY23A vs. FY25A vs. FY30E)", "20-F Note 3 & Model"))

    # -------------------------------------------------------------------------
    # CHART 10: Direct Contribution ($M) & Margin (%) Recovery
    # -------------------------------------------------------------------------
    dc_m = row_vals(ws_is, 7, ann_cols)
    dc_pct = [v * 100 for v in row_vals(ws_is, 8, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(ann_lbls))
    ax1.bar(x, dc_m, width=0.55, color=[NAVY if i < 3 else LT_BLUE for i in range(len(ann_lbls))], label="Direct Contribution ($M, excl. D&A)")
    ax1.axvline(2.5, color=DK_GRAY, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls)
    ax1.set_ylabel("Direct Contribution ($M)", fontweight="bold")
    ax1.set_ylim(0, 3600)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, dc_pct, color=ORANGE, marker="o", lw=2.2, label="Direct Contribution Margin (%)")
    ax2.set_ylim(20, 33)
    ax2.set_ylabel("Margin (%)", fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    for xi, mp in zip(x, dc_pct):
        ax2.text(xi, mp + 0.5, f"{mp:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 10 — Direct Contribution ($M) & Margin Recovery Post-Pass-Through Trough", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_10_direct_contribution_margin.png", "ICON FY2025 Form 20-F (Restated) & Model Income Statement Tab [ASSUMPTION for FY26E–FY30E].")
    catalog.append(("chart_10_direct_contribution_margin.png", "Financial Analysis", "Direct Contribution ($M) & Margin Recovery (FY23A–FY30E)", "20-F & Model"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP EBITDA vs. Adjusted EBITDA & Margin Trajectory
    # -------------------------------------------------------------------------
    gaap_eb = row_vals(ws_is, 34, ann_cols)
    adj_eb = row_vals(ws_is, 39, ann_cols)
    adj_m = [v * 100 for v in row_vals(ws_is, 40, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(ann_lbls))
    ax1.bar(x - 0.19, gaap_eb, width=0.36, color=LT_BLUE, label="GAAP EBITDA ($M; SBC Expensed)")
    ax1.bar(x + 0.19, adj_eb, width=0.36, color=NAVY, label="Adjusted EBITDA ($M; Non-GAAP)")
    ax1.axvline(2.5, color=DK_GRAY, ls="--", lw=1.1)
    ax1.annotate("FY25 GAAP hit by\n$465M Symphony imp.", xy=(2 - 0.19, gaap_eb[2]), xytext=(1.1, 450),
                 arrowprops=dict(arrowstyle="->", color=RED), fontsize=8, color=RED, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls)
    ax1.set_ylabel("EBITDA ($M)", fontweight="bold")
    ax1.set_ylim(0, 2600)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, adj_m, color=GREEN, marker="o", lw=2.2, label="Adjusted EBITDA Margin (%)")
    ax2.set_ylim(10, 25)
    ax2.set_ylabel("Adjusted EBITDA Margin (%)", fontweight="bold", color=GREEN)
    ax2.spines["top"].set_visible(False)
    for xi, am in zip(x, adj_m):
        ax2.text(xi, am + 0.55, f"{am:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=GREEN)
    ax1.set_title("Figure 11 — GAAP vs. Adjusted EBITDA ($M) & Margin Inflection (Q1→Q3 26: 15.6%→16.6%)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    save_fig(fig, "chart_11_ebitda_margin_inflection.png", "ICON FY2025 20-F, Q4 2025 & Q3 2026 6-K Non-GAAP Reconciliations & Model Income Statement Tab.")
    catalog.append(("chart_11_ebitda_margin_inflection.png", "Financial Analysis", "GAAP vs. Adjusted EBITDA & Margin Trajectory (FY23A–FY30E)", "20-F, 6-Ks & Model"))

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Levered Free Cash Flow
    # -------------------------------------------------------------------------
    cfo = row_vals(ws_cf, 15, ann_cols)
    capex = [abs(v) for v in row_vals(ws_cf, 16, ann_cols)]
    fcf = row_vals(ws_cf, 19, ann_cols)
    fcf_m = [v * 100 for v in row_vals(ws_cf, 20, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(ann_lbls))
    ax1.bar(x - 0.19, cfo, width=0.36, color=LT_BLUE, label="Cash from Operations ($M)")
    ax1.bar(x + 0.19, fcf, width=0.36, color=NAVY, label="Levered Free Cash Flow ($M)")
    ax1.axvline(2.5, color=DK_GRAY, ls="--", lw=1.1)
    for xi, fv in zip(x, fcf):
        ax1.text(xi + 0.19, fv + 30, f"${fv:,.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls)
    ax1.set_ylabel("Cash Flow ($M)", fontweight="bold")
    ax1.set_ylim(0, 2100)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="D", lw=2.0, label="FCF Margin (% of Revenue)")
    ax2.set_ylim(6, 20)
    ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    for xi, fm in zip(x, fcf_m):
        ax2.text(xi, fm + 0.45, f"{fm:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 12 — Operating Cash Flow, Levered Free Cash Flow & FCF Margin (FY23A–FY30E)", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_12_fcf_conversion_bridge.png", "ICON FY2025 Form 20-F & Model Cash Flow Statement Tab [ASSUMPTION for FY26E–FY30E].")
    catalog.append(("chart_12_fcf_conversion_bridge.png", "Cash Flow Analysis", "Operating Cash Flow, Levered FCF & FCF Margin (FY23A–FY30E)", "20-F & Model"))

    # -------------------------------------------------------------------------
    # CHART 13: GAAP vs. Adjusted Diluted EPS & PPA Amortization Step-Down
    # -------------------------------------------------------------------------
    gaap_eps = row_vals(ws_is, 31, ann_cols)
    adj_eps = row_vals(ws_is, 42, ann_cols)
    amort = row_vals(ws_is, 11, ann_cols)
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(ann_lbls))
    ax1.plot(x, adj_eps, color=NAVY, marker="o", lw=2.4, label="Adjusted Diluted EPS ($)")
    ax1.plot(x, gaap_eps, color=TEAL, marker="s", lw=2.2, ls="--", label="GAAP Diluted EPS ($)")
    ax1.axvline(2.5, color=DK_GRAY, ls="--", lw=1.1)
    for xi, (ae, ge) in enumerate(zip(adj_eps, gaap_eps)):
        ax1.text(xi, ae + 0.65, f"${ae:.2f}", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax1.text(xi, ge - 1.3, f"${ge:.2f}", ha="center", fontsize=8.0, color=TEAL)
    ax1.set_ylim(0, 26)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls)
    ax1.set_ylabel("Diluted EPS (USD)", fontweight="bold")
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.bar(x, amort, width=0.45, color=PALE_BLUE, alpha=0.55, label="PPA Intangible Amortization ($M)")
    ax2.set_ylim(0, 900)
    ax2.set_ylabel("PPA Amortization ($M)", fontweight="bold", color=BLUE)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 13 — GAAP vs. Adjusted Diluted EPS Convergence & PRA PPA Amortization Roll-Off", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    save_fig(fig, "chart_13_gaap_vs_adj_eps_bridge.png", "ICON FY2025 Form 20-F Note 11 (Amortization Schedule) & Model Income Statement Tab.")
    catalog.append(("chart_13_gaap_vs_adj_eps_bridge.png", "Financial Analysis", "GAAP vs. Adjusted Diluted EPS & PRA PPA Amortization Step-Down", "20-F Note 11 & Model"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (FY26E–FY30E)
    # -------------------------------------------------------------------------
    sc_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_bear = [8099.3, 8290.6, 8584.7, 8889.7, 9183.3]
    rev_base = [8162.6, 8613.9, 9236.6, 9899.8, 10559.5]
    rev_bull = [8210.1, 8853.1, 9714.7, 10613.9, 11512.4]
    ebm_bear = [15.5, 15.9, 16.5, 16.9, 17.2]
    ebm_base = [16.3, 17.5, 18.7, 19.5, 20.1]
    ebm_bull = [16.8, 18.6, 20.1, 21.0, 21.7]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    x = np.arange(5)
    ax1.plot(x, rev_bull, color=GREEN, marker="^", lw=2.2, label="Bull ($11.5B FY30E)")
    ax1.plot(x, rev_base, color=NAVY, marker="o", lw=2.4, label="Base ($10.6B FY30E)")
    ax1.plot(x, rev_bear, color=RED, marker="v", lw=2.2, label="Bear ($9.2B FY30E)")
    ax1.fill_between(x, rev_bear, rev_bull, color=PALE_BLUE, alpha=0.3)
    ax1.set_xticks(x); ax1.set_xticklabels(sc_yrs)
    ax1.set_ylabel("Revenue ($M)", fontweight="bold")
    ax1.set_title("Revenue Trajectory ($M)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.2)
    style_ax(ax1)

    ax2.plot(x, ebm_bull, color=GREEN, marker="^", lw=2.2, label="Bull (21.7% FY30E)")
    ax2.plot(x, ebm_base, color=NAVY, marker="o", lw=2.4, label="Base (20.1% FY30E)")
    ax2.plot(x, ebm_bear, color=RED, marker="v", lw=2.2, label="Bear (17.2% FY30E)")
    ax2.fill_between(x, ebm_bear, ebm_bull, color=PALE_BLUE, alpha=0.3)
    ax2.set_xticks(x); ax2.set_xticklabels(sc_yrs)
    ax2.set_ylabel("Adjusted EBITDA Margin (%)", fontweight="bold")
    ax2.set_title("Adjusted EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.2)
    style_ax(ax2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating Trajectories [ASSUMPTION]", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_bear_base_bull_scenarios.png", "Model Scenarios Tab (Case=1 Bear, Case=2 Base, Case=3 Bull recalculated via LibreOffice).")
    catalog.append(("chart_14_bear_base_bull_scenarios.png", "Scenario Analysis", "Bear / Base / Bull Revenue & Adjusted EBITDA Margin Scenarios", "Model Scenarios Tab"))

    # -------------------------------------------------------------------------
    # CHART 15: Global Clinical Development TAM / SAM / SOM [ASSUMPTION]
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    cats = ["Global Biopharma\nR&D Spend", "Clinical Dev. TAM\n(Phase I–IV)", "Outsourced CRO\nSAM (~53% Pen.)", "ICON plc\nLTM Revenue (~11%)"]
    vals = [300.0, 142.0, 76.0, 8.23]
    colors = [PALE_BLUE, LT_BLUE, BLUE, NAVY]
    bars = ax.barh(cats[::-1], vals[::-1], color=colors[::-1], height=0.55)
    for b in bars:
        ax.text(b.get_width() + 4, b.get_y() + b.get_height() / 2, f"${b.get_width():,.1f}B", va="center", fontsize=9.5, fontweight="bold", color=DK_GRAY)
    ax.set_xlim(0, 345)
    ax.set_xlabel("Estimated 2026 Market Size ($ Billions) [ASSUMPTION]", fontweight="bold")
    ax.set_title("Figure 15 — Global Biopharma R&D, Clinical CRO TAM/SAM & ICON Share [ASSUMPTION]", fontsize=11.8, fontweight="bold", pad=12)
    style_ax(ax)
    save_fig(fig, "chart_15_cro_tam_sam_som.png", "Industry R&D / CRO outsourcing penetration estimates [ASSUMPTION] and ICON Q3 2026 LTM revenue ($8.23B).")
    catalog.append(("chart_15_cro_tam_sam_som.png", "Market Opportunity", "Global Clinical Development TAM / Outsourced CRO SAM / ICON Share", "Industry Est. & Q3 26 6-K"))

    # -------------------------------------------------------------------------
    # CHART 16: Working Capital Cycle (DSO, Unbilled, Unearned & Net Days)
    # -------------------------------------------------------------------------
    dso = row_vals(ws_bs, 41, ann_cols)
    unb = row_vals(ws_bs, 42, ann_cols)
    une = row_vals(ws_bs, 43, ann_cols)
    netd = row_vals(ws_bs, 44, ann_cols)
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(ann_lbls))
    ax.plot(x, dso, marker="o", color=NAVY, lw=2.0, label="Accounts Receivable (DSO)")
    ax.plot(x, unb, marker="s", color=LT_BLUE, lw=1.8, label="Unbilled Revenue Days")
    ax.plot(x, une, marker="^", color=GREEN, lw=2.0, label="Unearned Revenue Days (Customer Prepay)")
    ax.plot(x, netd, marker="D", color=ORANGE, lw=2.4, ls="--", label="Net Contract Days (DSO + Unbilled − Unearned)")
    ax.axvline(2.5, color=DK_GRAY, ls="--", lw=1.0)
    for xi, nd in zip(x, netd):
        ax.text(xi, nd - 4.2, f"{nd:.1f}d", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls)
    ax.set_ylim(20, 90)
    ax.set_ylabel("Days of Revenue", fontweight="bold")
    ax.set_title("Figure 16 — CRO Working Capital Cycle: AR, Unbilled & Unearned Revenue Days (FY23A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8)
    style_ax(ax)
    save_fig(fig, "chart_16_working_capital_days.png", "ICON FY2025 20-F Note 4, Q3 2026 6-K Note 4 & Model Balance Sheet Tab.")
    catalog.append(("chart_16_working_capital_days.png", "Balance Sheet & WC", "CRO Working Capital Days (DSO, Unbilled, Unearned & Net Days)", "20-F, Q3 26 6-K & Model"))

    # -------------------------------------------------------------------------
    # CHART 17: Post-August 2026 Unsecured Debt Maturity Wall & Net Leverage
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    mat_yrs = ["2026", "2027", "2028", "2029", "2030", "2031", "2034", "2036"]
    mat_amt = [0, 0, 0, 1250, 0, 1000, 500, 650]
    bars = ax1.bar(mat_yrs, mat_amt, color=[NAVY if v > 0 else GRAY for v in mat_amt], width=0.58)
    for b in bars:
        if b.get_height() > 0:
            ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 30, f"${b.get_height():,.0f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.annotate("ZERO maturities\n2026–2028!", xy=(1, 40), xytext=(0.15, 720),
                 arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.4), fontsize=8.8, fontweight="bold", color=GREEN)
    ax1.set_ylim(0, 1500)
    ax1.set_ylabel("Principal Maturing ($M)", fontweight="bold")
    ax1.set_title("Unsecured IG Notes Maturity Wall ($3.4B)", fontsize=10.5, fontweight="bold")
    style_ax(ax1)

    nd_eb = row_vals(ws_bs, 48, ann_cols)
    ax2.bar(np.arange(len(ann_lbls)), nd_eb, color=[NAVY if i < 3 else TEAL for i in range(len(ann_lbls))], width=0.55)
    for xi, lv in enumerate(nd_eb):
        ax2.text(xi, lv + 0.06, f"{lv:.2f}x", ha="center", fontsize=8, fontweight="bold", color=DK_GRAY)
    ax2.set_xticks(np.arange(len(ann_lbls))); ax2.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=8.5)
    ax2.set_ylim(0, 2.6)
    ax2.set_ylabel("Net Debt / Adjusted EBITDA (x)", fontweight="bold")
    ax2.set_title("Net Leverage Trajectory (x)", fontsize=10.5, fontweight="bold")
    style_ax(ax2)
    fig.suptitle("Figure 17 — Fortress Balance Sheet: Post-Aug 2026 Unsecured Maturity Wall & Net Leverage", fontsize=11.8, fontweight="bold", y=1.01)
    save_fig(fig, "chart_17_debt_maturity_wall_post_refi.png", "ICON Q3 2026 Form 6-K Note 10 (Post-August 13, 2026 $2.15B IG Notes Refinancing) & Model Balance Sheet Tab.")
    catalog.append(("chart_17_debt_maturity_wall_post_refi.png", "Balance Sheet & Credit", "Post-Aug 2026 Debt Maturity Wall ($3.4B IG Notes) & Net Leverage", "Q3 26 6-K Note 10 & Model"))

    # -------------------------------------------------------------------------
    # CHART 18: Aggressive Share Repurchases & Diluted Share Count Shrinkage
    # -------------------------------------------------------------------------
    buybacks = [abs(v) for v in row_vals(ws_cf, 24, ann_cols)]
    dil_sh = row_vals(ws_is, 29, ann_cols)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(ann_lbls))
    ax1.bar(x, buybacks, width=0.52, color=NAVY, alpha=0.88, label="Annual Share Repurchases ($M)")
    ax1.axvline(2.5, color=DK_GRAY, ls="--", lw=1.1)
    for xi, bb in enumerate(buybacks):
        if bb > 0:
            ax1.text(xi, bb + 20, f"${bb:,.0f}M", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, 950)
    ax1.set_ylabel("Share Repurchases ($M)", fontweight="bold")
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=ORANGE, marker="o", lw=2.4, label="Weighted-Avg Diluted Shares (M)")
    ax2.set_ylim(60, 88)
    ax2.set_ylabel("Diluted Shares (Millions)", fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    for xi, sh in enumerate(dil_sh):
        ax2.text(xi, sh + 1.0, f"{sh:.1f}M", ha="center", fontsize=8.2, fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 18 — Capital Allocation: Share Repurchases ($M) & Diluted Share Count Shrinkage", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_18_buybacks_share_count_shrinkage.png", "ICON FY2025 20-F, Q3 2026 6-K ($400M Q3 buyback, $750M authorization) & Model Cash Flow / IS Tabs.")
    catalog.append(("chart_18_buybacks_share_count_shrinkage.png", "Capital Allocation", "Annual Share Repurchases ($M) & Diluted Share Count Reduction", "20-F, Q3 26 6-K & Model"))

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5x5 Sensitivity Heatmap (WACC x Terminal g; Float-Safe)
    # -------------------------------------------------------------------------
    g_vals = [float(ws_dcf.cell(58, c).value) * 100 for c in range(3, 8)]
    w_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(59, 64)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(59, 64)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.8, 5.3))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=201.87, linewidths=0.8, linecolor="white",
                cbar_kws={"label": "Implied Share Price ($)"}, ax=ax, annot_kws={"size": 10, "weight": "bold"})
    # Highlight center cell (Base WACC 9.71%, Base g 2.75%)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 28 — DCF Sensitivity Matrix ($/share): WACC × Terminal Growth (g)", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Model DCF Tab (Live SUMPRODUCT 5×5 matrix; Base center $224.69 boxed; color-centered at $201.87 spot).")
    catalog.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis", "DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth g)", "Model DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($M)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C40"].value)
    pv_tv = float(ws_dcf["C42"].value)
    ev = float(ws_dcf["C43"].value)
    debt = -float(ws_dcf["C13"].value)
    cash_inv = float(ws_dcf["C16"].value) + float(ws_dcf["C17"].value)
    eq = float(ws_dcf["C50"].value)

    wf_lbls = ["PV of Explicit\nUFCFs (26–30E)", "PV of Terminal\nValue (75.2%)", "Implied\nEnterprise Value", "Less: Gross\nDebt ($3.4B)", "Plus: Cash &\nEquity Inv.", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev, debt, cash_inv, eq]
    wf_bot = [0, pv_ufcf, 0, ev + debt, ev + debt, 0]
    wf_h = [pv_ufcf, pv_tv, ev, abs(debt), cash_inv, eq]
    wf_col = [BLUE, LT_BLUE, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(wf_lbls))
    ax.bar(x, wf_h, bottom=wf_bot, width=0.55, color=wf_col, alpha=0.9)
    for xi, (v, b, h) in enumerate(zip(wf_vals, wf_bot, wf_h)):
        top_y = b + h + 380
        lbl = f"${v:,.0f}M" if v >= 0 else f"(${abs(v):,.0f}M)"
        ax.text(xi, top_y, lbl, ha="center", fontsize=8.8, fontweight="bold", color=RED if v < 0 else DK_GRAY)
    ax.text(5, eq / 2, "$224.69/sh\n(75.91M sh)", ha="center", va="center", fontsize=9.2, fontweight="bold", color="white")
    ax.set_xticks(x); ax.set_xticklabels(wf_lbls, fontsize=8.8)
    ax.set_ylim(0, ev * 1.18)
    ax.set_ylabel("USD Millions", fontweight="bold")
    ax.set_title("Figure 29 — DCF Enterprise-to-Equity Value Bridge (Base Case Perpetuity Method)", fontsize=12, fontweight="bold", pad=12)
    style_ax(ax)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Model DCF Tab (WACC 9.71%, g 2.75%, Q3 2026 6-K Gross Debt $3,400M, Cash $809M, Equity Inv. $121M).")
    catalog.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF Enterprise-to-Equity Value Bridge Waterfall ($M)", "Model DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 30: Global CRO & Life Science Peer Multiples Comparison
    # -------------------------------------------------------------------------
    p_names, ev_eb_v, pe_v = [], [], []
    for r in list(range(6, 14)) + [21]:
        nm = ws_cmp.cell(r, 1).value.split("(")[1].split(")")[0].split(",")[0].strip()
        p_names.append(nm)
        ev_eb_v.append(float(ws_cmp.cell(r, 12).value))
        pe_v.append(float(ws_cmp.cell(r, 13).value))
    med_eveb = float(ws_cmp.cell(17, 12).value)
    med_pe = float(ws_cmp.cell(17, 13).value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.7))
    x = np.arange(len(p_names))
    c_bars = [ORANGE if nm == "ICLR" else NAVY for nm in p_names]
    ax1.bar(x, ev_eb_v, color=c_bars, width=0.58)
    ax1.axhline(med_eveb, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_eveb:.1f}x")
    for xi, v in enumerate(ev_eb_v):
        ax1.text(xi, v + 0.5, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold", color=ORANGE if p_names[xi] == "ICLR" else DK_GRAY)
    ax1.set_xticks(x); ax1.set_xticklabels(p_names, fontsize=8.5, fontweight="bold")
    ax1.set_ylim(0, 30); ax1.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold")
    ax1.set_title("EV / LTM EBITDA (ICLR: Adj. Basis)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    style_ax(ax1)

    ax2.bar(x, pe_v, color=c_bars, width=0.58)
    ax2.axhline(med_pe, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for xi, v in enumerate(pe_v):
        ax2.text(xi, v + 0.6, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold", color=ORANGE if p_names[xi] == "ICLR" else DK_GRAY)
    ax2.set_xticks(x); ax2.set_xticklabels(p_names, fontsize=8.5, fontweight="bold")
    ax2.set_ylim(0, 35); ax2.set_ylabel("NTM P/E Ratio (x)", fontweight="bold")
    ax2.set_title("NTM P/E Ratio (ICLR: FY27E Adj. EPS)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    style_ax(ax2)
    fig.suptitle("Figure 30 — Global CRO & Life Science Services Peer Valuation Multiples (Nov 27, 2026)", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_30_comps_growth_margin_multiple.png", "Model Comparable Companies Tab & Yahoo Finance (Nov 27, 2026 close). Orange bar = ICON plc (Subject).")
    catalog.append(("chart_30_comps_growth_margin_multiple.png", "Valuation Analysis", "Peer EV/EBITDA & NTM P/E Valuation Multiples Comparison", "Model Comps Tab & yfinance"))

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Institutional Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "DCF Perpetuity\n(50% Wt)",
        "Comps: EV / FY27E\nAdj. EBITDA (25% Wt)",
        "Comps: P / FY27E\nAdj. EPS (25% Wt)",
        "DCF Exit Multiple\n(0% Cross-Check)",
        "Precedent CRO M&A\n(0% Takeover Floor)",
        "52-Week Trading\nRange (Reference)",
    ]
    ff_lo = [float(ws_val.cell(r, 2).value) for r in range(6, 12)]
    ff_base = [float(ws_val.cell(r, 3).value) for r in range(6, 12)]
    ff_hi = [float(ws_val.cell(r, 4).value) for r in range(6, 12)]
    spot_px = float(ws_val["B15"].value)
    tgt_px = float(ws_val["B17"].value)

    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    y = np.arange(len(ff_methods))[::-1]
    bar_c = [NAVY, BLUE, TEAL, LT_BLUE, GRAY, PALE_BLUE]
    for idx in range(len(ff_methods)):
        yi = y[idx]
        lo, ba, hi = ff_lo[idx], ff_base[idx], ff_hi[idx]
        ax.barh(yi, hi - lo, left=lo, height=0.52, color=bar_c[idx], alpha=0.86, edgecolor=DK_GRAY, lw=0.6)
        ax.scatter(ba, yi, color="white", edgecolor=DK_GRAY, s=55, zorder=5)
        ax.text(lo - 4, yi, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DK_GRAY)
        ax.text(hi + 4, yi, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DK_GRAY)
    ax.axvline(spot_px, color=RED, ls="--", lw=1.8, label=f"Current Price (Nov 27): ${spot_px:.2f}")
    ax.axvline(tgt_px, color=GREEN, ls="-", lw=2.0, label=f"12M Blended Target: ${tgt_px:.2f} (+12.4%, Hold)")
    ax.set_xlim(40, 295)
    ax.set_yticks(y)
    ax.set_yticklabels(ff_methods, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Implied Equity Value per Share (USD)", fontweight="bold")
    ax.set_title("Figure 32 — ICON plc (ICLR) Institutional Valuation Football Field", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=9)
    style_ax(ax)
    save_fig(fig, "chart_32_valuation_football_field.png", "Model Valuation Summary Tab (50% DCF Perpetuity + 25% EV/EBITDA + 25% NTM P/E; Bear $166 / Base $227 / Bull $275).")
    catalog.append(("chart_32_valuation_football_field.png", "Valuation Summary", "Valuation Football Field ($/share) with Spot & 12M Target", "Model Valuation Summary"))

    # Write chart_index.txt & verify every PNG via Pillow
    lines = [
        "ICON plc (NASDAQ: ICLR) — INSTITUTIONAL CHART INDEX",
        "Date: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
        "Model Source: research/companies/ICLR/models/ICLR_Financial_Model_2026-11-30.xlsx",
        "=" * 96,
        f"Total Charts Generated: {len(catalog)}",
        "",
    ]
    for i, (fn, sec, title, src) in enumerate(catalog, 1):
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w, h = im.size
        kb = p.stat().st_size / 1024
        lines.append(f"{i:02d}. {fn} | {sec} | {title} | Source: {src} | {w}x{h}px ({kb:.1f} KB)")

    lines += [
        "",
        "Omitted Optional Catalog Charts (No-Fabrication Disclosure):",
        "- Cohort retention / SaaS LTV-CAC / Store-count charts: Not applicable to CRO business model.",
        "- Product-level P&L margin splits: ICON reports a single consolidated reportable segment under ASC 280 (FY2025 20-F Note 22); Note 3 customer concentration tiers & Note 22 geographic splits are charted in Figures 3, 4, and 9.",
        "- Street analyst price target distribution: Omitted to rely solely on primary SEC filings and direct verified market feeds.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated {len(catalog)} charts + chart_index.txt cleanly in {OUT_DIR}")


if __name__ == "__main__":
    main()
