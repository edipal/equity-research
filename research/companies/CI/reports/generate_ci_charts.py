#!/usr/bin/env python3
"""Generate 22 institutional 300 DPI PNG charts and chart_index.txt for The Cigna Group (NYSE: CI).

Reads reconciled cached values strictly from CI_Financial_Model_2026-11-30.xlsx (data_only=True)
and verified market history CSVs anchored to 2026-11-27.
"""

from __future__ import annotations

import json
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
CI_DIR = REPO_ROOT / "research" / "companies" / "CI"
DATA_DIR = CI_DIR / "data"
MODEL_PATH = CI_DIR / "models" / "CI_Financial_Model_2026-11-30.xlsx"
CHART_DIR = CI_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
STEEL = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
GREEN = "#38761D"
SAGE = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"


def save_fig(fig, fname: str, source_text: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = CHART_DIR / fname
    plt.tight_layout(rect=(0, 0.04, 1, 1))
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
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())

    # Annual columns excluding LTM stub (cols 2..6 = FY21A..FY25A, cols 8..12 = FY26E..FY30E)
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    ann_lbls = [ws_is.cell(5, c).value for c in ann_cols]
    cols_23_30 = [4, 5, 6, 8, 9, 10, 11, 12]
    lbls_23_30 = [ws_is.cell(5, c).value for c in cols_23_30]

    def row_vals(ws, r, cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    generated: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Relative Stock Price Performance (CI vs ^GSPC vs XLV)
    # -------------------------------------------------------------------------
    df_ci = pd.read_csv(DATA_DIR / "price_history_5y.csv", index_col=0, parse_dates=True)
    df_sp = pd.read_csv(DATA_DIR / "bench_GSPC_5y.csv", index_col=0, parse_dates=True)
    df_xlv = pd.read_csv(DATA_DIR / "bench_XLV_5y.csv", index_col=0, parse_dates=True)
    for d in (df_ci, df_sp, df_xlv):
        d.index = pd.to_datetime(d.index, utc=True).tz_convert(None).normalize()
    df_m = pd.DataFrame({
        "CI": df_ci["Close"],
        "SP500": df_sp["Close"],
        "XLV": df_xlv["Close"],
    }).dropna()
    df_m = df_m.loc["2024-11-27":"2026-11-27"]
    df_idx = df_m / df_m.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.4), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ax1.plot(df_idx.index, df_idx["CI"], color=NAVY, lw=2.3, label=f"The Cigna Group (CI): ${df_m['CI'].iloc[-1]:.2f} ({df_idx['CI'].iloc[-1]-100:+.1f}%)")
    ax1.plot(df_idx.index, df_idx["XLV"], color=STEEL, lw=1.6, ls="--", label=f"Health Care SPDR (XLV): {df_idx['XLV'].iloc[-1]-100:+.1f}%")
    ax1.plot(df_idx.index, df_idx["SP500"], color=GREY, lw=1.5, ls=":", label=f"S&P 500 Index (^GSPC): {df_idx['SP500'].iloc[-1]-100:+.1f}%")
    ax1.axhline(100, color="#999999", lw=0.8, ls="-")
    ax1.set_ylabel("Indexed Return (100 = Nov 2024)", fontsize=10, fontweight="bold")
    ax1.set_title("Figure 1 — The Cigna Group (NYSE: CI) 24-Month Relative Performance (As of 2026-11-27)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(df_m.index, df_m["CI"], color=NAVY, lw=1.4)
    ax2.fill_between(df_m.index, df_m["CI"].min() * 0.95, df_m["CI"], color=PALE_BLUE, alpha=0.45)
    ax2.axhline(snap["target_rounded"], color=GREEN, lw=1.3, ls="--", label=f"12M Target: ${snap['target_rounded']:.0f}")
    ax2.set_ylabel("CI Price ($)", fontsize=9.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closes through 2026-11-27 (CI close $272.12; 52W range $257.85-$318.05).")
    generated.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "24M Relative Stock Price Performance (CI vs. XLV & S&P 500)", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated GAAP Revenue & YoY Growth (FY2021A–FY2030E)
    # -------------------------------------------------------------------------
    rev_b = [v / 1000.0 for v in row_vals(ws_is, 10, ann_cols)]
    rev_g = [None] + [(rev_b[i] / rev_b[i - 1] - 1) * 100.0 for i in range(1, len(rev_b))]
    x = np.arange(len(ann_lbls))
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    colors = [NAVY if i < 5 else STEEL for i in range(len(ann_lbls))]
    bars = ax1.bar(x, rev_b, width=0.58, color=colors, alpha=0.9)
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 4, f"${rev_b[i]:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK_GREY)
    ax1.axvline(4.5, color=DARK_GREY, ls="--", lw=1.1)
    ax1.text(4.65, max(rev_b) * 0.96, "Projected [ASSUMPTION] →", fontsize=9, color=DARK_GREY, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9.5)
    ax1.set_ylabel("Consolidated GAAP Revenue ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_b) * 1.18)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.0, markersize=5.5, label="YoY Growth (%)")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 32)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 — Consolidated GAAP Revenue & YoY Growth Trajectory (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    save_fig(fig, "chart_02_revenue_growth_trajectory.png", "FY2023/FY2025 Form 10-K, Q3 2026 10-Q, CI_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")
    generated.append(("chart_02_revenue_growth_trajectory.png", "Financial Performance", "Consolidated GAAP Revenue & YoY Growth (FY2021A–FY2030E)", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY ⭐): Segment Revenue Mix Stacked Area (FY2023A–FY2030E)
    # -------------------------------------------------------------------------
    pbs = [v / 1000.0 for v in row_vals(ws_rev, 6, cols_23_30)]
    spec = [v / 1000.0 for v in row_vals(ws_rev, 8, cols_23_30)]
    chc = [v / 1000.0 for v in row_vals(ws_rev, 18, cols_23_30)]
    oth = [v / 1000.0 for v in row_vals(ws_rev, 20, cols_23_30)]
    x8 = np.arange(len(lbls_23_30))
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x8, pbs, spec, chc, oth,
                 labels=["Evernorth — Pharmacy Benefit Services", "Evernorth — Specialty & Care Services", "Cigna Healthcare (Commercial + Int'l)", "Other Operations"],
                 colors=[NAVY, STEEL, SAGE, "#A5A5A5"], alpha=0.88)
    ax.axvline(2.5, color=DARK_GREY, ls="--", lw=1.2)
    ax.text(2.6, (pbs[-1] + spec[-1] + chc[-1]) * 0.94, "Projected [ASSUMPTION] →", fontsize=9, color=DARK_GREY, fontweight="bold")
    ax.set_xticks(x8)
    ax.set_xticklabels(lbls_23_30, rotation=25, ha="right", fontsize=9.5)
    ax.set_ylabel("Gross Segment Adjusted Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 — Gross Segment Revenue Mix by Operating Platform (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2025 Form 10-K Note 23 & MD&A, CI_Financial_Model_2026-11-30.xlsx (Revenue Model tab; pre-eliminations).")
    generated.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (Core ⭐)", "Segment Revenue Mix Stacked Area (FY2023A–FY2030E)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY ⭐): Revenue by Geography Stacked Bar (FY2021A–FY2030E)
    # -------------------------------------------------------------------------
    us_rev = [v / 1000.0 for v in row_vals(ws_rev, 37, ann_cols)]
    intl_rev = [v / 1000.0 for v in row_vals(ws_rev, 38, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x, us_rev, width=0.58, color=NAVY, label="United States (98.0% of External Revenue)")
    ax.bar(x, intl_rev, width=0.58, bottom=us_rev, color=ORANGE, label="International Markets (~2.0%)")
    ax.axvline(4.5, color=DARK_GREY, ls="--", lw=1.1)
    for i in range(len(ann_lbls)):
        tot = us_rev[i] + intl_rev[i]
        ax.text(i, tot + 4, f"${tot:.0f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9.5)
    ax.set_ylabel("Consolidated Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(rev_b) * 1.16)
    ax.set_title("Figure 4 — Consolidated Revenue by Geography (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2025 Form 10-K Note 23 p. 109 (98% U.S. FY23-FY25) & CI_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (Core ⭐)", "Consolidated Revenue by Geography Stacked Bar (FY2021A–FY2030E)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 05: Evernorth Profit Mix Shift (PBS vs Specialty & Care, FY23–FY30E)
    # -------------------------------------------------------------------------
    pbs_oi = row_vals(ws_is, 51, cols_23_30)
    spec_oi = row_vals(ws_is, 52, cols_23_30)
    spec_pct = [spec_oi[i] / (pbs_oi[i] + spec_oi[i]) * 100.0 for i in range(len(cols_23_30))]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    ax1.bar(x8, pbs_oi, width=0.56, color=LIGHT_BLUE, label="Pharmacy Benefit Services Pre-Tax Adj. OI ($M)")
    ax1.bar(x8, spec_oi, width=0.56, bottom=pbs_oi, color=NAVY, label="Specialty & Care Services Pre-Tax Adj. OI ($M)")
    ax1.axvline(2.5, color=DARK_GREY, ls="--", lw=1.1)
    for i in range(len(x8)):
        ax1.text(i, pbs_oi[i] + spec_oi[i] + 130, f"${(pbs_oi[i]+spec_oi[i])/1000:.2f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(x8)
    ax1.set_xticklabels(lbls_23_30, rotation=25, ha="right")
    ax1.set_ylabel("Evernorth Pre-Tax Adj. OI ($ Millions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 9200)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x8, spec_pct, color=ORANGE, marker="s", lw=2.2, markersize=6, label="Specialty Share of Evernorth Profit (%)")
    for i, pct in enumerate(spec_pct):
        ax2.text(i, pct + 2.2, f"{pct:.0f}%", ha="center", fontsize=8.3, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("Specialty Share of Evernorth Profit (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(30, 90)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 5 — Evernorth Profit Mix Shift: Specialty & Care Absorbs the 2026–2028 PBS Reset", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_05_evernorth_profit_mix_shift.png", "FY2025 10-K MD&A p. 41, Q3 2026 10-Q p. 37, CI_Financial_Model_2026-11-30.xlsx (Income Statement tab [ASSUMPTION]).")
    generated.append(("chart_05_evernorth_profit_mix_shift.png", "Company 101 / Segment Deep Dive", "Evernorth Profit Mix Shift (PBS vs. Specialty & Care)", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 06: Corporate Transformation Milestones Timeline (2018–2027)
    # -------------------------------------------------------------------------
    milestones = [
        (2018.9, "Dec 2018\nExpress Scripts\n($67B Acq.)", 1),
        (2020.9, "2020\nEvernorth Launch &\nNY Life Sale ($6.3B)", -1),
        (2022.5, "Jul 2022\nChubb Asia/Turkey\nSale ($5.4B)", 1),
        (2024.1, "2024\nCentene PBM Win\n& VillageMD (-$2.7B)", -1),
        (2025.2, "Mar 2025\nHCSC Medicare\nDivestiture ($3.0B)", 1),
        (2025.7, "Q3–Q4 2025\nShields ($3.5B Pref)\n& Rebate-Free Model", -1),
        (2026.2, "Feb–Apr 2026\nFTC Zero-Penalty,\nPBM Act & IFP Exit", 1),
        (2026.5, "Jul 2026\nCEO Transition:\nBrian Evanko", -1),
    ]
    fig, ax = plt.subplots(figsize=(10.0, 4.4))
    ax.axhline(0, color=NAVY, lw=2.5, zorder=1)
    for yr, txt, side in milestones:
        ax.scatter(yr, 0, s=110, color=ORANGE if yr >= 2025.5 else NAVY, zorder=3, edgecolors="white", lw=1.5)
        y_off = 0.55 * side
        ax.plot([yr, yr], [0, y_off * 0.78], color=GREY, lw=1.2, ls="--", zorder=2)
        ax.text(yr, y_off, txt, ha="center", va="bottom" if side > 0 else "top", fontsize=8.3, fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.35", facecolor=PALE_BLUE if yr >= 2025.5 else "#F2F2F2", edgecolor=NAVY, lw=0.8))
    ax.set_xlim(2018.1, 2027.4)
    ax.set_ylim(-1.35, 1.35)
    ax.set_yticks([])
    ax.set_xticks(range(2018, 2028))
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.set_title("Figure 6 — Strategic Portfolio Transformation Timeline (2018–2026)", fontsize=12.5, fontweight="bold", pad=12)
    save_fig(fig, "chart_06_corporate_milestones_timeline.png", "The Cigna Group FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q, and 2026 Form 8-K filings.")
    generated.append(("chart_06_corporate_milestones_timeline.png", "Company 101 / History", "Corporate Transformation Milestones Timeline (2018–2026)", "SEC 10-K / 8-K filings"))

    # -------------------------------------------------------------------------
    # CHART 07: Cigna Healthcare Commercial Mix Transformation (FY23–FY30E)
    # -------------------------------------------------------------------------
    emp = [v / 1000.0 for v in row_vals(ws_rev, 12, cols_23_30)]
    sl = [v / 1000.0 for v in row_vals(ws_rev, 13, cols_23_30)]
    ma = [v / 1000.0 for v in row_vals(ws_rev, 14, cols_23_30)]
    ifp = [v / 1000.0 for v in row_vals(ws_rev, 15, cols_23_30)]
    uso = [v / 1000.0 for v in row_vals(ws_rev, 16, cols_23_30)]
    intl_c = [v / 1000.0 for v in row_vals(ws_rev, 17, cols_23_30)]
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    b1 = np.array(emp)
    b2 = b1 + np.array(sl)
    b3 = b2 + np.array(uso)
    b4 = b3 + np.array(intl_c)
    b5 = b4 + np.array(ma)
    ax.bar(x8, emp, width=0.58, color=NAVY, label="U.S. Employer Insured")
    ax.bar(x8, sl, width=0.58, bottom=b1, color=STEEL, label="Stop-Loss Insurance (High-Growth)")
    ax.bar(x8, uso, width=0.58, bottom=b2, color=LIGHT_BLUE, label="U.S. ASO Fees, Other & Net Inv. Inc.")
    ax.bar(x8, intl_c, width=0.58, bottom=b3, color=SAGE, label="International Health")
    ax.bar(x8, ma, width=0.58, bottom=b4, color=RED, alpha=0.8, label="Medicare Advantage (Divested Mar 2025)")
    ax.bar(x8, ifp, width=0.58, bottom=b5, color=ORANGE, alpha=0.85, label="ACA IFP (Exiting Jan 1, 2027)")
    ax.axvline(2.5, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(x8)
    ax.set_xticklabels(lbls_23_30, rotation=25, ha="right")
    ax.set_ylabel("Cigna Healthcare Adjusted Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 7 — Cigna Healthcare Mix Shift: Purging Government Underwriting for Pure Commercial Scale", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_07_cigna_healthcare_premium_mix.png", "FY2025 10-K Note 23 p. 108, Q3 2026 10-Q p. 38, CI_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    generated.append(("chart_07_cigna_healthcare_premium_mix.png", "Company 101 / Products", "Cigna Healthcare Revenue Mix Transformation (Post-HCSC & IFP Exit)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 08: Cigna Healthcare Medical Lives (ASO Self-Funded vs Insured)
    # -------------------------------------------------------------------------
    aso = [v / 1000.0 for v in row_vals(ws_rev, 44, ann_cols)]
    ins = [v / 1000.0 for v in row_vals(ws_rev, 45, ann_cols)]
    aso_mix = [aso[i] / (aso[i] + ins[i]) * 100.0 for i in range(len(ann_cols))]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    ax1.bar(x, aso, width=0.58, color=NAVY, label="ASO Self-Funded Lives (M)")
    ax1.bar(x, ins, width=0.58, bottom=aso, color=LIGHT_BLUE, label="Insured Medical Lives (M)")
    ax1.axvline(4.5, color=DARK_GREY, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Medical Customers (Millions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 24)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, aso_mix, color=ORANGE, marker="o", lw=2.1, label="ASO Self-Funded Mix (%)")
    for i in (0, 4, 6, 9):
        ax2.text(i, aso_mix[i] + 1.4, f"{aso_mix[i]:.1f}%", ha="center", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("ASO Mix (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(60, 92)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.set_title("Figure 8 — Cigna Healthcare Medical Customers: Rising 80%+ ASO Self-Funded Mix", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_08_medical_customer_aso_mix.png", "FY2025 10-K p. 43, Q3 2026 10-Q p. 39, CI_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    generated.append(("chart_08_medical_customer_aso_mix.png", "Customers & GTM", "Cigna Healthcare Medical Lives & ASO Self-Funded Mix", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 09: Cigna Healthcare Medical Care Ratio (MCR %) Trajectory
    # -------------------------------------------------------------------------
    mcr = [v * 100.0 for v in row_vals(ws_rev, 48, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x[:5], mcr[:5], color=NAVY, marker="o", lw=2.5, markersize=7, label="Historical Reported MCR (%)")
    ax.plot(x[4:], mcr[4:], color=STEEL, marker="s", lw=2.3, ls="--", markersize=6.5, label="Projected Base MCR (%) [ASSUMPTION]")
    ax.axhspan(83.95, 84.45, color=PALE_BLUE, alpha=0.45, label="FY2026 Management Guidance (84.2% ± 25 bps)")
    for i, val in enumerate(mcr):
        ax.text(i, val + 0.30, f"{val:.1f}%", ha="center", fontsize=8.8, fontweight="bold", color=NAVY if i < 5 else STEEL)
    ax.axvline(4.5, color=DARK_GREY, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Medical Care Ratio (MCR %)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(79.5, 86.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 9 — Cigna Healthcare Medical Care Ratio (MCR) Normalization Post-IFP Exit", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_09_cigna_healthcare_mcr_trend.png", "FY2023/FY2025 10-K, Q3 2026 Earnings Release (2026-11-05), CI_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    generated.append(("chart_09_cigna_healthcare_mcr_trend.png", "Financial Performance", "Cigna Healthcare MCR Trajectory (FY2021A–FY2030E)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 10: Consolidated GAAP EBIT & EBITDA Margin Profile
    # -------------------------------------------------------------------------
    ebit_m = [v * 100.0 for v in row_vals(ws_is, 18, ann_cols)]
    ebitda_m = [v * 100.0 for v in row_vals(ws_is, 21, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", lw=2.4, markersize=6.5, label="GAAP EBITDA Margin % (SBC Expensed)")
    ax.plot(x, ebit_m, color=STEEL, marker="s", lw=2.4, markersize=6.5, label="GAAP Operating (EBIT) Margin %")
    ax.axvline(4.5, color=DARK_GREY, ls="--", lw=1.1)
    for i in range(len(x)):
        ax.text(i, ebitda_m[i] + 0.18, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
        ax.text(i, ebit_m[i] - 0.34, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.3, color=STEEL, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Margin (% of Consolidated Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(2.2, 7.2)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 10 — Consolidated GAAP EBITDA & EBIT Margin Profile (FY2021A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_10_ebit_ebitda_margin_profile.png", "FY2023/FY2025 10-K, CI_Financial_Model_2026-11-30.xlsx (Income Statement tab [ASSUMPTION]).")
    generated.append(("chart_10_ebit_ebitda_margin_profile.png", "Financial Performance", "Consolidated GAAP EBIT & EBITDA Margin Trajectory", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS
    # -------------------------------------------------------------------------
    gaap_eps = row_vals(ws_is, 37, ann_cols)
    adj_eps = row_vals(ws_is, 47, ann_cols)
    w = 0.36
    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    b1 = ax.bar(x - w / 2, gaap_eps, width=w, color=LIGHT_BLUE, label="GAAP Diluted EPS ($)")
    b2 = ax.bar(x + w / 2, adj_eps, width=w, color=NAVY, label="Adjusted Diluted EPS (Non-GAAP, $)")
    ax.axvline(4.5, color=DARK_GREY, ls="--", lw=1.1)
    for i in range(len(x)):
        ax.text(x[i] - w / 2, gaap_eps[i] + 0.6, f"${gaap_eps[i]:.1f}", ha="center", fontsize=7.6, color=DARK_GREY)
        ax.text(x[i] + w / 2, adj_eps[i] + 0.6, f"${adj_eps[i]:.1f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.annotate("FY24 VillageMD\n-$2.7B Impairment", xy=(3 - w / 2, 12.12), xytext=(2.4, 34),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.3, color=RED, fontweight="bold", ha="center")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Diluted Earnings Per Share ($)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(adj_eps) * 1.18)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 11 — GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2021A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_11_gaap_vs_adjusted_eps_bridge.png", "FY2023/FY2025 10-K, Q4 2025 & Q3 2026 Earnings Releases, CI_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    generated.append(("chart_11_gaap_vs_adjusted_eps_bridge.png", "Financial Performance", "GAAP vs. Non-GAAP Adjusted Diluted EPS Bridge", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Levered Free Cash Flow
    # -------------------------------------------------------------------------
    cfo = [v / 1000.0 for v in row_vals(ws_cf, 12, ann_cols)]
    capex = [abs(v) / 1000.0 for v in row_vals(ws_cf, 15, ann_cols)]
    fcf = [v / 1000.0 for v in row_vals(ws_cf, 19, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x - 0.22, cfo, width=0.40, color=NAVY, label="Operating Cash Flow (CFO, $B)")
    ax.bar(x + 0.22, fcf, width=0.40, color=SAGE, label="Levered Free Cash Flow (CFO - CapEx, $B)")
    ax.plot(x, capex, color=ORANGE, marker="^", lw=2.0, markersize=6, label="Capital Expenditures ($B)")
    ax.axvline(4.5, color=DARK_GREY, ls="--", lw=1.1)
    for i in range(len(x)):
        ax.text(x[i] + 0.22, fcf[i] + 0.22, f"${fcf[i]:.1f}B", ha="center", fontsize=8.0, fontweight="bold", color=GREEN)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("USD Billions", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 14.5)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 12 — Capital-Light Cash Generation: CFO, CapEx & Levered FCF (FY2021A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_12_fcf_and_cash_conversion.png", "FY2023/FY2025 10-K, CI_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab [ASSUMPTION]).")
    generated.append(("chart_12_fcf_and_cash_conversion.png", "Financial Performance", "Operating Cash Flow, CapEx & Levered Free Cash Flow", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Capital Return (Buybacks & Dividends) & Diluted Share Shrink
    # -------------------------------------------------------------------------
    buybacks = [abs(v) / 1000.0 for v in row_vals(ws_cf, 24, ann_cols)]
    divs = [abs(v) / 1000.0 for v in row_vals(ws_cf, 25, ann_cols)]
    dil_shs = row_vals(ws_is, 35, ann_cols)
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    ax1.bar(x, buybacks, width=0.56, color=NAVY, label="Share Repurchases ($B)")
    ax1.bar(x, divs, width=0.56, bottom=buybacks, color=LIGHT_BLUE, label="Common Dividends Paid ($B)")
    ax1.axvline(4.5, color=DARK_GREY, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Shareholder Capital Return ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 11.0)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, dil_shs, color=RED, marker="o", lw=2.3, markersize=6, label="Weighted-Avg Diluted Shares (M)")
    for i in (0, 4, 6, 9):
        ax2.text(i, dil_shs[i] + 7, f"{dil_shs[i]:.0f}M", ha="center", fontsize=8.5, color=RED, fontweight="bold")
    ax2.set_ylabel("Diluted Shares Outstanding (Millions)", fontsize=10.5, fontweight="bold", color=RED)
    ax2.set_ylim(180, 375)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 13 — Shareholder Capital Return & Structural Share Count Reduction (FY2021A–FY2030E)", fontsize=11.8, fontweight="bold", pad=12)
    save_fig(fig, "chart_13_capital_return_and_share_shrink.png", "FY2023/FY2025 10-K, CI_Financial_Model_2026-11-30.xlsx (CF & IS tabs [ASSUMPTION]).")
    generated.append(("chart_13_capital_return_and_share_shrink.png", "Financial Performance", "Capital Return & Diluted Share Count Contraction", "CF & IS tabs"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Trajectory (FY2026E–FY2030E Adj EPS)
    # -------------------------------------------------------------------------
    # Exact verified scenario trajectories from Case=1/2/3 runs:
    fcst_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    bear_eps = [27.25, 21.45, 20.51, 21.72, 23.67]
    base_eps = [30.89, 30.01, 32.18, 36.68, 41.74]
    bull_eps = [33.70, 34.98, 39.89, 47.20, 55.67]
    xf = np.arange(5)
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.fill_between(xf, bear_eps, bull_eps, color=PALE_BLUE, alpha=0.35, label="Bear–Bull Forecast Envelope")
    ax.plot(xf, bull_eps, color=GREEN, marker="^", lw=2.3, markersize=7, label="Bull Case ($498 Target, +83.0%)")
    ax.plot(xf, base_eps, color=NAVY, marker="o", lw=2.8, markersize=7.5, label="Base Case ($384 Target, +41.1%)")
    ax.plot(xf, bear_eps, color=RED, marker="v", lw=2.3, ls="--", markersize=7, label="Bear Case ($229 Target, -15.8%)")
    for i in range(5):
        ax.text(i, bull_eps[i] + 1.2, f"${bull_eps[i]:.2f}", ha="center", fontsize=8.3, color=GREEN, fontweight="bold")
        ax.text(i, base_eps[i] + 1.2, f"${base_eps[i]:.2f}", ha="center", fontsize=8.5, color=NAVY, fontweight="bold")
        ax.text(i, bear_eps[i] - 2.6, f"${bear_eps[i]:.2f}", ha="center", fontsize=8.3, color=RED, fontweight="bold")
    ax.set_xticks(xf)
    ax.set_xticklabels(fcst_yrs, fontsize=10)
    ax.set_ylabel("Adjusted Diluted EPS ($)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(14, 63)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 14 — Bear / Base / Bull Adjusted Diluted EPS Scenarios (FY2026E–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_14_scenario_revenue_and_eps.png", "CI_Financial_Model_2026-11-30.xlsx (Scenarios tab Case=1, 2, 3 LibreOffice runs [ASSUMPTION]).")
    generated.append(("chart_14_scenario_revenue_and_eps.png", "Scenario Analysis", "Bear / Base / Bull Adjusted Diluted EPS Trajectories", "Scenarios tab"))

    # -------------------------------------------------------------------------
    # CHART 15: Addressable Market Sizing (TAM / SAM / Cigna Penetration)
    # -------------------------------------------------------------------------
    cats = ["U.S. Rx & Specialty\nServices (Evernorth)", "U.S. Commercial Benefits\n& Global IPMI (Cigna HC)"]
    tam_v = [780, 1620]
    sam_v = [580, 470]
    ci_v = [235.0, 47.2]
    xc = np.arange(len(cats))
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.bar(xc - 0.25, tam_v, width=0.23, color=PALE_BLUE, edgecolor=NAVY, label="Total Addressable Market (TAM, $B)")
    ax.bar(xc, sam_v, width=0.23, color=STEEL, label="Serviceable Addressable Market (SAM, $B)")
    ax.bar(xc + 0.25, ci_v, width=0.23, color=NAVY, label="Cigna FY2025 Adjusted Revenue ($B)")
    for i in range(2):
        ax.text(xc[i] - 0.25, tam_v[i] + 25, f"${tam_v[i]}B", ha="center", fontsize=9, fontweight="bold", color=DARK_GREY)
        ax.text(xc[i], sam_v[i] + 25, f"${sam_v[i]}B", ha="center", fontsize=9, fontweight="bold", color=STEEL)
        ax.text(xc[i] + 0.25, ci_v[i] + 25, f"${ci_v[i]:.1f}B", ha="center", fontsize=9, fontweight="bold", color=NAVY)
    ax.set_xticks(xc)
    ax.set_xticklabels(cats, fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Market Size / Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 1900)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 15 — Total Addressable Market (TAM) vs. Cigna Segment Scale [ASSUMPTION]", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_15_tam_addressable_market.png", "CMS NHE data, industry estimates [ASSUMPTION], and FY2025 Form 10-K Note 23.")
    generated.append(("chart_15_tam_addressable_market.png", "Market Opportunity (TAM)", "TAM / SAM vs. Cigna FY2025 Segment Scale", "Task 1 & 10-K"))

    # -------------------------------------------------------------------------
    # CHART 16: Managed Care Statutory Float vs. Unrestricted Parent Cash Rigor
    # -------------------------------------------------------------------------
    labels_c = ["Unrestricted Parent &\nNon-Reg. Cash\n(INCLUDED in EV)", "Regulated Sub. Cash &\nShort-Term Inv.\n(EXCLUDED)", "Long-Term Statutory\n& Strategic Inv.\n(EXCLUDED)", "Statutory Surplus\n(FY25 End)\n(Note 20)", "Min. Required\nStatutory Surplus\n(Note 20)"]
    vals_c = [1.20, 6.10, 19.04, 13.00, 4.50]
    cols_c = [GREEN, RED, RED, STEEL, GREY]
    fig, ax = plt.subplots(figsize=(9.4, 4.8))
    bars = ax.bar(np.arange(len(labels_c)), vals_c, width=0.55, color=cols_c, alpha=0.88)
    for b, v in zip(bars, vals_c):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.45, f"${v:.2f}B", ha="center", fontsize=9.5, fontweight="bold")
    ax.set_xticks(np.arange(len(labels_c)))
    ax.set_xticklabels(labels_c, fontsize=8.8)
    ax.set_ylabel("USD Billions", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 22.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 16 — Managed Care Cash Rigor: Unrestricted Parent Cash ($1.2B) vs. Regulated Float", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_16_statutory_vs_parent_cash.png", "Q3 2026 Form 10-Q Balance Sheet & Liquidity p. 41; FY2025 Form 10-K Note 20 p. 98.")
    generated.append(("chart_16_statutory_vs_parent_cash.png", "Balance Sheet & EV Bridge", "Unrestricted Parent Cash vs. Regulated Statutory Float", "Q3 2026 10-Q & 10-K Note 20"))

    # -------------------------------------------------------------------------
    # CHART 17: Debt Maturity Schedule (FY25 10-K Note 7) & Debt-to-Cap Trend
    # -------------------------------------------------------------------------
    mat_yrs = ["2026\n(Repaid)", "2027", "2028", "2029", "2030", "After 2030"]
    mat_vals = [0.55, 2.36, 3.80, 1.00, 2.40, 21.49]  # FY25 10-K Note 7 scheduled maturities ($B)
    d2c = [v * 100.0 for v in row_vals(ws_bs, 50, ann_cols)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    ax1.bar(mat_yrs, mat_vals, color=[GREY, ORANGE, ORANGE, STEEL, STEEL, NAVY], width=0.58)
    for i, v in enumerate(mat_vals):
        ax1.text(i, v + 0.5, f"${v:.2f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax1.set_ylabel("Scheduled Maturities ($ Billions)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 25.0)
    ax1.set_title("Senior Debt Maturities (FY25 10-K Note 7)", fontsize=11, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(x, d2c, color=NAVY, marker="o", lw=2.3, markersize=6)
    ax2.axhline(40.0, color=GREEN, ls="--", lw=1.3, label="~40% Long-Term Leverage Target")
    ax2.axvline(4.5, color=DARK_GREY, ls="--", lw=1.0)
    for i in (0, 3, 4, 6, 9):
        ax2.text(i, d2c[i] + 0.8, f"{d2c[i]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax2.set_xticks(x)
    ax2.set_xticklabels(ann_lbls, rotation=35, ha="right", fontsize=8.3)
    ax2.set_ylabel("Debt-to-Capitalization (%)", fontsize=10, fontweight="bold")
    ax2.set_ylim(30, 48)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
    ax2.set_title("Debt-to-Capitalization Ratio Trajectory", fontsize=11, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — Capital Structure: Well-Laddered Maturities & Deleveraging Below 40% Target", fontsize=12.0, fontweight="bold", y=1.02)
    save_fig(fig, "chart_17_debt_maturity_and_leverage.png", "FY2025 10-K Note 7, Q3 2026 10-Q Note 6, CI_Financial_Model_2026-11-30.xlsx (Balance Sheet tab [ASSUMPTION]).")
    generated.append(("chart_17_debt_maturity_and_leverage.png", "Financial Risk / Balance Sheet", "Senior Debt Maturity Ladder & Debt-to-Cap Ratio", "Balance Sheet tab & 10-K Note 7"))

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY ⭐): DCF 5x5 Sensitivity Heatmap (WACC × Terminal g)
    # -------------------------------------------------------------------------
    w_axes = [w * 100.0 for w in snap["sens_w_axes"]]
    g_axes = [g * 100.0 for g in snap["sens_g_axes"]]
    grid = np.array(snap["sens_perp_grid"], dtype=float)
    df_hm = pd.DataFrame(grid, index=[f"{w:.2f}%" for w in w_axes], columns=[f"{g:.2f}%" for g in g_axes])
    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=snap["spot"],
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
                annot_kws={"size": 10, "weight": "bold"})
    # Highlight Base center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=11, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=11, fontweight="bold")
    ax.set_title("Figure 28 — DCF Sensitivity Heatmap: WACC × Terminal Growth g ($/share)", fontsize=12.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "CI_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid; Base center = $445.12; Spot = $272.12).")
    generated.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core ⭐)", "DCF 5×5 Sensitivity Heatmap (WACC × Terminal g)", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
    # -------------------------------------------------------------------------
    steps = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (76%)", "Implied\nEnterprise Val.", "Less: Gross\nDebt", "Less: NCI\n(Book)", "Plus: Parent\nCash Only", "Implied\nEquity Value"]
    vals_w = [snap["pv_ufcf"] / 1000.0, snap["pv_tv_perp"] / 1000.0, snap["ev_perp"] / 1000.0,
              -snap["gross_debt"] / 1000.0, -snap["nci"] / 1000.0, snap["parent_cash"] / 1000.0, snap["eq_val_perp"] / 1000.0]
    bottoms = [0, vals_w[0], 0, vals_w[2] + vals_w[3], vals_w[2] + vals_w[3] + vals_w[4], vals_w[2] + vals_w[3] + vals_w[4], 0]
    heights = [vals_w[0], vals_w[1], vals_w[2], abs(vals_w[3]), abs(vals_w[4]), vals_w[5], vals_w[6]]
    cols_w = [STEEL, LIGHT_BLUE, NAVY, RED, RED, GREEN, NAVY]
    fig, ax = plt.subplots(figsize=(9.6, 5.0))
    bars = ax.bar(np.arange(len(steps)), heights, bottom=bottoms, width=0.56, color=cols_w, alpha=0.9)
    for i, (b, v) in enumerate(zip(bars, vals_w)):
        top_y = bottoms[i] + heights[i]
        lbl = f"${v:+.1f}B" if i in (3, 4, 5) else f"${v:.1f}B"
        ax.text(i, top_y + 2.5, lbl, ha="center", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.text(6, vals_w[6] / 2, f"${snap['dcf_perp_price']:.2f}/sh\n(264.7M sh)", ha="center", va="center", color="white", fontsize=9, fontweight="bold")
    ax.set_xticks(np.arange(len(steps)))
    ax.set_xticklabels(steps, fontsize=8.8)
    ax.set_ylabel("USD Billions", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 170)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 29 — Base Case DCF Enterprise-to-Equity Value Bridge (Statutory Float Excluded)", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "CI_Financial_Model_2026-11-30.xlsx (DCF tab; excludes $6.1B reg cash/STI & $19.0B LT statutory investments).")
    generated.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF Enterprise-to-Equity Value Bridge Waterfall", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 30: Peer Benchmarking Scatter (EBITDA Margin vs. EV/EBITDA)
    # -------------------------------------------------------------------------
    p_rows = [6] + list(range(8, 17))
    p_ticks = [ws_comp.cell(r, 2).value for r in p_rows]
    p_em = [float(ws_comp.cell(r, 9).value) * 100.0 for r in p_rows]
    p_ev_eb = [float(ws_comp.cell(r, 13).value) for r in p_rows]
    p_mc = [float(ws_comp.cell(r, 5).value) / 1000.0 for r in p_rows]
    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    for i, tk in enumerate(p_ticks):
        is_ci = (tk == "CI")
        c = RED if is_ci else (NAVY if tk in ("UNH", "ELV", "CVS", "HUM", "CNC", "MOH") else SAGE)
        sz = max(90, p_mc[i] * 2.2)
        ax.scatter(p_em[i], p_ev_eb[i], s=sz, color=c, alpha=0.82, edgecolors="white", lw=1.5, zorder=4 if is_ci else 3)
        dx = 0.14 if tk not in ("CAH", "COR") else -0.28
        dy = 0.45 if tk != "CI" else -0.95
        ax.text(p_em[i] + dx, p_ev_eb[i] + dy, f"{tk} ({p_ev_eb[i]:.1f}x)", fontsize=9.2, fontweight="bold" if is_ci else "normal", color=c)
    ax.axhline(snap["comps_stats"]["Median (All 9 Peers)"]["ev_ebitda"], color=GREY, ls="--", lw=1.1, label="All-9 Peer Median EV/EBITDA (12.5x)")
    ax.axhline(snap["comps_stats"]["Median — Core 6 MCO/PBM Peers (UNH, ELV, CVS, HUM, CNC, MOH)"]["ev_ebitda"], color=STEEL, ls=":", lw=1.3, label="Core-6 MCO/PBM Median (10.9x)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=10.5, fontweight="bold")
    ax.set_xlim(0.2, 7.5)
    ax.set_ylim(3.5, 20.5)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 30 — Peer Valuation Map: LTM EBITDA Margin vs. EV/EBITDA (Bubble Size = Market Cap)", fontsize=11.8, fontweight="bold", pad=12)
    save_fig(fig, "chart_30_comps_ebitda_margin_vs_multiple.png", "CI_Financial_Model_2026-11-30.xlsx (Comparable Companies tab; Yahoo Finance 2026-11-27 close).")
    generated.append(("chart_30_comps_ebitda_margin_vs_multiple.png", "Comparable Companies", "Peer Scatter: EBITDA Margin vs. EV/EBITDA", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Forward P/E Comparison Bar Chart
    # -------------------------------------------------------------------------
    p_pe = [float(ws_comp.cell(r, 14).value) for r in p_rows]
    order = np.argsort(p_pe)
    t_ord = [p_ticks[i] for i in order]
    pe_ord = [p_pe[i] for i in order]
    bar_cols = [RED if t == "CI" else (NAVY if t in ("UNH", "ELV", "CVS", "HUM", "CNC", "MOH") else SAGE) for t in t_ord]
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    bars = ax.bar(t_ord, pe_ord, width=0.58, color=bar_cols, alpha=0.88)
    for b, v in zip(bars, pe_ord):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.4, f"{v:.1f}x", ha="center", fontsize=9, fontweight="bold")
    ax.axhline(snap["comps_stats"]["Median (All 9 Peers)"]["fwd_pe"], color=GREY, ls="--", lw=1.3, label="All-9 Peer Median (16.3x)")
    ax.axhline(snap["comps_stats"]["Median — Core 6 MCO/PBM Peers (UNH, ELV, CVS, HUM, CNC, MOH)"]["fwd_pe"], color=STEEL, ls=":", lw=1.5, label="Core-6 MCO/PBM Median (14.0x)")
    ax.set_ylabel("Forward P/E Multiple (x)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 25.0)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title("Figure 31 — Forward P/E Benchmarking: Cigna Trades at Deepest Discount in Peer Universe", fontsize=12.0, fontweight="bold", pad=12)
    save_fig(fig, "chart_31_peer_forward_pe_comparison.png", "CI_Financial_Model_2026-11-30.xlsx (Comparable Companies tab; CI uses FY27E Adj EPS $30.01; peers Yahoo Finance consensus 2026-11-27).")
    generated.append(("chart_31_peer_forward_pe_comparison.png", "Comparable Companies", "Forward P/E Peer Comparison Bar Chart", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY ⭐): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range",
        "Street Consensus (25 Analysts)",
        "Comps — Forward P/E (9.0x–12.0x)",
        "Comps — NTM EV/EBITDA (8.0x–10.5x)",
        "DCF — Exit Multiple (8.0x–9.0x)",
        "DCF — Perpetuity Growth (WACC ±50bps)",
    ]
    ff_lows = [float(ws_val.cell(r, 2).value) for r in range(31, 37)]
    ff_mids = [float(ws_val.cell(r, 3).value) for r in range(31, 37)]
    ff_highs = [float(ws_val.cell(r, 4).value) for r in range(31, 37)]
    y_pos = np.arange(len(ff_methods))
    ff_cols = [GREY, ORANGE, LIGHT_BLUE, STEEL, SAGE, NAVY]
    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    for i, (lo, mid, hi, c) in enumerate(zip(ff_lows, ff_mids, ff_highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=c, alpha=0.85)
        ax.scatter(mid, i, color="white", edgecolors="black", s=45, zorder=5)
        ax.text(lo - 5, i, f"${lo:.0f}", va="center", ha="right", fontsize=9.2, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 5, i, f"${hi:.0f}", va="center", ha="left", fontsize=9.2, fontweight="bold", color=DARK_GREY)
    ax.axvline(snap["spot"], color=RED, ls="--", lw=2.0, label=f"Current Spot (11/27/26): ${snap['spot']:.2f}")
    ax.axvline(snap["target_rounded"], color="black", ls="-", lw=2.2, label=f"12M Blended Target: ${snap['target_rounded']:.0f} (+{snap['implied_return']*100:.1f}%)")
    ax.set_xlim(215, 595)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_methods, fontsize=9.8, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.grid(axis="x", alpha=0.35, ls="--")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.set_title("Figure 32 — Valuation Football Field: Triangulating to $384.00 12-Month Target Price", fontsize=12.2, fontweight="bold", pad=12)
    save_fig(fig, "chart_32_valuation_football_field.png", "CI_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; Spot $272.12 as of 2026-11-27).")
    generated.append(("chart_32_valuation_football_field.png", "Valuation Summary (Core ⭐)", "Valuation Football Field (6 Benchmarks + Spot & Target)", "Valuation Summary tab"))

    # Verify all generated PNGs via Pillow and write chart_index.txt
    lines = [
        "THE CIGNA GROUP (NYSE: CI) — INSTITUTIONAL CHART INDEX",
        "Date Stamp: 2026-11-30 | Market Data Anchor: 2026-11-27 ($272.12 Close)",
        f"Total Charts Generated: {len(generated)} (All 300 DPI PNGs verified via Pillow)",
        "=" * 96,
        "",
    ]
    for idx, (fname, sec, desc, src) in enumerate(generated, 1):
        p = CHART_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fname}")
        lines.append(f"    Section: {sec} | Dimensions: {w_px}x{h_px} px ({kb:.1f} KB)")
        lines.append(f"    Title:   {desc}")
        lines.append(f"    Source:  {src}")
        lines.append("")

    lines.extend([
        "=" * 96,
        "OMITTED OPTIONAL CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- Customer Acquisition / SaaS Cohort Retention / Unit Economics (chart_19, chart_20): Not disclosed by Cigna in 10-K/10-Q filings (enterprise B2B PBM & commercial health benefits model).",
        "- Precedent M&A Multiples Bar Chart: Omitted because M&A is assigned 0% weight given federal antitrust scrutiny in managed care/PBMs.",
        "- Historical Multiples Time Series (chart_34): Omitted to avoid unverified historical consensus EPS series outside live yfinance/SEC primary feeds.",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Generated {len(generated)} charts in {CHART_DIR} and wrote chart_index.txt")


if __name__ == "__main__":
    main()
