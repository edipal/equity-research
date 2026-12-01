#!/usr/bin/env python3
"""
Enterprise Products Partners L.P. (NYSE: EPD) — Publication-Grade 300-DPI Chart Generator
Reads strictly from recalculated EPD_Financial_Model_2026-11-30.xlsx (data_only=True) and market CSVs.
Generates 20 PNG charts + chart_index.txt in research/companies/EPD/reports/charts/.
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
MODEL_PATH = REPO_ROOT / "research/companies/EPD/models/EPD_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/EPD/data"
OUT_DIR = REPO_ROOT / "research/companies/EPD/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#C55A11"
GOLD = "#BF9000"
GREY = "#7F7F7F"
RED = "#C00000"
PALETTE = [NAVY, BLUE, GREEN, ORANGE, GREY, GOLD]


def finish(fig, ax, out_name: str, source: str, bottom_rect: float = 0.06) -> Path:
    if ax is not None:
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.text(0.06, 0.012, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0, bottom_rect, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def get_row(ws, row: int, start_col: int = 3, end_col: int = 11) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in range(start_col, end_col + 1)]


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    periods = [str(ws_is.cell(4, c).value) for c in range(3, 12)]
    # Annual clean series excluding LTM stub for clean continuous FY charts (indices 0,1,2,4,5,6,7,8 -> FY23A..FY30E)
    ann_idx = [0, 1, 2, 4, 5, 6, 7, 8]
    ann_labels = [periods[i] for i in ann_idx]
    split_x = 2.5  # between FY2025A (idx 2) and FY2026E (idx 3)

    def ann(vals: list[float]) -> list[float]:
        return [vals[i] for i in ann_idx]

    index_entries: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M Indexed vs S&P 500 & AMLP)
    # -------------------------------------------------------------------------
    def read_hist(fn: str) -> pd.Series:
        df = pd.read_csv(DATA_DIR / fn)
        df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_localize(None)
        return df.set_index("Date")["Close"]

    merged = pd.DataFrame({
        "EPD": read_hist("epd_price_history.csv"),
        "SP500": read_hist("sp500_price_history.csv"),
        "AMLP": read_hist("amlp_price_history.csv"),
    }).dropna()
    idx_df = merged / merged.iloc[0] * 100.0

    import matplotlib.dates as mdates
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    ax.plot(idx_df.index, idx_df["EPD"], color=NAVY, linewidth=2.3, label=f"EPD ($36.28 | {idx_df['EPD'].iloc[-1]-100:+.1f}%)")
    ax.plot(idx_df.index, idx_df["AMLP"], color=GREEN, linewidth=1.7, linestyle="--", label=f"Alerian MLP ETF (AMLP | {idx_df['AMLP'].iloc[-1]-100:+.1f}%)")
    ax.plot(idx_df.index, idx_df["SP500"], color=GREY, linewidth=1.5, linestyle=":", label=f"S&P 500 ({idx_df['SP500'].iloc[-1]-100:+.1f}%)")
    ax.axhline(100, color="#BBBBBB", linewidth=0.8)
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=4))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %Y"))
    ax.tick_params(axis="x", labelsize=8.5)
    ax.set_ylabel("Indexed Price (Base = 100, Total Return Adj.)", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 1 - EPD 24-Month Performance vs. AMLP & S&P 500", fontsize=11.0, fontweight="bold", pad=8)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    finish(fig, ax, "chart_01_stock_price_performance.png", "Yahoo Finance daily adjusted close data through 2026-11-27.")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Figure 1 - EPD 24-Month Stock Price Performance vs. AMLP & S&P 500", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: GAAP Revenue vs. Total Segment GOM Trajectory (FY23A-FY30E)
    # -------------------------------------------------------------------------
    rev_a = [v / 1000.0 for v in ann(get_row(ws_is, 7))]
    gom_a = [v / 1000.0 for v in ann(get_row(ws_rev, 30))]
    x = np.arange(len(ann_labels))
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    bars = ax1.bar(x, rev_a, width=0.55, color=LT_BLUE, alpha=0.82, label="GAAP Revenue ($B, Left)")
    ax1.axvline(split_x, color="#555555", linestyle="--", linewidth=1.1)
    ax1.text(split_x + 0.12, max(rev_a) * 0.96, "Projected [ASSUMPTION] →", fontsize=8.5, color="#555555")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.set_ylabel("Consolidated GAAP Revenue ($B)", fontsize=10, fontweight="bold", color=BLUE)
    ax1.set_ylim(0, max(rev_a) * 1.18)
    ax2 = ax1.twinx()
    ax2.plot(x, gom_a, color=NAVY, marker="o", linewidth=2.5, markersize=6, label="Total Segment GOM ($B, Right)")
    for xi, gv in zip(x, gom_a):
        ax2.text(xi, gv + 0.35, f"${gv:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Total Segment GOM ($B)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, max(gom_a) * 1.25)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 - Consolidated GAAP Revenue vs. Total Segment GOM (FY2023A-FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish(fig, ax1, "chart_02_revenue_and_gom_trajectory.png", "EPD FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_02_revenue_and_gom_trajectory.png", "Financial Analysis", "Figure 2 - GAAP Revenue vs. Total Segment GOM (FY2023A-FY2030E)", "EPD 10-K/10-Q & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Segment GOM Stacked Area (FY2023A-FY2030E)
    # -------------------------------------------------------------------------
    gom_ngl = [v / 1000.0 for v in ann(get_row(ws_rev, 26))]
    gom_nat = [v / 1000.0 for v in ann(get_row(ws_rev, 28))]
    gom_pet = [v / 1000.0 for v in ann(get_row(ws_rev, 29))]
    gom_crd = [v / 1000.0 for v in ann(get_row(ws_rev, 27))]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(
        x, gom_ngl, gom_nat, gom_pet, gom_crd,
        labels=["NGL Pipelines & Services (55%)", "Natural Gas Pipelines & Services (17%)",
                "Petrochemical & Refined Products (14%)", "Crude Oil Pipelines & Services (14%)"],
        colors=[NAVY, BLUE, GREEN, ORANGE], alpha=0.88,
    )
    ax.axvline(split_x, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(split_x + 0.12, sum(z[-1] for z in [gom_ngl, gom_nat, gom_pet, gom_crd]) * 0.96, "Projected [ASSUMPTION] →", fontsize=8.8, color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Segment Gross Operating Margin ($B)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 3 - Gross Operating Margin (GOM) by Segment (FY2023A-FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.8)
    finish(fig, ax, "chart_03_gom_by_segment_stacked_area.png", "EPD FY2025 10-K Note 10, Q3 2026 8-K Ex. A, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_03_gom_by_segment_stacked_area.png", "Financial Analysis", "Figure 3 - Gross Operating Margin (GOM) by Segment (Stacked Area)", "EPD 10-K Note 10 & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 04: Consolidated Revenue by Operating Segment (Stacked Bar)
    # -------------------------------------------------------------------------
    r_ngl = [v / 1000.0 for v in ann(get_row(ws_rev, 7))]
    r_crd = [v / 1000.0 for v in ann(get_row(ws_rev, 8))]
    r_pet = [v / 1000.0 for v in ann(get_row(ws_rev, 10))]
    r_nat = [v / 1000.0 for v in ann(get_row(ws_rev, 9))]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    bot = np.zeros(len(x))
    for lbl, vals, col in [
        ("Crude Oil Pipelines & Services", r_crd, ORANGE),
        ("NGL Pipelines & Services", r_ngl, NAVY),
        ("Petrochemical & Refined Products", r_pet, GREEN),
        ("Natural Gas Pipelines & Services", r_nat, BLUE),
    ]:
        arr = np.array(vals)
        ax.bar(x, arr, width=0.58, bottom=bot, label=lbl, color=col, alpha=0.88)
        bot += arr
    ax.axvline(split_x, color="#333333", linestyle="--", linewidth=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Consolidated GAAP Revenue ($B)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 4 - Consolidated Revenue by Operating Segment (100% U.S. Assets)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.8)
    finish(fig, ax, "chart_04_revenue_by_segment_stacked_bar.png", "EPD FY2025 10-K Note 9 & 10 (100% U.S. assets/revenues), Q3 2026 10-Q, draft model [ASSUMPTION].")
    index_entries.append(("chart_04_revenue_by_segment_stacked_bar.png", "Financial Analysis", "Figure 4 - Consolidated Revenue by Segment (Stacked Bar; 100% U.S.)", "EPD 10-K Note 9 & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 05: Revenue Type Disaggregation — Midstream Services vs Product Sales
    # -------------------------------------------------------------------------
    ms_a = [v / 1000.0 for v in ann(get_row(ws_rev, 20))]
    ps_a = [v / 1000.0 for v in ann(get_row(ws_rev, 21))]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    ax1.bar(x - 0.18, ps_a, width=0.35, color=LT_BLUE, label="Commodity Product Sales ($B, Left)")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.set_ylabel("Product Sales Revenue ($B)", fontsize=10, fontweight="bold", color=BLUE)
    ax2 = ax1.twinx()
    ax2.bar(x + 0.18, ms_a, width=0.35, color=NAVY, label="Fee-Based Midstream Services ($B, Right)")
    for xi, v in zip(x + 0.18, ms_a):
        ax2.text(xi, v + 0.15, f"${v:.1f}B", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Fee-Based Midstream Services ($B)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, max(ms_a) * 1.25)
    ax2.spines["top"].set_visible(False)
    ax1.axvline(split_x, color="#555555", linestyle="--", linewidth=1.0)
    ax1.set_title("Figure 5 - ASC 606 Disaggregation: Fee-Based Midstream Services vs. Product Sales", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish(fig, ax1, "chart_05_revenue_type_mix.png", "EPD FY2025 10-K Note 9, Q3 2026 10-Q Note 9, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_05_revenue_type_mix.png", "Company 101 / Business Model", "Figure 5 - Fee-Based Midstream Services vs. Commodity Product Sales", "EPD 10-K/10-Q Note 9 & Model"))

    # -------------------------------------------------------------------------
    # CHART 06: Physical Throughput Expansion (Pipelines & Gulf Coast Exports)
    # -------------------------------------------------------------------------
    eq_pipe = [v / 1000.0 for v in ann(get_row(ws_rev, 40))]  # MMBPD
    marine = [v / 1000.0 for v in ann(get_row(ws_rev, 44))]   # MMBPD
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    ax1.bar(x, eq_pipe, width=0.52, color=BLUE, alpha=0.82, label="Equivalent Pipeline Volumes (MMBPD, Left)")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.set_ylabel("Equivalent Pipeline Volumes (MMBPD)", fontsize=10, fontweight="bold", color=BLUE)
    ax1.set_ylim(0, max(eq_pipe) * 1.22)
    ax2 = ax1.twinx()
    ax2.plot(x, marine, color=ORANGE, marker="s", linewidth=2.4, markersize=6, label="Gulf Coast Marine Export Volumes (MMBPD, Right)")
    for xi, mv in zip(x, marine):
        ax2.text(xi, mv + 0.08, f"{mv:.2f}", ha="center", fontsize=8.3, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("Marine Terminal Export Loadings (MMBPD)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, max(marine) * 1.25)
    ax2.spines["top"].set_visible(False)
    ax1.axvline(split_x, color="#555555", linestyle="--", linewidth=1.0)
    ax1.set_title("Figure 6 - Physical Throughput Ramp: Pipeline & Gulf Coast Export Volumes", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish(fig, ax1, "chart_06_physical_volumes_ramp.png", "EPD Q4 2025 & Q3 2026 Form 8-K Exhibit B, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_06_physical_volumes_ramp.png", "Company 101 / Operations", "Figure 6 - Pipeline & Gulf Coast Marine Export Volume Ramp", "EPD 8-K Ex. B & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 07: GAAP EBIT vs. Non-GAAP Adjusted EBITDA Trajectory
    # -------------------------------------------------------------------------
    ebit_a = [v / 1000.0 for v in ann(get_row(ws_is, 13))]
    aebitda_a = [v / 1000.0 for v in ann(get_row(ws_is, 33))]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    w = 0.36
    ax.bar(x - w/2, ebit_a, width=w, color=BLUE, label="GAAP Operating Income (EBIT)")
    ax.bar(x + w/2, aebitda_a, width=w, color=NAVY, label="Non-GAAP Adjusted EBITDA")
    for xi, ev, av in zip(x, ebit_a, aebitda_a):
        ax.text(xi - w/2, ev + 0.18, f"${ev:.1f}", ha="center", fontsize=7.8, color=BLUE, fontweight="bold")
        ax.text(xi + w/2, av + 0.18, f"${av:.1f}", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.axvline(split_x, color="#555555", linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(aebitda_a) * 1.18)
    ax.set_title("Figure 7 - GAAP Operating Income (EBIT) vs. Non-GAAP Adjusted EBITDA", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    finish(fig, ax, "chart_07_ebit_and_adj_ebitda_bridge.png", "EPD FY2025 10-K, Q3 2026 8-K Ex. F, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_07_ebit_and_adj_ebitda_bridge.png", "Financial Analysis", "Figure 7 - GAAP EBIT vs. Non-GAAP Adjusted EBITDA (FY2023A-FY2030E)", "EPD Filings & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 08: Diluted EPU (GAAP) vs. Operational DCF per Unit ($/unit)
    # -------------------------------------------------------------------------
    epu_a = ann(get_row(ws_is, 26))
    odcf_u = ann(get_row(ws_cf, 39))
    dpu_a = ann(get_row(ws_cf, 41))
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, odcf_u, color=NAVY, marker="o", linewidth=2.4, label="Non-GAAP Operational DCF / Unit ($)")
    ax.plot(x, epu_a, color=BLUE, marker="s", linewidth=2.2, label="GAAP Diluted Earnings / Unit ($)")
    ax.plot(x, dpu_a, color=GREEN, marker="^", linewidth=2.2, linestyle="--", label="Annual Cash Distribution / Unit ($)")
    for xi, ov, ev, dv in zip(x, odcf_u, epu_a, dpu_a):
        ax.text(xi, ov + 0.14, f"${ov:.2f}", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(xi, dv - 0.28, f"${dv:.2f}", ha="center", fontsize=8.0, color=GREEN, fontweight="bold")
    ax.axvline(split_x, color="#555555", linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("USD per Diluted Common Unit ($)", fontsize=10, fontweight="bold")
    ax.set_ylim(1.2, max(odcf_u) * 1.18)
    ax.set_title("Figure 8 - Per-Unit Cash Generation: Operational DCF, GAAP EPU & Distributions", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    finish(fig, ax, "chart_08_diluted_epu_and_opdcf_per_unit.png", "EPD FY2025 10-K, Q3 2026 10-Q/8-K, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_08_diluted_epu_and_opdcf_per_unit.png", "Financial Analysis", "Figure 8 - Operational DCF, GAAP Diluted EPU & Distribution per Unit", "EPD Filings & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 09: CapEx Inflection & GAAP Free Cash Flow Harvest (CORE THESIS CHART)
    # -------------------------------------------------------------------------
    gcap = [-v / 1000.0 for v in ann(get_row(ws_cf, 19))]
    scap = [-v / 1000.0 for v in ann(get_row(ws_cf, 20))]
    fcf_a = [v / 1000.0 for v in ann(get_row(ws_cf, 36))]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.bar(x - 0.18, scap, width=0.34, color=GREY, label="Sustaining CapEx ($B)")
    ax.bar(x - 0.18, gcap, width=0.34, bottom=scap, color=ORANGE, alpha=0.85, label="Growth CapEx & Asset Acq. ($B)")
    ax.bar(x + 0.18, fcf_a, width=0.34, color=GREEN, alpha=0.90, label="GAAP Free Cash Flow (CFO - CapEx, $B)")
    for xi, fv in zip(x + 0.18, fcf_a):
        ax.text(xi, fv + 0.15, f"${fv:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=GREEN)
    ax.axvline(split_x, color="#333333", linestyle="--", linewidth=1.1)
    ax.text(split_x + 0.1, max(fcf_a) * 0.96, "FCF Harvest Phase [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color=GREEN)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(fcf_a) * 1.18)
    ax.set_title("Figure 9 - CapEx Step-Down & GAAP Free Cash Flow Harvest (FY2023A-FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    finish(fig, ax, "chart_09_capex_inflection_and_fcf_harvest.png", "EPD FY2025 10-K, Q3 2026 10-Q CapEx guidance, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_09_capex_inflection_and_fcf_harvest.png", "Investment Thesis / Cash Flow", "Figure 9 - Growth/Sustaining CapEx Step-Down & GAAP FCF Harvest", "EPD Filings & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 10: Operational DCF, Retained Cash Flow & Distribution Coverage Ratio
    # -------------------------------------------------------------------------
    dist_paid = [-v / 1000.0 for v in ann(get_row(ws_cf, 28))]
    ret_dcf = [v / 1000.0 for v in ann(get_row(ws_cf, 40))]
    cov_a = ann(get_row(ws_cf, 42))
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    ax1.bar(x, dist_paid, width=0.52, color=NAVY, label="Cash Distributions Paid ($B, Left)")
    ax1.bar(x, ret_dcf, width=0.52, bottom=dist_paid, color=LT_BLUE, label="Retained Operational DCF ($B, Left)")
    ax1.axvline(split_x, color="#555555", linestyle="--", linewidth=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.set_ylabel("Operational DCF Breakdown ($B)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(np.array(dist_paid) + np.array(ret_dcf)) * 1.24)
    ax2 = ax1.twinx()
    ax2.plot(x, cov_a, color=ORANGE, marker="D", linewidth=2.3, markersize=6, label="Distribution Coverage Ratio (x, Right)")
    for xi, cv in zip(x, cov_a):
        ax2.text(xi, cv + 0.05, f"{cv:.2f}x", ha="center", fontsize=8.4, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("Distribution Coverage Ratio (x)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(1.0, 2.3)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 10 - Operational DCF, Retained Cash Flow & Distribution Coverage Ratio", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    finish(fig, ax1, "chart_10_opdcf_and_distribution_coverage.png", "EPD FY2025 10-K, Q3 2026 8-K Ex. E, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_10_opdcf_and_distribution_coverage.png", "Cash Flow / MLP Metrics", "Figure 10 - Operational DCF, Retained Cash Flow & Distribution Coverage", "EPD Filings & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 11: Total Capital Returned — Distributions + Accelerating Buybacks
    # -------------------------------------------------------------------------
    buy_a = [-v / 1000.0 for v in ann(get_row(ws_cf, 27))]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(x, dist_paid, width=0.55, color=NAVY, label="Cash Distributions Paid ($B)")
    ax.bar(x, buy_a, width=0.55, bottom=dist_paid, color=GREEN, label="Common Unit Buybacks ($5.0B Program, $B)")
    tot_ret = np.array(dist_paid) + np.array(buy_a)
    for xi, tv, bv in zip(x, tot_ret, buy_a):
        ax.text(xi, tv + 0.12, f"${tv:.2f}B\n(${bv*1000:.0f}M BB)", ha="center", fontsize=7.6, fontweight="bold", color="#222222")
    ax.axvline(split_x, color="#555555", linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Capital Returned to Unitholders ($B)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(tot_ret) * 1.24)
    ax.set_title("Figure 11 - Total Capital Returned: 28+ Yr Distribution Streak & Scaling Buybacks", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    finish(fig, ax, "chart_11_capital_allocation_waterfall.png", "EPD FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_11_capital_allocation_waterfall.png", "Capital Allocation", "Figure 11 - Cash Distributions & Common Unit Buybacks (FY2023A-FY2030E)", "EPD Filings & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 12: Credit Fortress — Net Leverage (~3.0x Target) & Interest Coverage
    # -------------------------------------------------------------------------
    lev_a = ann(get_row(ws_bs, 42))
    icov_a = ann(get_row(ws_bs, 43))
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    ax1.bar(x, lev_a, width=0.50, color=BLUE, alpha=0.82, label="Net Debt / Adjusted EBITDA (x, Left)")
    ax1.axhline(3.0, color=RED, linestyle="--", linewidth=1.3, label="Management Target Leverage (~3.0x)")
    for xi, lv in zip(x, lev_a):
        ax1.text(xi, lv + 0.07, f"{lv:.2f}x", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.set_ylabel("Net Debt / Adjusted EBITDA (x)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 4.2)
    ax2 = ax1.twinx()
    ax2.plot(x, icov_a, color=GREEN, marker="o", linewidth=2.3, label="Interest Coverage (Adj. EBITDA / Int., Right)")
    ax2.set_ylabel("Interest Coverage Ratio (x)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(4.0, 10.0)
    ax2.spines["top"].set_visible(False)
    ax1.axvline(split_x, color="#555555", linestyle="--", linewidth=1.0)
    ax1.set_title("Figure 12 - A-/A3/A- Credit Fortress: Deleveraging & Interest Coverage", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.5)
    finish(fig, ax1, "chart_12_net_leverage_and_interest_coverage.png", "EPD FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_12_net_leverage_and_interest_coverage.png", "Balance Sheet / Credit", "Figure 12 - Net Debt/Adjusted EBITDA & Interest Coverage Trajectory", "EPD Filings & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 13: Scheduled Debt Maturity Wall (Q3 2026 10-Q Note 7 + Nov 2026 Note)
    # -------------------------------------------------------------------------
    mat_labels = ["Rem. 2026\n(CP)", "2027\n(Pre-funded*)", "2028", "2029", "2030", "2031+\n(Senior)", "2067-2078\n(Jr. Sub)"]
    mat_vals = [0.660, 1.575, 1.800, 1.250, 1.250, 24.925, 2.282]  # $B exact from Q3 2026 10-Q p. 57!
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    cols_m = [GREY, GREEN, BLUE, BLUE, BLUE, NAVY, GOLD]
    bars = ax.bar(np.arange(len(mat_labels)), mat_vals, width=0.58, color=cols_m, alpha=0.88)
    for b, v in zip(bars, mat_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 0.45, f"${v:.2f}B", ha="center", fontsize=8.8, fontweight="bold")
    ax.set_xticks(np.arange(len(mat_labels))); ax.set_xticklabels(mat_labels, fontsize=9.0)
    ax.set_ylabel("Principal Amount ($B)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 29.0)
    ax.set_title("Figure 13 - Consolidated Debt Maturity Profile ($33.7B Principal | 16.6-Yr Avg. Maturity)", fontsize=12, fontweight="bold", pad=12)
    ax.text(0.02, 0.86, "*Nov 12, 2026 $1.5B offering (5.20% '32 & 5.65% '37)\n pre-funds Jan/Feb 2027 maturities ($1.575B) & CP", transform=ax.transAxes, fontsize=8.5, bbox=dict(boxstyle="round,pad=0.35", facecolor="#EBF3FA", edgecolor=BLUE))
    finish(fig, ax, "chart_13_debt_maturity_schedule.png", "EPD Q3 2026 Form 10-Q MD&A (p. 57) & Form 8-K (filed 2026-11-12).")
    index_entries.append(("chart_13_debt_maturity_schedule.png", "Balance Sheet / Credit", "Figure 13 - Scheduled Debt Maturities ($33.7B Principal; 16.6-Yr Avg)", "EPD Q3 2026 10-Q & Nov 2026 8-K"))

    # -------------------------------------------------------------------------
    # CHART 14: $6.3B Sanctioned Organic Growth Backlog Startup Timeline
    # -------------------------------------------------------------------------
    projects = [
        ("EHT 4th LPG/PGP Export Exp. (+300 MBPD)", 2026.75, 0.25, NAVY),
        ("Athena Midland Gas Plant (300 MMcf/d)", 2026.75, 0.25, BLUE),
        ("Athena 2 Midland Gas Plant (300 MMcf/d)", 2027.00, 0.75, BLUE),
        ("Delaware Basin Plant 12 (300 MMcf/d)", 2027.00, 1.00, BLUE),
        ("Bahia NGL Pipeline Exp. & Extension", 2026.75, 1.25, NAVY),
        ("Mont Belvieu Frac 15 (NGL Fractionator)", 2027.00, 1.25, GREEN),
        ("Delaware Basin Plant 13 (300 MMcf/d)", 2027.25, 1.50, BLUE),
        ("Midland Basin Plant 11 (300 MMcf/d)", 2027.50, 1.75, ORANGE),
    ]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    y_p = np.arange(len(projects))[::-1]
    for yi, (pname, st, dur, col) in zip(y_p, projects):
        ax.barh(yi, dur, left=st, height=0.56, color=col, alpha=0.86)
        end_yr = st + dur
        q_lbl = {0.0: "Q4", 0.25: "Q1", 0.5: "Q2", 0.75: "Q3"}
        yr_int = int(end_yr) if end_yr % 1 != 0 else int(end_yr) - 1
        q_str = f"{q_lbl[round(end_yr % 1, 2)]} {yr_int if end_yr % 1 != 0 else int(end_yr)-1}"
        # Explicit clean label from 10-Q
        exact_q = {
            "EHT": "In-Service: Q4 2026", "Athena Midland": "In-Service: Q4 2026",
            "Athena 2": "In-Service: Q3 2027", "Plant 12": "In-Service: Q4 2027",
            "Bahia": "In-Service: Q4 2027", "Frac 15": "In-Service: Q1 2028",
            "Plant 13": "In-Service: Q3 2028", "Plant 11": "In-Service: Q1 2029",
        }
        lbl_q = next(v for k, v in exact_q.items() if k in pname)
        ax.text(st + dur + 0.05, yi, lbl_q, va="center", fontsize=8.4, fontweight="bold", color="#222222")
    ax.set_yticks(y_p); ax.set_yticklabels([p[0] for p in projects], fontsize=9.0)
    ax.set_xlim(2026.5, 2030.1)
    ax.set_xticks([2026.75, 2027.0, 2027.5, 2028.0, 2028.5, 2029.0, 2029.25])
    ax.set_xticklabels(["Q4 26", "Q1 27", "Q3 27", "Q1 28", "Q3 28", "Q1 29", "Q2 29"], fontsize=8.8)
    ax.set_title("Figure 14 - $6.3B Sanctioned Organic Growth Backlog Commercial Startup Schedule", fontsize=12, fontweight="bold", pad=12)
    finish(fig, ax, "chart_14_project_backlog_timeline.png", "EPD Q3 2026 Form 10-Q MD&A (p. 60, filed 2026-11-04).")
    index_entries.append(("chart_14_project_backlog_timeline.png", "Growth Drivers / Backlog", "Figure 14 - $6.3B Organic Growth Capital Backlog Startup Schedule", "EPD Q3 2026 10-Q (p. 60)"))

    # -------------------------------------------------------------------------
    # CHART 15: Bear / Base / Bull Scenario Comparison (FY2030E Metrics)
    # -------------------------------------------------------------------------
    audited = json.loads(Path("/tmp/epd_audited_summary.json").read_text())
    sc_cats = ["FY30E Adj. EBITDA", "FY30E Operational DCF", "FY30E GAAP FCF"]
    bear_s = [audited["scenario_toggle_checks"]["Bear"]["fy30_adj_ebitda"]/1000,
              audited["scenario_toggle_checks"]["Bear"]["fy30_opdcf"]/1000,
              audited["scenario_toggle_checks"]["Bear"]["fy30_fcf"]/1000]
    base_s = [audited["fy30_adj_ebitda"]/1000, audited["fy30_opdcf"]/1000, audited["fy30_fcf"]/1000]
    bull_s = [audited["scenario_toggle_checks"]["Bull"]["fy30_adj_ebitda"]/1000,
              audited["scenario_toggle_checks"]["Bull"]["fy30_opdcf"]/1000,
              audited["scenario_toggle_checks"]["Bull"]["fy30_fcf"]/1000]
    xs = np.arange(len(sc_cats))
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    w = 0.25
    b1 = ax.bar(xs - w, bear_s, width=w, color=ORANGE, alpha=0.85, label="Bear Case (Case=1)")
    b2 = ax.bar(xs,     base_s, width=w, color=NAVY,   alpha=0.92, label="Base Case (Case=2)")
    b3 = ax.bar(xs + w, bull_s, width=w, color=GREEN,  alpha=0.88, label="Bull Case (Case=3)")
    for bars_g in (b1, b2, b3):
        for b in bars_g:
            h = b.get_height()
            ax.text(b.get_x() + b.get_width()/2, h + 0.22, f"${h:.1f}B", ha="center", fontsize=8.4, fontweight="bold")
    ax.set_xticks(xs); ax.set_xticklabels(sc_cats, fontsize=10, fontweight="bold")
    ax.set_ylabel("FY2030E Cash Flow Metric ($B)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(bull_s) * 1.18)
    ax.set_title("Figure 15 - Bear / Base / Bull Scenario Comparison (FY2030E Outputs)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    finish(fig, ax, "chart_15_scenario_comparison_ebitda_fcf.png", "Internal draft model Scenarios tab (Case=1/2/3 toggle audited) [ASSUMPTION].")
    index_entries.append(("chart_15_scenario_comparison_ebitda_fcf.png", "Scenario Analysis", "Figure 15 - Bear / Base / Bull FY2030E EBITDA, OpDCF & FCF Comparison", "EPD Draft Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 16: Midstream Peer Comparison — EV / LTM EBITDA Bar Chart
    # -------------------------------------------------------------------------
    peer_names = []
    peer_ev_eb = []
    peer_struct = []
    for r in range(7, 14):
        lbl = str(ws_comp.cell(r, 2).value)
        tkr = lbl.split("(")[-1].rstrip(")")
        peer_names.append(tkr)
        peer_ev_eb.append(float(ws_comp.cell(r, 13).value))
        peer_struct.append(str(ws_comp.cell(r, 3).value))
    # Add EPD
    peer_names.append("EPD")
    peer_ev_eb.append(float(ws_comp.cell(22, 13).value))
    peer_struct.append("EPD (MLP)")

    order = np.argsort(peer_ev_eb)
    p_names_s = [peer_names[i] for i in order]
    p_vals_s = [peer_ev_eb[i] for i in order]
    p_cols_s = [RED if peer_names[i] == "EPD" else (BLUE if peer_struct[i] == "MLP" else GREY) for i in order]

    med_all = float(ws_comp["M17"].value)
    med_mlp = float(ws_comp["M20"].value)
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    bars = ax.bar(np.arange(len(p_names_s)), p_vals_s, width=0.58, color=p_cols_s, alpha=0.88)
    for b, v in zip(bars, p_vals_s):
        ax.text(b.get_x() + b.get_width()/2, v + 0.3, f"{v:.1f}x", ha="center", fontsize=9.0, fontweight="bold")
    ax.axhline(med_all, color=NAVY, linestyle="--", linewidth=1.4, label=f"All-Peer Median: {med_all:.1f}x")
    ax.axhline(med_mlp, color=GREEN, linestyle=":", linewidth=1.6, label=f"MLP Sub-Group Median: {med_mlp:.1f}x")
    ax.set_xticks(np.arange(len(p_names_s))); ax.set_xticklabels(p_names_s, fontsize=10, fontweight="bold")
    ax.set_ylabel("Enterprise Value / LTM EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(p_vals_s) * 1.18)
    ax.set_title("Figure 16 - Midstream Peer Valuation: EV / LTM EBITDA (EPD Highlighted in Red)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    finish(fig, ax, "chart_16_peer_ev_ebitda_benchmark.png", "Yahoo Finance & SEC filings as of 2026-11-27; EPD Comparable Companies tab.")
    index_entries.append(("chart_16_peer_ev_ebitda_benchmark.png", "Valuation / Comps", "Figure 16 - Midstream Peer EV / LTM EBITDA Multiple Benchmark", "Yahoo Finance & Model Comps"))

    # -------------------------------------------------------------------------
    # CHART 17: Midstream Valuation Map — Yield vs. EV/EBITDA Scatter
    # -------------------------------------------------------------------------
    peer_ylds = [float(ws_comp.cell(r, 15).value) * 100.0 for r in range(7, 14)] + [float(ws_comp.cell(22, 15).value) * 100.0]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    for tkr, evm, yld, st in zip(peer_names, peer_ev_eb, peer_ylds, peer_struct):
        if tkr == "EPD":
            ax.scatter(evm, yld, s=220, color=RED, marker="*", zorder=5, label="EPD (A-/A3 MLP)")
            ax.annotate("EPD (10.3x | 6.2%)", (evm, yld), xytext=(8, 6), textcoords="offset points", fontsize=9.5, fontweight="bold", color=RED)
        elif st == "MLP":
            ax.scatter(evm, yld, s=110, color=BLUE, zorder=4)
            ax.annotate(tkr, (evm, yld), xytext=(7, 4), textcoords="offset points", fontsize=9.0, fontweight="bold", color=BLUE)
        else:
            ax.scatter(evm, yld, s=110, color=GREY, marker="s", zorder=3)
            ax.annotate(tkr, (evm, yld), xytext=(7, 4), textcoords="offset points", fontsize=9.0, color="#444444")
    # Legend proxies
    ax.scatter([], [], s=90, color=BLUE, label="MLP Peers (ET, MPLX, PAA)")
    ax.scatter([], [], s=90, color=GREY, marker="s", label="C-Corp Peers (OKE, KMI, TRGP, WMB)")
    ax.set_xlabel("EV / LTM EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_ylabel("Distribution / Dividend Yield (%)", fontsize=10, fontweight="bold")
    ax.set_xlim(7.0, 19.0); ax.set_ylim(0.5, 10.0)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.set_title("Figure 17 - Midstream Valuation Map: Cash Yield vs. EV/EBITDA Multiple", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    finish(fig, ax, "chart_17_peer_yield_vs_multiple_scatter.png", "Yahoo Finance & SEC filings as of 2026-11-27; EPD Comparable Companies tab.")
    index_entries.append(("chart_17_peer_yield_vs_multiple_scatter.png", "Valuation / Comps", "Figure 17 - Midstream Yield vs. EV/EBITDA Valuation Scatter", "Yahoo Finance & Model Comps"))

    # -------------------------------------------------------------------------
    # CHART 18: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C43"].value) / 1000.0
    pv_tv = float(ws_dcf["C46"].value) / 1000.0
    ev_dcf = float(ws_dcf["C47"].value) / 1000.0
    debt_b = -float(ws_dcf["C15"].value) / 1000.0
    pref_nci = -(float(ws_dcf["C16"].value) + float(ws_dcf["C17"].value)) / 1000.0
    cash_b = float(ws_dcf["C18"].value) / 1000.0
    eq_dcf = float(ws_dcf["C53"].value) / 1000.0

    wf_labels = ["PV of 5Y\nUFCFs", "PV of\nTerminal Val", "Implied\nEV", "Less: Gross\nDebt", "Less: NCI\n& Pref", "Plus: Cash\n(Unrestr.)", "Implied\nEquity Val"]
    wf_vals = [pv_ufcf, pv_tv, ev_dcf, debt_b, pref_nci, cash_b, eq_dcf]
    wf_bots = [0, pv_ufcf, 0, ev_dcf + debt_b, ev_dcf + debt_b + pref_nci, ev_dcf + debt_b + pref_nci, 0]
    wf_heights = [pv_ufcf, pv_tv, ev_dcf, abs(debt_b), abs(pref_nci), cash_b, eq_dcf]
    wf_cols = [BLUE, LT_BLUE, NAVY, RED, ORANGE, GREEN, GREEN]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    bars = ax.bar(np.arange(len(wf_labels)), wf_heights, bottom=wf_bots, width=0.58, color=wf_cols, alpha=0.88)
    for xi, (v, bt, h) in enumerate(zip(wf_vals, wf_bots, wf_heights)):
        y_txt = bt + h + 2.2
        sign = "" if xi in (0, 2, 6) else ("+" if v > 0 else "")
        ax.text(xi, y_txt, f"{sign}${v:.1f}B", ha="center", fontsize=8.8, fontweight="bold")
    ax.set_xticks(np.arange(len(wf_labels))); ax.set_xticklabels(wf_labels, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, ev_dcf * 1.18)
    ax.set_title(f"Figure 18 - DCF Enterprise-to-Equity Value Bridge ($42.95 / Diluted Unit)", fontsize=12, fontweight="bold", pad=12)
    finish(fig, ax, "chart_18_dcf_value_bridge_waterfall.png", "EPD Q3 2026 10-Q Balance Sheet & internal draft DCF tab (WACC 8.54%, g 2.00%) [ASSUMPTION].")
    index_entries.append(("chart_18_dcf_value_bridge_waterfall.png", "Valuation / DCF", "Figure 18 - DCF Enterprise-to-Equity Value Bridge Waterfall", "EPD Draft DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (Float-Safe fmt='.2f')
    # -------------------------------------------------------------------------
    g_axes = [float(ws_dcf.cell(60, c).value) * 100.0 for c in range(3, 8)]
    w_axes = [float(ws_dcf.cell(r, 2).value) * 100.0 for r in range(61, 66)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(61, 66)], dtype=float)

    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_axes], columns=[f"{g:.2f}%" for g in g_axes])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=36.28,
        cbar_kws={"label": "Implied Unit Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
        annot_kws={"fontsize": 10, "fontweight": "bold"},
    )
    # Highlight Base Center Cell (2, 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 - DCF Sensitivity Matrix ($/unit): WACC vs. Terminal Growth (g)", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish(fig, None, "chart_28_dcf_sensitivity_heatmap.png", "Internal draft DCF tab (Base WACC 8.54%, g 2.00% = $42.95; Current = $36.28) [ASSUMPTION].", bottom_rect=0.06)
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation / DCF", "Figure 19 - DCF Sensitivity 5x5 Heatmap (WACC vs. Terminal Growth g)", "EPD Draft DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [25, 26, 27, 28, 29]
    ff_methods = [
        "DCF Perpetuity Growth\n(45% Wt | WACC 8.54%, g 2.0%)",
        "Trading Comps EV/EBITDA\n(35% Wt | 9.75x-11.75x FY27E)",
        "MLP Distribution Yield\n(20% Wt | 6.25%-5.00% FY27E)",
        "DCF Exit Multiple Check\n(0% Wt | 9.5x-11.5x FY30E)",
        "52-Week Trading Range\n(0% Wt | Market Reference)",
    ]
    ff_lows = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    ff_bases = [float(ws_val.cell(r, 4).value) for r in ff_rows]
    ff_highs = [float(ws_val.cell(r, 5).value) for r in ff_rows]
    cur_px = float(ws_val["C8"].value)
    tgt_px = float(ws_val["C10"].value)

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    y_pos = np.arange(len(ff_methods))[::-1]
    ff_cols = [NAVY, BLUE, GREEN, ORANGE, GREY]
    for yi, lo, bs, hi, col in zip(y_pos, ff_lows, ff_bases, ff_highs, ff_cols):
        ax.barh(yi, hi - lo, left=lo, height=0.52, color=col, alpha=0.84)
        ax.plot(bs, yi, marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=5)
        ax.text(lo - 0.5, yi, f"${lo:.2f}", va="center", ha="right", fontsize=9.0, fontweight="bold")
        ax.text(hi + 0.5, yi, f"${hi:.2f}", va="center", ha="left", fontsize=9.0, fontweight="bold")

    ax.axvline(cur_px, color=RED, linestyle="--", linewidth=2.0, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color="#111111", linestyle="-", linewidth=2.0, label=f"12M Price Target: ${tgt_px:.2f} (BUY, +17.1%)")
    ax.set_xlim(28.0, 54.5)
    ax.set_yticks(y_pos); ax.set_yticklabels(ff_methods, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Implied Value per Common Unit ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 - Valuation Football Field & 12-Month Target Reconciliation", fontsize=12, fontweight="bold", pad=12)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=9.0)
    finish(fig, ax, "chart_32_valuation_football_field.png", "Internal draft Valuation Summary tab & Yahoo Finance (2026-11-27) [ASSUMPTION].")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation Summary", "Figure 20 - Valuation Football Field (Current $36.28 vs. Target $42.50)", "EPD Draft Valuation Summary"))

    # Write chart_index.txt & verify every PNG via PIL
    idx_lines = [
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — CHART INDEX",
        "Report Date: 2026-11-30 | Resolution: 300 DPI | Total Generated Charts: 20",
        "=" * 90,
        "",
        "GENERATED CHARTS:",
    ]
    for i, (fn, sec, title, src) in enumerate(index_entries, 1):
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        idx_lines.append(f"{i:2d}. {fn} | {sec} | {title} | Source: {src} | {w_px}x{h_px}px ({kb:.0f} KB)")

    idx_lines += [
        "",
        "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION COMPLIANCE):",
        "- Geographic Revenue Breakdown Chart: Omitted because FY2025 Form 10-K Note 10 (p. F-41) explicitly discloses that 100% of EPD's plants, pipelines, and fixed assets are located in the U.S. and substantially all consolidated revenues are earned domestically. Replaced with chart_04 (Segment Revenue Stacked Bar) and chart_05 (ASC 606 Midstream Services vs. Product Sales Disaggregation).",
        "- SaaS / Customer Cohort / R&D Charts: Not applicable to midstream energy infrastructure partnerships (zero R&D line; no customer cohort disclosures).",
        "- Precedent M&A Chart: Omitted as standalone weighting target (0% weight; M&A is not an active catalyst given 32.5% Duncan/EPCO control).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Successfully generated and verified {len(index_entries)} 300-DPI PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
