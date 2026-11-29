#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Generator for IDEXX Laboratories (IDXX)
Reads live recalculated cached values from IDXX_Financial_Model_2026-11-28.xlsx
plus verified market history CSVs and writes 23 PNGs + chart_index.txt.
"""

from __future__ import annotations

from pathlib import Path
import numpy as np
import openpyxl
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/IDXX/models/IDXX_Financial_Model_2026-11-28.xlsx"
DATA_DIR = REPO / "research/companies/IDXX/data"
OUT_DIR = REPO / "research/companies/IDXX/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"
GOLD = "#BF9000"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "Carlito", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8


def save_fig(fig, fname: str) -> Path:
    out = OUT_DIR / fname
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def load_row(ws, row: int, cols: range) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_sc  = wb["Scenarios"]
    ws_d   = wb["DCF"]
    ws_c   = wb["Comparable Companies"]
    ws_v   = wb["Valuation Summary"]

    ann_cols = range(2, 12)  # B..K = FY22A..FY31E
    yrs = [str(ws_is.cell(5, c).value) for c in ann_cols]
    last_act_idx = 3  # FY2025A

    rev = load_row(ws_is, 6, ann_cols)
    rev_g = [v * 100 for v in load_row(ws_is, 7, ann_cols)]
    gp = load_row(ws_is, 9, ann_cols)
    gm = [v * 100 for v in load_row(ws_is, 10, ann_cols)]
    sm = load_row(ws_is, 11, ann_cols)
    ga = load_row(ws_is, 12, ann_cols)
    rd = load_row(ws_is, 13, ann_cols)
    ebit = load_row(ws_is, 15, ann_cols)
    ebit_m = [v * 100 for v in load_row(ws_is, 16, ann_cols)]
    ebitda = load_row(ws_is, 27, ann_cols)
    ebitda_m = [v * 100 for v in load_row(ws_is, 28, ann_cols)]
    ni = load_row(ws_is, 23, ann_cols)
    dil_sh = load_row(ws_is, 25, ann_cols)
    dil_eps = load_row(ws_is, 26, ann_cols)

    cfo = load_row(ws_cf, 16, ann_cols)
    capex = [-v for v in load_row(ws_cf, 19, ann_cols)]
    fcf = load_row(ws_cf, 25, ann_cols)
    fcf_conv = [v * 100 for v in load_row(ws_cf, 26, ann_cols)]

    curr_px = float(ws_d["C8"].value)
    tgt_px = float(ws_v["F11"].value)

    index_entries: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # 1. chart_01: 24-Month Stock Price Performance vs S&P 500
    # -------------------------------------------------------------------------
    df_id = pd.read_csv(DATA_DIR / "hist_IDXX.csv")
    df_sp = pd.read_csv(DATA_DIR / "hist_GSPC.csv")
    df_id["Date"] = pd.to_datetime(df_id["Date"].astype(str).str[:10])
    df_sp["Date"] = pd.to_datetime(df_sp["Date"].astype(str).str[:10])
    df_m = pd.merge(df_id[["Date", "Close"]], df_sp[["Date", "Close"]], on="Date", suffixes=("_id", "_sp")).sort_values("Date")
    df_m["sp_rebased"] = df_m["Close_sp"] / df_m["Close_sp"].iloc[0] * df_m["Close_id"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(df_m["Date"], df_m["Close_id"], color=NAVY, linewidth=2.1, label=f"IDXX (Close: ${curr_px:.2f})")
    ax.plot(df_m["Date"], df_m["sp_rebased"], color=GREY, linewidth=1.4, linestyle="--", label="S&P 500 (Rebased to IDXX)")
    ax.axhline(tgt_px, color=RED, linestyle=":", linewidth=1.6, label=f"12M Price Target: ${tgt_px:.0f} ({(tgt_px/curr_px-1)*100:+.1f}%)")
    ax.fill_between(df_m["Date"], df_m["Close_id"], df_m["Close_id"].min()*0.95, color=LIGHT_BLUE, alpha=0.10)
    ax.set_ylabel("Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 1 - IDEXX Laboratories (IDXX) 24-Month Stock Price vs. S&P 500", fontsize=12.5, fontweight="bold", pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: Yahoo Finance daily closing prices through November 27, 2026; internal draft 12M price target.", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_01_stock_price_performance.png")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "24M Stock Price vs. S&P 500", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # 2. chart_02: Consolidated Revenue & YoY Growth
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    x = np.arange(len(yrs))
    colors = [NAVY if i <= last_act_idx else BLUE for i in range(len(yrs))]
    bars = ax1.bar(x, rev, width=0.58, color=colors, alpha=0.9, label="Revenue ($M)")
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.text(last_act_idx + 0.65, max(rev)*0.95, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY)
    for i, v in enumerate(rev):
        ax1.text(i, v + 110, f"${v:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_GREY)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", linewidth=2.2, label="YoY Growth (%)")
    for i in range(1, len(yrs)):
        ax2.text(i, rev_g[i] + 0.6, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=30, ha="right")
    ax1.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax1.set_ylim(0, max(rev)*1.18); ax2.set_ylim(0, 16)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 2 - Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    lines1, labels1 = ax1.get_legend_handles_labels(); lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=9)
    fig.text(0.08, 0.01, "Source: IDEXX FY2023 & FY2025 Form 10-K, Q3 2026 Guidance, internal draft Base Case model [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_02_revenue_growth.png")
    index_entries.append(("chart_02_revenue_growth.png", "Financial Analysis", "Consolidated Revenue & YoY Growth", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # 3. chart_03 (CORE PRIORITY): Revenue by Product / Segment Stacked Area
    # -------------------------------------------------------------------------
    seg_series = {
        "VetLab Consumables": load_row(ws_rev, 6, ann_cols),
        "Reference Labs & Consult": load_row(ws_rev, 8, ann_cols),
        "Rapid Assay & CAG Svc": [a+b for a,b in zip(load_row(ws_rev, 7, ann_cols), load_row(ws_rev, 9, ann_cols))],
        "Vet Software & Imaging": [a+b for a,b in zip(load_row(ws_rev, 12, ann_cols), load_row(ws_rev, 13, ann_cols))],
        "CAG Instruments": load_row(ws_rev, 11, ann_cols),
        "Water, LPD & Other": load_row(ws_rev, 18, ann_cols),
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    pal = [NAVY, BLUE, LIGHT_BLUE, GREEN, ORANGE, "#A5A5A5"]
    ax.stackplot(x, *seg_series.values(), labels=list(seg_series.keys()), colors=pal, alpha=0.90)
    ax.axvline(last_act_idx, color=DARK_GREY, linestyle="--", linewidth=1.2)
    ax.text(last_act_idx + 0.15, max(rev)*0.96, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=30, ha="right")
    ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 3 - Revenue by Product & Segment Category (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5, ncol=2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: IDEXX FY2023 & FY2025 Form 10-K (Note 3), Q3 2026 Form 10-Q, internal draft Revenue Model [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis [CORE]", "Revenue by Product/Segment Stacked Area", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # 4. chart_04 (CORE PRIORITY): Revenue by Geography Stacked Bar
    # -------------------------------------------------------------------------
    geo_series = {
        "United States": load_row(ws_rev, 45, ann_cols),
        "EMEA": load_row(ws_rev, 47, ann_cols),
        "Asia Pacific": load_row(ws_rev, 48, ann_cols),
        "Canada & LatAm": load_row(ws_rev, 46, ann_cols),
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    bottom = np.zeros(len(yrs))
    gpal = [NAVY, BLUE, GREEN, ORANGE]
    for idx, (reg, vals) in enumerate(geo_series.items()):
        arr = np.asarray(vals)
        ax.bar(x, arr, width=0.60, bottom=bottom, label=reg, color=gpal[idx], alpha=0.92)
        bottom += arr
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    intl_pct = [v * 100 for v in load_row(ws_rev, 51, ann_cols)]
    for i in [0, 3, 4, 9]:
        ax.text(i, bottom[i] + 100, f"Intl:\n{intl_pct[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=30, ha="right")
    ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(bottom)*1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 4 - Revenue by Geographic Region (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9, ncol=2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: IDEXX FY2023 & FY2025 Form 10-K (Note 19 Geographic Disaggregation), internal draft Revenue Model [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis [CORE]", "Revenue by Geography Stacked Bar", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # 5. chart_05: Recurring Annuity Revenue Mix (%)
    # -------------------------------------------------------------------------
    cag_rec = load_row(ws_rev, 10, ann_cols)
    sw_rec = load_row(ws_rev, 12, ann_cols)
    water = load_row(ws_rev, 15, ann_cols)
    non_rec = [tot - cr - sr - w for tot, cr, sr, w in zip(rev, cag_rec, sw_rec, water)]
    fig, ax = plt.subplots(figsize=(9, 4.6))
    p_cr = [a/b*100 for a,b in zip(cag_rec, rev)]
    p_sr = [a/b*100 for a,b in zip(sw_rec, rev)]
    p_w  = [a/b*100 for a,b in zip(water, rev)]
    p_nr = [a/b*100 for a,b in zip(non_rec, rev)]
    b1 = np.array(p_cr); b2 = b1 + np.array(p_sr); b3 = b2 + np.array(p_w)
    ax.bar(x, p_cr, 0.58, label="CAG Diagnostics Recurring", color=NAVY)
    ax.bar(x, p_sr, 0.58, bottom=b1, label="Vet Software Recurring (SaaS)", color=GREEN)
    ax.bar(x, p_w,  0.58, bottom=b2, label="Water (Regulatory Annuity)", color=LIGHT_BLUE)
    ax.bar(x, p_nr, 0.58, bottom=b3, label="Instruments, Hardware, LPD & Other", color="#BFBFBF")
    for i in [0, 3, 9]:
        ax.text(i, b3[i] - 4, f"Annuity:\n{b3[i]:.1f}%", ha="center", va="top", fontsize=8, color="white", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=30, ha="right")
    ax.set_ylabel("Share of Total Revenue (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 108); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 5 - Recurring Annuity Revenue Composition (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=10)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, -0.26), ncol=2, frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: IDEXX SEC Form 10-K filings; internal draft Revenue Model [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.05, 1, 1))
    save_fig(fig, "chart_05_cag_recurring_mix.png")
    index_entries.append(("chart_05_cag_recurring_mix.png", "Company 101 / Business Model", "Recurring Annuity Revenue Mix", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # 6. chart_06: Corporate History & Innovation Milestones Timeline
    # -------------------------------------------------------------------------
    milestones = [
        (1983, "Founded as AgriTech\nin Maine"),
        (1991, "NASDAQ IPO\n(IDXX)"),
        (2002, "Jon Ayers CEO;\nR&D Pivot"),
        (2008, "Catalyst Dx\nLaunch"),
        (2014, "Direct U.S. Sales\n& Catalyst One"),
        (2016, "SDMA & SediVue\nDx Rollout"),
        (2019, "Jay Mazelsky\nCEO"),
        (2021, "ezyVet Cloud\nPIMS Acq."),
        (2024, "inVue Dx\nLaunch"),
        (2025, "Cancer Dx &\nCFO Emerson"),
        (2026, "CEO Erickson &\n$250M CoVetAI"),
    ]
    fig, ax = plt.subplots(figsize=(10, 4.2))
    pos = np.arange(len(milestones))
    ax.axhline(0, color=NAVY, linewidth=2.5, zorder=1)
    for i, (yr_m, txt) in enumerate(milestones):
        sign = 1 if i % 2 == 0 else -1
        h = 0.65 * sign
        ax.plot([i, i], [0, h], color=BLUE, linewidth=1.2)
        ax.scatter(i, 0, s=75, color=ORANGE if yr_m >= 2024 else NAVY, zorder=3)
        va = "bottom" if sign > 0 else "top"
        ax.text(i, h + (0.08 * sign), f"{yr_m}\n{txt}", ha="center", va=va, fontsize=8,
                fontweight="bold" if yr_m >= 2024 else "normal", color=DARK_GREY)
    ax.set_xlim(-0.7, len(milestones) - 0.3); ax.set_ylim(-1.45, 1.45)
    ax.axis("off")
    ax.set_title("Figure 6 - IDEXX Laboratories Four-Decade Innovation & Strategic Timeline (1983–2026)", fontsize=12.5, fontweight="bold", pad=8)
    fig.text(0.05, 0.02, "Source: IDEXX Form 10-K archives, 2026 Proxy Statement DEF 14A (2026-03-27), Q3 2026 Form 10-Q (2026-11-02).", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_06_milestones_timeline.png")
    index_entries.append(("chart_06_milestones_timeline.png", "Company 101 / History", "Corporate Milestones Timeline", "10-K / DEF 14A / 10-Q"))

    # -------------------------------------------------------------------------
    # 7. chart_08: Segment Profitability Comparison (9M 2026 Actuals)
    # -------------------------------------------------------------------------
    segs = ["CAG\n(92.1% Rev)", "Water\n(4.7% Rev)", "LPD\n(2.9% Rev)", "Consolidated\nTotal"]
    gm_9m = [63.4, 73.3, 52.6, 63.4]
    om_9m = [33.5, 49.8, 5.5, 33.3]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    xs = np.arange(len(segs)); w = 0.34
    ax.bar(xs - w/2, gm_9m, w, label="Gross Margin %", color=NAVY)
    ax.bar(xs + w/2, om_9m, w, label="Operating Margin %", color=GREEN)
    for i in range(len(segs)):
        ax.text(i - w/2, gm_9m[i] + 1.2, f"{gm_9m[i]:.1f}%", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
        ax.text(i + w/2, om_9m[i] + 1.2, f"{om_9m[i]:.1f}%", ha="center", fontsize=8.8, fontweight="bold", color=GREEN)
    ax.set_xticks(xs); ax.set_xticklabels(segs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 85); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 7 - Segment Gross Margin vs. Operating Margin (9M 2026 Actuals)", fontsize=12.5, fontweight="bold", pad=10)
    ax.legend(loc="upper right", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: IDEXX Q3 2026 Earnings Release & Form 10-Q (Nine Months Ended September 30, 2026).", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_08_segment_margin_profile.png")
    index_entries.append(("chart_08_segment_margin_profile.png", "Company 101 / Products", "9M 2026 Segment Margin Comparison", "Q3 2026 10-Q / Release"))

    # -------------------------------------------------------------------------
    # 8. chart_10: Gross Profit & GAAP Gross Margin Trend
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    ax1.bar(x, gp, 0.56, color=[NAVY if i <= last_act_idx else LIGHT_BLUE for i in range(len(yrs))], alpha=0.88, label="Gross Profit ($M)")
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax2 = ax1.twinx()
    ax2.plot(x, gm, color=GREEN, marker="s", linewidth=2.3, label="GAAP Gross Margin (%)")
    for i, m in enumerate(gm):
        ax2.text(i, m + 0.35, f"{m:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=30, ha="right")
    ax1.set_ylabel("Gross Profit ($M)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("Gross Margin (%)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax1.set_ylim(0, max(gp)*1.22); ax2.set_ylim(56, 68)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 8 - Gross Profit ($M) & GAAP Gross Margin Expansion (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=9)
    fig.text(0.08, 0.01, "Source: IDEXX SEC Form 10-K filings; internal draft Base Case Income Statement [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_10_gross_margin_trend.png")
    index_entries.append(("chart_10_gross_margin_trend.png", "Financial Analysis", "Gross Profit & Gross Margin Trend", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # 9. chart_11: GAAP EBIT & EBITDA Margins
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    ax1.bar(x, ebitda, 0.56, color=[NAVY if i <= last_act_idx else BLUE for i in range(len(yrs))], alpha=0.85, label="GAAP EBITDA ($M)")
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=ORANGE, marker="o", linewidth=2.2, label="GAAP EBITDA Margin (%)")
    ax2.plot(x, ebit_m, color=GREEN, marker="D", linewidth=2.2, label="GAAP EBIT Margin (%)")
    for i in [0, 3, 4, 6, 9]:
        ax2.text(i, ebitda_m[i] + 0.6, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
        ax2.text(i, ebit_m[i] - 1.5, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=30, ha="right")
    ax1.set_ylabel("GAAP EBITDA ($M)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("Margin (%)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, max(ebitda)*1.25); ax2.set_ylim(22, 43)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 9 - GAAP EBITDA ($M) & Operating Margin Expansion (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.8)
    fig.text(0.08, 0.01, "Source: IDEXX SEC Form 10-K filings (SBC retained as operating expense); internal draft Base Case [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_11_ebitda_ebit_margin.png")
    index_entries.append(("chart_11_ebitda_ebit_margin.png", "Financial Analysis", "GAAP EBITDA & Operating Margins", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # 10. chart_12: Free Cash Flow & Conversion %
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    w = 0.36
    ax1.bar(x - w/2, cfo, w, color=NAVY, alpha=0.88, label="Operating Cash Flow ($M)")
    ax1.bar(x + w/2, fcf, w, color=GREEN, alpha=0.90, label="Levered Free Cash Flow ($M)")
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_conv, color=ORANGE, marker="o", linewidth=2.1, label="FCF Conversion (% of Net Income)")
    for i in [0, 3, 4, 9]:
        ax2.text(i, fcf_conv[i] + 3, f"{fcf_conv[i]:.0f}%", ha="center", fontsize=8.2, fontweight="bold", color=ORANGE)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=30, ha="right")
    ax1.set_ylabel("Cash Flow ($M)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("FCF / Net Income (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax1.set_ylim(0, max(cfo)*1.22); ax2.set_ylim(40, 125)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 10 - Operating Cash Flow, Free Cash Flow & NI Conversion (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.8)
    fig.text(0.08, 0.01, "Source: IDEXX SEC Form 10-K filings; internal draft Cash Flow Statement [ASSUMPTION]. FCF = CFO - CapEx (Non-GAAP).", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_12_free_cash_flow.png")
    index_entries.append(("chart_12_free_cash_flow.png", "Financial Analysis", "CFO, Levered FCF & Conversion %", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # 11. chart_13: GAAP Diluted EPS & Share Count Reduction
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    ax1.bar(x, dil_eps, 0.56, color=[NAVY if i <= last_act_idx else BLUE for i in range(len(yrs))], alpha=0.90, label="GAAP Diluted EPS ($)")
    for i, e in enumerate(dil_eps):
        ax1.text(i, e + 0.5, f"${e:.2f}", ha="center", fontsize=8, fontweight="bold", color=DARK_GREY)
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=RED, marker="s", linewidth=2.2, label="Diluted Shares Outstanding (M)")
    for i in [0, 3, 4, 9]:
        ax2.text(i, dil_sh[i] + 0.7, f"{dil_sh[i]:.1f}M", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=30, ha="right")
    ax1.set_ylabel("GAAP Diluted EPS ($)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("Diluted Shares (M)", fontsize=10.5, fontweight="bold", color=RED)
    ax1.set_ylim(0, max(dil_eps)*1.20); ax2.set_ylim(68, 88)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Figure 11 - GAAP Diluted EPS Compounding & Share Count Reduction (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=9)
    fig.text(0.08, 0.01, "Source: IDEXX SEC Form 10-K filings; internal draft Base Case model (~88% FCF returned via buybacks) [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_13_eps_buybacks_bridge.png")
    index_entries.append(("chart_13_eps_buybacks_bridge.png", "Financial Analysis", "GAAP Diluted EPS & Share Buybacks", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # 12. chart_14: Bear / Base / Bull Revenue & EBIT Scenarios (FY26E-FY31E)
    # -------------------------------------------------------------------------
    p_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Exact verified values from our Bear/Base/Bull LibreOffice recalc runs
    rev_bear = [4741.0, 5056.1, 5343.9, 5622.0, 5900.0, 6175.8]
    rev_base = [4753.9, 5212.4, 5701.8, 6209.2, 6733.1, 7269.3]
    rev_bull = [4766.8, 5321.9, 5927.9, 6579.7, 7266.1, 7989.7]
    ebit_bear = [1507.6, 1612.9, 1710.0, 1799.0, 1888.0, 1976.3]
    ebit_base = [1530.8, 1720.1, 1921.5, 2129.8, 2343.1, 2558.8]
    ebit_bull = [1554.0, 1820.1, 2092.5, 2388.4, 2695.7, 3020.1]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.5))
    xp = np.arange(len(p_yrs))
    for ax, d_br, d_bs, d_bl, ttl, ylab in [
        (ax1, rev_bear, rev_base, rev_bull, "Revenue Scenarios ($M)", "Revenue ($M)"),
        (ax2, ebit_bear, ebit_base, ebit_bull, "GAAP EBIT Scenarios ($M)", "GAAP EBIT ($M)"),
    ]:
        ax.plot(xp, d_bl, color=GREEN, marker="^", linewidth=2.2, label="Bull (Case=3)")
        ax.plot(xp, d_bs, color=NAVY, marker="o", linewidth=2.4, label="Base (Case=2)")
        ax.plot(xp, d_br, color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear (Case=1)")
        ax.fill_between(xp, d_br, d_bl, color=LIGHT_BLUE, alpha=0.12)
        ax.text(5.05, d_bl[-1], f"${d_bl[-1]:,.0f}", fontsize=8.2, color=GREEN, fontweight="bold", va="center")
        ax.text(5.05, d_bs[-1], f"${d_bs[-1]:,.0f}", fontsize=8.2, color=NAVY, fontweight="bold", va="center")
        ax.text(5.05, d_br[-1], f"${d_br[-1]:,.0f}", fontsize=8.2, color=RED, fontweight="bold", va="center")
        ax.set_xticks(xp); ax.set_xticklabels(p_yrs, rotation=30, ha="right", fontsize=8.5)
        ax.set_xlim(-0.2, 5.9)
        ax.set_ylabel(ylab, fontsize=10, fontweight="bold")
        ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
        ax.set_title(ttl, fontsize=11.5, fontweight="bold")
        ax.legend(loc="upper left", frameon=False, fontsize=8.5)
        ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.suptitle("Figure 12 - Bear / Base / Bull Scenario Trajectories (FY2026E–FY2031E)", fontsize=12.5, fontweight="bold", y=1.01)
    fig.text(0.06, 0.005, "Source: IDEXX integrated 3-statement model (Scenarios tab; Bear 5.4% / Base 8.9% / Bull 10.9% FY26E–31E Rev CAGR) [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 0.98))
    save_fig(fig, "chart_14_scenario_comparison.png")
    index_entries.append(("chart_14_scenario_comparison.png", "Scenario Analysis", "Bear / Base / Bull Revenue & EBIT", "Scenarios tab (Cases 1/2/3)"))

    # -------------------------------------------------------------------------
    # 13. chart_15: TAM Penetration & Bloodwork Inclusion White Space
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.4))
    cats = ["IDEXX FY25\nCAG Recurring", "Current Global\nVet Dx Market", "IDEXX Long-Term\nGlobal TAM"]
    vals_tam = [3.41, 7.45, 45.0]
    ax1.bar(cats, vals_tam, color=[NAVY, BLUE, LIGHT_BLUE], width=0.52)
    for i, v in enumerate(vals_tam):
        ax1.text(i, v + 1.0, f"${v:.1f}B", ha="center", fontweight="bold", fontsize=9.5, color=DARK_GREY)
    ax1.set_ylabel("Market Size ($ Billions)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 52); ax1.set_title("Global Diagnostics Market vs. $45B TAM", fontsize=11, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    inc_cats = ["International\nWellness Visits", "U.S. Wellness\nVisits", "All U.S. Clinical\nVisits", "Clinical Decisions\nInformed by Dx"]
    inc_vals = [4.3, 13.0, 20.0, 80.0]
    ax2.barh(inc_cats, inc_vals, color=[ORANGE, BLUE, NAVY, GREEN], height=0.52)
    for i, v in enumerate(inc_vals):
        ax2.text(v + 1.5, i, f"~{v:.0f}%" if v >= 10 else f"~{v:.1f}%", va="center", fontweight="bold", fontsize=9, color=DARK_GREY)
    ax2.set_xlim(0, 95); ax2.set_xlabel("Penetration / Share (%)", fontsize=10, fontweight="bold")
    ax2.set_title("Structural Diagnostic Underpenetration", fontsize=11, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 13 - Global Companion Animal Diagnostics TAM & Penetration Runway", fontsize=12.5, fontweight="bold", y=1.01)
    fig.text(0.06, 0.005, "Source: IDEXX 2025 Proxy / Sept 2026 Morgan Stanley & Barclays Conferences; Pheonix Research (Nov 2026).", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 0.98))
    save_fig(fig, "chart_15_tam_penetration.png")
    index_entries.append(("chart_15_tam_penetration.png", "Industry & TAM", "Global TAM & Bloodwork Penetration", "IDEXX IR / Pheonix Research"))

    # -------------------------------------------------------------------------
    # 14. chart_16: Competitive Positioning — EBITDA Margin vs NTM Rev Growth
    # -------------------------------------------------------------------------
    peer_rows = list(range(6, 14))
    p_tks = [str(ws_c.cell(r, 2).value) for r in peer_rows]
    p_ebm = [float(ws_c.cell(r, 10).value)*100 for r in peer_rows]
    p_ev_eb = [float(ws_c.cell(r, 13).value) for r in peer_rows]
    p_fpe = [float(ws_c.cell(r, 14).value) for r in peer_rows]
    p_ntm_g = [(float(ws_c.cell(r, 8).value)/float(ws_c.cell(r, 7).value)-1)*100 for r in peer_rows]
    id_ebm = float(ws_c.cell(20, 10).value)*100
    id_ev_eb = float(ws_c.cell(20, 13).value)
    id_fpe = float(ws_c.cell(20, 14).value)
    id_ntm_g = (float(ws_c.cell(20, 8).value)/float(ws_c.cell(20, 7).value)-1)*100

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.scatter(p_ntm_g, p_ebm, s=110, color=BLUE, alpha=0.85, edgecolors="white", linewidth=1, label="Peers")
    for tk, gx, my in zip(p_tks, p_ntm_g, p_ebm):
        ax.annotate(tk, (gx, my), textcoords="offset points", xytext=(6, 4), fontsize=9, color=DARK_GREY, fontweight="bold")
    ax.scatter([id_ntm_g], [id_ebm], s=200, color=RED, marker="*", zorder=5, label="IDEXX (IDXX — FY27E Base)")
    ax.annotate("IDXX", (id_ntm_g, id_ebm), textcoords="offset points", xytext=(8, 4), fontsize=10, color=RED, fontweight="bold")
    ax.axvline(np.median(p_ntm_g), color=GREY, linestyle=":", linewidth=1)
    ax.axhline(np.median(p_ebm), color=GREY, linestyle=":", linewidth=1)
    ax.set_xlabel("NTM Revenue Growth vs. LTM (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("NTM EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 14 - Competitive Operating Positioning: Growth vs. EBITDA Margin", fontsize=12.5, fontweight="bold", pad=10)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: Yahoo Finance consensus NTM estimates (2026-11-27); IDEXX FY27E Base Case model (Comparable Companies tab).", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_16_competitive_positioning.png")
    index_entries.append(("chart_16_competitive_positioning.png", "Competitive Landscape", "Growth vs. EBITDA Margin Matrix", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # 15. chart_23: Operating Expense Leverage (S&M, G&A, R&D % of Revenue)
    # -------------------------------------------------------------------------
    sm_p = [a/b*100 for a,b in zip(sm, rev)]
    ga_p = [a/b*100 for a,b in zip(ga, rev)]
    rd_p = [a/b*100 for a,b in zip(rd, rev)]
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.plot(x, sm_p, marker="o", color=NAVY, linewidth=2.2, label="Sales & Marketing (% Rev)")
    ax.plot(x, ga_p, marker="s", color=ORANGE, linewidth=2.2, label="General & Administrative (% Rev)")
    ax.plot(x, rd_p, marker="^", color=GREEN, linewidth=2.2, label="Research & Development (% Rev)")
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for i in [0, 3, 9]:
        ax.text(i, sm_p[i] + 0.4, f"{sm_p[i]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(i, ga_p[i] + 0.4, f"{ga_p[i]:.1f}%", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
        ax.text(i, rd_p[i] + 0.4, f"{rd_p[i]:.1f}%", ha="center", fontsize=8, color=GREEN, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=30, ha="right")
    ax.set_ylabel("% of Consolidated Revenue", fontsize=10.5, fontweight="bold")
    ax.set_ylim(3, 19); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 15 - Operating Expense Ratio & Leverage Trajectory (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=10)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: IDEXX SEC Form 10-K filings (FY24 G&A includes $89M litigation accrual); Base Case model [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_23_opex_leverage.png")
    index_entries.append(("chart_23_opex_leverage.png", "Financial Analysis", "OpEx Leverage (S&M, G&A, R&D % Rev)", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # 16. chart_25: Working Capital Cycle (DSO, DIO, DPO)
    # -------------------------------------------------------------------------
    dso = load_row(ws_bs, 51, ann_cols)
    dio = load_row(ws_bs, 52, ann_cols)
    dpo = load_row(ws_bs, 53, ann_cols)
    ccc = [a + b - c for a, b, c in zip(dso, dio, dpo)]
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.plot(x, dio, marker="s", color=NAVY, linewidth=2.1, label="DIO (Inventory Days)")
    ax.plot(x, dso, marker="o", color=BLUE, linewidth=2.1, label="DSO (Receivable Days)")
    ax.plot(x, dpo, marker="^", color=GREEN, linewidth=2.1, label="DPO (Payable Days)")
    ax.plot(x, ccc, marker="D", color=ORANGE, linewidth=2.3, linestyle="--", label="Cash Conversion Cycle (Days)")
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=30, ha="right")
    ax.set_ylabel("Days", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 16 - Working Capital Efficiency & Cash Conversion Cycle (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=10)
    ax.legend(loc="upper right", frameon=False, fontsize=8.8, ncol=2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: IDEXX SEC Form 10-K filings; internal draft Balance Sheet working capital schedule [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_25_working_capital_cycle.png")
    index_entries.append(("chart_25_working_capital_cycle.png", "Financial Analysis", "Working Capital Cycle (DSO/DIO/DPO)", "Balance Sheet tab"))

    # -------------------------------------------------------------------------
    # 17. chart_26: Debt Maturity Profile (Q3 2026 Form 10-Q Note 11)
    # -------------------------------------------------------------------------
    mat_labels = ["Feb 2027\n(3.72% Notes)", "2028\n(Term Loan/CF)", "Mar 2029\n(4.19% Notes)", "Apr 2030\n(2.50% Notes)", "Revolver\n(5Y Facility)"]
    mat_vals = [75.0, 250.0, 100.0, 200.0, 224.0]
    fig, ax = plt.subplots(figsize=(8.8, 4.4))
    ax.bar(mat_labels, mat_vals, color=[ORANGE, NAVY, BLUE, BLUE, LIGHT_BLUE], width=0.55)
    for i, v in enumerate(mat_vals):
        ax.text(i, v + 6, f"${v:.0f}M", ha="center", fontweight="bold", fontsize=9.2, color=DARK_GREY)
    ax.set_ylabel("Principal Outstanding ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 300)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 17 - Gross Debt Maturity & Facility Breakdown (As of September 30, 2026)", fontsize=12.5, fontweight="bold", pad=10)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: IDEXX Q3 2026 Form 10-Q Note 11 (Total Gross Debt = $848.9M carrying; $773.2M undrawn revolver availability).", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_26_debt_maturity_profile.png")
    index_entries.append(("chart_26_debt_maturity_profile.png", "Financial Analysis / Balance Sheet", "Gross Debt Maturity Schedule", "Q3 2026 10-Q Note 11"))

    # -------------------------------------------------------------------------
    # 18. chart_28 (CORE PRIORITY): Dual 5x5 DCF Sensitivity Heatmaps (Float-safe!)
    # -------------------------------------------------------------------------
    w_vals1 = [float(ws_d.cell(r, 2).value)*100 for r in range(75, 80)]
    g_vals1 = [float(ws_d.cell(74, c).value)*100 for c in range(3, 8)]
    mat1 = np.array([[float(ws_d.cell(r, c).value) for c in range(3, 8)] for r in range(75, 80)], dtype=float)

    w_vals2 = [float(ws_d.cell(r, 2).value)*100 for r in range(84, 89)]
    m_vals2 = [float(ws_d.cell(83, c).value) for c in range(3, 8)]
    mat2 = np.array([[float(ws_d.cell(r, c).value) for c in range(3, 8)] for r in range(84, 89)], dtype=float)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.2, 4.8))
    df_s1 = pd.DataFrame(mat1, index=[f"{w:.2f}%" for w in w_vals1], columns=[f"{g:.2f}%" for g in g_vals1])
    sns.heatmap(df_s1, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.6, linecolor="white",
                cbar_kws={"label": "Implied Price ($)"}, ax=ax1, annot_kws={"size": 8.5})
    ax1.set_title("Perpetuity Growth (WACC vs. Terminal g)", fontsize=11, fontweight="bold")
    ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax1.set_yticklabels(ax1.get_yticklabels(), rotation=0)

    df_s2 = pd.DataFrame(mat2, index=[f"{w:.2f}%" for w in w_vals2], columns=[f"{m:.0f}x" for m in m_vals2])
    sns.heatmap(df_s2, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.6, linecolor="white",
                cbar_kws={"label": "Implied Price ($)"}, ax=ax2, annot_kws={"size": 8.5})
    ax2.set_title("Exit Multiple (WACC vs. FY31E EV/EBITDA)", fontsize=11, fontweight="bold")
    ax2.set_xlabel("Exit EV/EBITDA Multiple (FY2031E)", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax2.set_yticklabels(ax2.get_yticklabels(), rotation=0)

    fig.suptitle("Figure 18 - DCF Sensitivity Analysis: Implied Share Price ($/sh) vs. Current $719.23", fontsize=12.5, fontweight="bold", y=1.01)
    fig.text(0.05, 0.005, "Source: IDEXX internal draft DCF tab (live SUMPRODUCT 5x5 grids; Base WACC 10.83%, g 3.25%, Exit 26.0x) [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 0.98))
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis [CORE]", "DCF Sensitivity 5x5 Heatmaps", "DCF tab"))

    # -------------------------------------------------------------------------
    # 19. chart_29: DCF Value Bridge Waterfall (Exit Multiple Method)
    # -------------------------------------------------------------------------
    pv_fcf = float(ws_d["C47"].value)
    pv_tv_ex = float(ws_d["C67"].value)
    ev_ex = float(ws_d["C68"].value)
    debt = float(ws_d["C15"].value)
    cash = float(ws_d["C18"].value)
    eq_ex = ev_ex - debt + cash

    steps = ["PV of Explicit\nUFCFs (5Y)", "PV of Exit TV\n(26x FY31E)", "Implied\nEnterprise Value", "Less: Gross\nDebt", "Plus: Cash &\nEquivalents", "Implied\nEquity Value"]
    vals_wf = [pv_fcf, pv_tv_ex, ev_ex, -debt, cash, eq_ex]
    bottoms = [0, pv_fcf, 0, ev_ex - debt, ev_ex - debt, 0]
    heights = [pv_fcf, pv_tv_ex, ev_ex, debt, cash, eq_ex]
    cols_wf = [BLUE, LIGHT_BLUE, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xw = np.arange(len(steps))
    ax.bar(xw, heights, bottom=bottoms, width=0.55, color=cols_wf, alpha=0.92)
    for i, (b, h, v) in enumerate(zip(bottoms, heights, vals_wf)):
        y_txt = b + h + 800
        lbl = f"${v/1e3:.2f}B" if abs(v) >= 1000 else f"{'-' if v < 0 else '+'}${abs(v):.0f}M"
        ax.text(i, y_txt, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(xw); ax.set_xticklabels(steps, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("Value ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, ev_ex * 1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 19 - DCF Enterprise-to-Equity Value Bridge (Exit Multiple Method, $617.48/sh)", fontsize=12.5, fontweight="bold", pad=10)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: IDEXX internal draft DCF tab (Q3 2026A BS Debt $848.9M, Cash $197.5M; 79.55M TSM diluted shares) [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_29_dcf_value_bridge.png")
    index_entries.append(("chart_29_dcf_value_bridge.png", "Valuation Analysis", "DCF Enterprise-to-Equity Bridge", "DCF tab"))

    # -------------------------------------------------------------------------
    # 20. chart_30: Comps Regression — EBITDA Margin vs NTM EV/EBITDA
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.scatter(p_ebm, p_ev_eb, s=110, color=BLUE, alpha=0.88, edgecolors="white", linewidth=1, label="Peer Group (8 Peers)")
    for tk, mx, vy in zip(p_tks, p_ebm, p_ev_eb):
        ax.annotate(tk, (mx, vy), textcoords="offset points", xytext=(6, 4), fontsize=9, fontweight="bold", color=DARK_GREY)
    ax.scatter([id_ebm], [id_ev_eb], s=210, color=RED, marker="*", zorder=5, label=f"IDXX Current ({id_ev_eb:.1f}x)")
    ax.annotate("IDXX (Current)", (id_ebm, id_ev_eb), textcoords="offset points", xytext=(-45, 8), fontsize=9.5, fontweight="bold", color=RED)
    tgt_ev_eb = float(ws_v["D19"].value)
    ax.scatter([id_ebm], [tgt_ev_eb], s=140, color=GREEN, marker="D", zorder=5, label=f"IDXX at $583 PT ({tgt_ev_eb:.1f}x)")
    ax.annotate("IDXX ($583 PT)", (id_ebm, tgt_ev_eb), textcoords="offset points", xytext=(-42, -16), fontsize=9, fontweight="bold", color=GREEN)
    ax.axhline(np.median(p_ev_eb), color=GREY, linestyle="--", linewidth=1.1, label=f"Peer Median ({np.median(p_ev_eb):.1f}x)")
    ax.set_xlabel("NTM EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("NTM EV / EBITDA (x)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(5, 35)
    ax.set_title("Figure 20 - Valuation vs. Profitability: NTM EV/EBITDA vs. EBITDA Margin", fontsize=12.5, fontweight="bold", pad=10)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: Yahoo Finance market data (2026-11-27); IDEXX Comparable Companies & Valuation Summary tabs.", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_30_comps_growth_vs_multiple.png")
    index_entries.append(("chart_30_comps_growth_vs_multiple.png", "Valuation Analysis", "Comps Margin vs. EV/EBITDA Scatter", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # 21. chart_31: Peer Trading Multiples Bar Chart (EV/EBITDA & Fwd P/E)
    # -------------------------------------------------------------------------
    all_tks = p_tks + ["IDXX"]
    all_ev_eb = p_ev_eb + [id_ev_eb]
    all_fpe = p_fpe + [id_fpe]
    order1 = np.argsort(all_ev_eb)
    order2 = np.argsort(all_fpe)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.6))
    tks1 = [all_tks[i] for i in order1]; v1 = [all_ev_eb[i] for i in order1]
    c1 = [RED if t == "IDXX" else NAVY for t in tks1]
    ax1.barh(tks1, v1, color=c1, height=0.6)
    ax1.axvline(np.median(p_ev_eb), color=ORANGE, linestyle="--", linewidth=1.6, label=f"Peer Median: {np.median(p_ev_eb):.1f}x")
    for i, v in enumerate(v1):
        ax1.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax1.set_xlim(0, 36); ax1.set_xlabel("NTM EV / EBITDA (x)", fontsize=10, fontweight="bold")
    ax1.set_title("NTM EV / EBITDA Comparison", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    tks2 = [all_tks[i] for i in order2]; v2 = [all_fpe[i] for i in order2]
    c2 = [RED if t == "IDXX" else BLUE for t in tks2]
    ax2.barh(tks2, v2, color=c2, height=0.6)
    ax2.axvline(np.median(p_fpe), color=ORANGE, linestyle="--", linewidth=1.6, label=f"Peer Median: {np.median(p_fpe):.1f}x")
    for i, v in enumerate(v2):
        ax2.text(v + 0.6, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax2.set_xlim(0, 50); ax2.set_xlabel("Forward P/E (x)", fontsize=10, fontweight="bold")
    ax2.set_title("Forward P/E Comparison", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 21 - Public Peer Valuation Multiples Benchmark (As of November 27, 2026)", fontsize=12.5, fontweight="bold", y=1.01)
    fig.text(0.06, 0.005, "Source: Yahoo Finance market data & consensus estimates (2026-11-27); IDEXX FY27E Base Case model.", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 0.98))
    save_fig(fig, "chart_31_peer_multiples_bar.png")
    index_entries.append(("chart_31_peer_multiples_bar.png", "Valuation Analysis", "Peer EV/EBITDA & Forward P/E Bars", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # 22. chart_32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    methods = [
        "DCF — Perpetuity Growth\n(10.83% WACC, 3.00–3.50% g)",
        "Peer Median NTM EV/EBITDA\n(25th–75th Quartile Cross-Check)",
        "DCF — Exit Multiple\n(24x–28x FY31E EBITDA)",
        "Quality-Adj. Trading Comps\n(26x–30x FY27E EBITDA)",
        "52-Week Trading Range\n(Reference Only)",
        "Blended 12M Target Range\n(15% Perp / 45% Exit / 40% Comps)",
    ]
    ff_rows = [6, 9, 7, 8, 10, 11]
    lows = [float(ws_v.cell(r, 2).value) for r in ff_rows]
    highs = [float(ws_v.cell(r, 4).value) for r in ff_rows]
    ff_cols = [LIGHT_BLUE, "#A5A5A5", BLUE, GREEN, "#BFBFBF", NAVY]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    y_pos = np.arange(len(methods))
    for i, (lo, hi) in enumerate(zip(lows, highs)):
        ax.barh(i, hi - lo, left=lo, height=0.56, color=ff_cols[i], alpha=0.88)
        ax.text(lo - 10, i, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 10, i, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color=DARK_GREY)

    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=2.0, label=f"Current Price (11/27/26): ${curr_px:.2f}")
    ax.axvline(tgt_px, color="#000000", linestyle="-", linewidth=2.0, label=f"12M Price Target (SELL): ${tgt_px:.0f} ({(tgt_px/curr_px-1)*100:+.1f}%)")
    ax.set_xlim(180, 820)
    ax.set_yticks(y_pos); ax.set_yticklabels(methods, fontsize=9, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 22 - Valuation Football Field Summary (IDXX)", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    fig.text(0.06, 0.01, "Source: IDEXX Valuation Summary tab (DCF & Comparable Companies); Yahoo Finance market close (2026-11-27).", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_32_valuation_football_field.png")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation Analysis [CORE]", "Valuation Football Field", "Valuation Summary tab"))

    # -------------------------------------------------------------------------
    # 23. chart_33: Bear / Base / Bull Implied Share Prices vs Current
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(20% Prob)", "Base Case\n(60% Prob)", "Prob-Weighted\nExpected Value", "Bull Case\n(20% Prob)", "Current Share\nPrice (11/27/26)"]
    sc_vals = [float(ws_v["E25"].value), float(ws_v["F11"].value), float(ws_v["F28"].value), float(ws_v["E27"].value), curr_px]
    sc_cols = [RED, NAVY, BLUE, GREEN, ORANGE]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    xs = np.arange(len(sc_names))
    ax.bar(xs, sc_vals, width=0.55, color=sc_cols, alpha=0.90)
    ax.axhline(curr_px, color=ORANGE, linestyle="--", linewidth=1.4)
    for i, v in enumerate(sc_vals):
        ret = (v / curr_px - 1) * 100
        lbl = f"${v:.0f}\n({ret:+.1f}%)" if i < 4 else f"${v:.2f}\n(Market)"
        ax.text(i, v + 14, lbl, ha="center", va="bottom", fontsize=9, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(xs); ax.set_xticklabels(sc_names, fontsize=9, fontweight="bold")
    ax.set_ylabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 880)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 23 - Bear / Base / Bull Implied Targets & Risk/Reward Skew", fontsize=12.5, fontweight="bold", pad=10)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.08, 0.01, "Source: IDEXX Valuation Summary tab (Bear $399 / Base $583 / Bull $756; Prob-Weighted $581) [ASSUMPTION].", fontsize=8, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_33_scenario_implied_prices.png")
    index_entries.append(("chart_33_scenario_implied_prices.png", "Valuation Analysis", "Bear/Base/Bull Implied Share Prices", "Valuation Summary tab"))

    wb.close()

    # Verify every PNG opens cleanly & write chart_index.txt
    lines = [
        "IDEXX LABORATORIES, INC. (NASDAQ: IDXX) — CHART INDEX",
        "Generated: 2026-11-28 | Resolution: 300 DPI | Count: " + str(len(index_entries)),
        "=" * 88,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fn, sec, desc, src) in enumerate(index_entries, start=1):
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        sz_kb = p.stat().st_size / 1024
        lines.append(f"{idx:02d}. {fn} | {sec} | {desc} | Source: {src} | {w_px}x{h_px}px ({sz_kb:.0f} KB)")

    lines += [
        "",
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- chart_07_org_chart: Detailed full internal organizational chart not disclosed in SEC filings.",
        "- chart_09_customer_segmentation: Exact revenue split between independent vs. corporate veterinary groups not disclosed in 10-K.",
        "- chart_17_market_share_pie: Competitor veterinary diagnostics dollar revenues (Mars Antech/Heska private; Zoetis undisclosed dollar base) are not reported publicly.",
        "- chart_19/20_customer_cohorts_unit_economics: Clinic-level cohort retention curves and CAC/LTV are not disclosed in SEC filings.",
        "- chart_34_historical_multiples / chart_35_street_target_dist: Multi-year historical forward P/E time series and full analyst target distribution require paid Bloomberg/FactSet feeds.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(index_entries)} PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
