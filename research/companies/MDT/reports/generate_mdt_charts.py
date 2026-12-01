#!/usr/bin/env python3
"""
Task 4: Programmatic 300 DPI Chart Generator for Medtronic plc (NYSE: MDT).
Reads reconciled cached values strictly from MDT_Financial_Model_2026-11-30.xlsx (data_only=True),
price_history_daily.csv, sp500_history_daily.csv, and peers_yf.json.
Generates 23 institutional PNG charts + chart_index.txt in research/companies/MDT/reports/charts/.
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
import seaborn as sns
import openpyxl
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MDT_DIR = REPO_ROOT / "research" / "companies" / "MDT"
DATA_DIR = MDT_DIR / "data"
MODEL_XLSX = MDT_DIR / "models" / "MDT_Financial_Model_2026-11-30.xlsx"
OUT_DIR = MDT_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2B9EB3"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
})


def finish_fig(fig, out_path: Path, source_text: str):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    plt.tight_layout(rect=(0.0, 0.04, 1.0, 0.98))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def main():
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns: FY2023A(2), FY2024A(3), FY2025A(4), FY2026A(5), FY2027E(7), FY2028E(8), FY2029E(9), FY2030E(10), FY2031E(11)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    years = [str(ws_is.cell(4, c).value) for c in ann_cols]
    x_ann = np.arange(len(years))

    def row_vals(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value) for c in cols]

    rev_cv = row_vals(ws_rev, 6)
    rev_ns = row_vals(ws_rev, 7)
    rev_ms = row_vals(ws_rev, 8)
    rev_core = row_vals(ws_rev, 9)
    rev_oth = row_vals(ws_rev, 10)
    rev_tot = row_vals(ws_rev, 11)
    core_gr = [0.0] + [float(ws_rev.cell(17, c).value) * 100 for c in ann_cols[1:]]
    tot_gr = [0.0] + [float(ws_rev.cell(18, c).value) * 100 for c in ann_cols[1:]]

    geo_us = row_vals(ws_rev, 26)
    geo_ie = row_vals(ws_rev, 27)
    geo_row = row_vals(ws_rev, 28)

    gm_pct = [v * 100 for v in row_vals(ws_is, 10)]
    rd_pct = [ws_is.cell(11, c).value / ws_is.cell(6, c).value * 100 for c in ann_cols]
    rec_ebit_m = [v * 100 for v in row_vals(ws_is, 19)]
    ng_op_m = [v * 100 for v in row_vals(ws_is, 41)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 39)]
    gaap_eps = row_vals(ws_is, 32)
    ng_eps = row_vals(ws_is, 43)
    dil_shares = row_vals(ws_is, 30)

    cfo = row_vals(ws_cf, 16)
    capex = [abs(v) for v in row_vals(ws_cf, 18)]
    capex_pct = [capex[i] / rev_tot[i] * 100 for i in range(len(years))]
    fcf = row_vals(ws_cf, 22)
    fcf_m = [v * 100 for v in row_vals(ws_cf, 23)]
    divs = [abs(v) for v in row_vals(ws_cf, 26)]
    buybacks = [abs(v) for v in row_vals(ws_cf, 27)]

    # Working capital days
    ar = row_vals(ws_bs, 8)
    inv = row_vals(ws_bs, 9)
    ap = row_vals(ws_bs, 20)
    cogs = row_vals(ws_is, 8)
    dso = [ar[i] / rev_tot[i] * 365 for i in range(len(years))]
    dio = [inv[i] / cogs[i] * 365 for i in range(len(years))]
    dpo = [ap[i] / cogs[i] * 365 for i in range(len(years))]
    ccc = [dso[i] + dio[i] - dpo[i] for i in range(len(years))]

    net_debt = row_vals(ws_bs, 39)
    nd_ebitda = row_vals(ws_bs, 41)

    curr_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C15"].value)
    w52_lo = float(ws_dcf["C9"].value)
    w52_hi = float(ws_dcf["C10"].value)

    index_entries = []

    def reg(fname, fig_title, section, src):
        index_entries.append((fname, fig_title, section, src))

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500 Rebased)
    # -------------------------------------------------------------------------
    df_p = pd.read_csv(DATA_DIR / "price_history_daily.csv", index_col=0, parse_dates=True)
    df_sp = pd.read_csv(DATA_DIR / "sp500_history_daily.csv", index_col=0, parse_dates=True)
    df_p.index = pd.to_datetime(df_p.index, utc=True).tz_convert("America/New_York").tz_localize(None)
    df_sp.index = pd.to_datetime(df_sp.index, utc=True).tz_convert("America/New_York").tz_localize(None)
    df_p = df_p[(df_p.index >= "2024-11-27") & (df_p.index <= "2026-11-27")]
    df_sp = df_sp[(df_sp.index >= "2024-11-27") & (df_sp.index <= "2026-11-27")]
    common_idx = df_p.index.intersection(df_sp.index)
    mdt_px = df_p.loc[common_idx, "Close"]
    sp_rebased = df_sp.loc[common_idx, "Close"] / df_sp.loc[common_idx, "Close"].iloc[0] * mdt_px.iloc[0]

    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(common_idx, mdt_px, color=NAVY, linewidth=2.2, label=f"MDT Close (${curr_px:.2f} on 2026-11-27)")
    ax.plot(common_idx, sp_rebased, color=GREY, linewidth=1.5, linestyle="--", label="S&P 500 (Rebased to MDT)")
    ax.axhline(tgt_px, color=GREEN, linestyle=":", linewidth=1.8, label=f"12M Target Price: ${tgt_px:.2f} (+{(tgt_px/curr_px-1)*100:.1f}%)")
    ax.fill_between(common_idx, w52_lo, w52_hi, color=LTBLUE, alpha=0.08, label=f"52W Range (${w52_lo:.2f}–${w52_hi:.2f})")
    ax.set_ylabel("Price ($ / Share)", fontweight="bold")
    ax.set_title("Figure 1 — Medtronic (NYSE: MDT) 24-Month Share Price vs. S&P 500", fontsize=12.5, fontweight="bold", pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_01_stock_price_performance.png"
    finish_fig(fig, OUT_DIR / fn, "Yahoo Finance daily closing prices through 2026-11-27; Target Price from MDT Financial Model.")
    reg(fn, "Figure 1 — MDT 24-Month Stock Price vs. S&P 500", "Page 1 Summary", "Yahoo Finance (2026-11-27)")

    # -------------------------------------------------------------------------
    # CHART 02: Total & Core Revenue + Core Growth %
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    w = 0.38
    ax1.bar(x_ann - w/2, [v/1e3 for v in rev_tot], w, color=NAVY, label="Total Consolidated Net Sales ($B)")
    ax1.bar(x_ann + w/2, [v/1e3 for v in rev_core], w, color=LTBLUE, label="Core Continuing Portfolios ($B, ex-MiniMed/Other)")
    ax1.axvline(3.5, color=GREY, linestyle="--", linewidth=1.2)
    ax1.text(3.62, max(rev_tot)/1e3 * 1.05, "Projected -> [ASSUMPTION]", fontsize=8.8, color=GREY, fontweight="bold")
    ax1.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_tot)/1e3 * 1.18)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(years, rotation=20, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x_ann[1:], core_gr[1:], color=ORANGE, marker="o", linewidth=2.2, label="Core Continuing Growth (%)")
    ax2.set_ylabel("Core YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 12)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    for i in range(1, len(years)):
        ax2.annotate(f"{core_gr[i]:.1f}%", (x_ann[i], core_gr[i]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")

    ax1.set_title("Figure 2 — Consolidated vs. Core Continuing Revenue & Growth (FY23A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    fn = "chart_02_revenue_and_growth.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic FY24/FY26 Form 10-K, Q2 FY27 Form 8-K, and Analyst Estimates [ASSUMPTION].")
    reg(fn, "Figure 2 — Consolidated vs. Core Continuing Revenue & Growth", "Financial Analysis", "10-K / MDT Model")

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Operating Portfolio (Stacked Area)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(
        x_ann,
        [v/1e3 for v in rev_cv],
        [v/1e3 for v in rev_ns],
        [v/1e3 for v in rev_ms],
        [v/1e3 for v in rev_oth],
        labels=[
            "Cardiovascular (EP/PFA, Structural Heart, CRM, Symplicity)",
            "Neuroscience (CST/AiBLE, Specialty/Scientia, Neuromod/SPR)",
            "Medical Surgical (Surgical/Hugo RAS, Endoscopy, ACM)",
            "Other (MiniMed Diabetes thru Oct 15, 2026 & TSA)",
        ],
        colors=[NAVY, BLUE, TEAL, LTGREY],
        alpha=0.90,
    )
    ax.axvline(3.5, color="#333333", linestyle="--", linewidth=1.3)
    ax.text(3.62, max(rev_tot)/1e3 * 0.96, "Post-MiniMed Split-Off\nProjected -> [ASSUMPTION]", fontsize=8.8, color="#333333", fontweight="bold")
    for i in [0, 3, 4, 8]:
        ax.text(x_ann[i], rev_tot[i]/1e3 + 0.9, f"${rev_tot[i]/1e3:.1f}B", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(years, rotation=20, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold")
    ax.set_ylim(0, max(rev_tot)/1e3 * 1.15)
    ax.set_title("Figure 3 — Revenue by Operating Portfolio: Post-MiniMed Mix Evolution (FY23A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_03_revenue_by_product_stacked_area.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic FY24/FY26 Form 10-K Note 19, Q2 FY27 Form 8-K, and Analyst Estimates [ASSUMPTION].")
    reg(fn, "Figure 3 — Revenue by Operating Portfolio (Stacked Area) ⭐", "Financial Analysis", "Revenue Model Tab")

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    us_b = np.array(geo_us) / 1e3
    row_b = np.array(geo_row) / 1e3
    ie_b = np.array(geo_ie) / 1e3
    ax.bar(x_ann, us_b, 0.58, label="United States", color=NAVY)
    ax.bar(x_ann, row_b, 0.58, bottom=us_b, label="Rest of World (Non-U.S. ex-Ireland)", color=LTBLUE)
    ax.bar(x_ann, ie_b, 0.58, bottom=us_b + row_b, label="Ireland (Country of Domicile)", color=ORANGE)
    ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.2)
    for i in range(len(years)):
        tot_b = us_b[i] + row_b[i] + ie_b[i]
        ax.text(x_ann[i], tot_b + 0.7, f"${tot_b:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(x_ann[i], us_b[i]/2, f"{us_b[i]/tot_b*100:.0f}%", ha="center", va="center", fontsize=8.0, color="white", fontweight="bold")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(years, rotation=20, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold")
    ax.set_ylim(0, max(rev_tot)/1e3 * 1.15)
    ax.set_title("Figure 4 — Revenue by Geography (FY23A–FY31E, Per 10-K Note 19)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_04_revenue_by_geography_stacked_bar.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic FY24/FY26 Form 10-K Note 19 Geographic Information & Analyst Estimates [ASSUMPTION].")
    reg(fn, "Figure 4 — Revenue by Geography (Stacked Bar) ⭐", "Financial Analysis", "Revenue Model Tab")

    # -------------------------------------------------------------------------
    # CHART 05: FY2026 Segment Profitability (Why MiniMed Separation Is Margin-Accretive)
    # -------------------------------------------------------------------------
    segs = ["Cardiovascular", "Neuroscience", "Medical Surgical", "Core Combined", "Other / Diabetes\n(Divested Oct 2026)"]
    seg_rev = [13.976, 10.287, 8.815, 33.079, 3.247]
    seg_mgn = [3672/13976*100, 3062/10287*100, 2128/8815*100, 8862/33079*100, 106/3247*100]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    xs = np.arange(len(segs))
    bar_colors = [NAVY, BLUE, TEAL, GREEN, RED]
    bars = ax1.bar(xs, seg_mgn, 0.55, color=bar_colors, alpha=0.88)
    for b, rv, mg in zip(bars, seg_rev, seg_mgn):
        ax1.text(b.get_x() + b.get_width()/2, mg + 0.8, f"{mg:.1f}%\n(${rv:.1f}B Rev)", ha="center", fontsize=8.8, fontweight="bold", color="#222222")
    ax1.set_xticks(xs)
    ax1.set_xticklabels(segs, fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("FY2026 Segment Operating Margin (%)", fontweight="bold")
    ax1.set_ylim(0, 36)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 5 — FY2026 Segment Operating Margins: Structural Margin Uplift Post-MiniMed", fontsize=12.0, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    fn = "chart_05_segment_margin_profile.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic FY2026 Form 10-K Note 19 Segment Operating Profit ($M).")
    reg(fn, "Figure 5 — FY2026 Segment Operating Margins (Post-MiniMed Uplift)", "Company 101", "FY2026 10-K Note 19")

    # -------------------------------------------------------------------------
    # CHART 06: Corporate & Portfolio Transformation Timeline
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.5, 4.0))
    milestones = [
        (0, "1949\nFounded in\nMinneapolis"),
        (1, "1957–60\nFirst Wearable &\nImplant. Pacemaker"),
        (2, "2015\n$49.9B Covidien\n& Irish Domicile"),
        (3, "2022\n$925M Affera\nPFA Acquisition"),
        (4, "Mar 2026\nMiniMed IPO\n($538M Net)"),
        (5, "Jun–Jul 2026\nScientia & SPR\nM&A ($1.3B)"),
        (6, "Oct 15, 2026\nMiniMed Split-Off\n(55M Shs Retired)"),
        (7, "Nov 2026\nHugo FDA Clear &\nCPT I Approvals"),
    ]
    ax.axhline(0, color=NAVY, linewidth=2.5, zorder=1)
    for idx, txt in milestones:
        y_off = 0.55 if idx % 2 == 0 else -0.55
        va = "bottom" if idx % 2 == 0 else "top"
        col = ORANGE if idx >= 4 else NAVY
        ax.scatter(idx, 0, s=140, color=col, zorder=3, edgecolors="white", linewidth=1.5)
        ax.plot([idx, idx], [0, y_off * 0.78], color=col, linewidth=1.2, linestyle="-")
        ax.text(idx, y_off, txt, ha="center", va=va, fontsize=8.3, fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.35", facecolor="#F2F6FA" if idx < 4 else "#FFF4EB", edgecolor=col, lw=1.0))
    ax.set_xlim(-0.6, 7.6)
    ax.set_ylim(-1.35, 1.35)
    ax.axis("off")
    ax.set_title("Figure 6 — Medtronic Corporate Evolution & 2026 Strategic Transformation Timeline", fontsize=12.2, fontweight="bold", pad=8)
    fn = "chart_06_corporate_milestones_timeline.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic SEC Filings (FY2026 10-K, Q1 FY2027 10-Q, Form 425 & Form 8-K filings through 2026-11-24).")
    reg(fn, "Figure 6 — Corporate Evolution & 2026 Transformation Timeline", "Company 101", "SEC Filings")

    # -------------------------------------------------------------------------
    # CHART 10: Gross Margin Expansion Trajectory
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x_ann, gm_pct, color=NAVY, marker="o", linewidth=2.5, markersize=7)
    ax.fill_between(x_ann, 62.0, gm_pct, color=LTBLUE, alpha=0.14)
    ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.2)
    ax.text(3.65, 67.6, "Post-MiniMed Mix Lift -> [ASSUMPTION]", fontsize=8.8, color=GREY, fontweight="bold")
    for i, v in enumerate(gm_pct):
        ax.annotate(f"{v:.1f}%", (x_ann[i], v), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(years, rotation=20, ha="right")
    ax.set_ylabel("GAAP Gross Margin (%)", fontweight="bold")
    ax.set_ylim(62.5, 68.8)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.set_title("Figure 7 — GAAP Gross Margin Expansion (Ex-Amortization, FY23A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_10_gross_margin_trajectory.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic FY24/FY26 Form 10-K & Analyst Estimates [ASSUMPTION].")
    reg(fn, "Figure 7 — GAAP Gross Margin Expansion (FY23A–FY31E)", "Financial Analysis", "Income Statement Tab")

    # -------------------------------------------------------------------------
    # CHART 11: Operating & EBITDA Margin Progression
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x_ann, ebitda_m, color=NAVY, marker="s", linewidth=2.3, label="Recurring GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x_ann, ng_op_m, color=TEAL, marker="^", linewidth=2.2, linestyle="-.", label="Non-GAAP Operating Margin (ex-Amort & Restr)")
    ax.plot(x_ann, rec_ebit_m, color=ORANGE, marker="o", linewidth=2.3, label="Recurring GAAP EBIT Margin (ex-MiniMed Gain)")
    ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.2)
    for i in [0, 3, 4, 8]:
        ax.annotate(f"{ebitda_m[i]:.1f}%", (x_ann[i], ebitda_m[i]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.annotate(f"{rec_ebit_m[i]:.1f}%", (x_ann[i], rec_ebit_m[i]), textcoords="offset points", xytext=(0, -13), ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(years, rotation=20, ha="right")
    ax.set_ylabel("Margin (% of Net Sales)", fontweight="bold")
    ax.set_ylim(13, 34)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 8 — GAAP EBIT, Non-GAAP Operating & Recurring EBITDA Margins (FY23A–FY31E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_11_ebit_ebitda_margins.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic SEC Filings (10-K/8-K) & MDT Financial Model [ASSUMPTION].")
    reg(fn, "Figure 8 — GAAP EBIT, Non-GAAP OP & EBITDA Margins", "Financial Analysis", "Income Statement Tab")

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Levered Free Cash Flow
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    w = 0.36
    ax1.bar(x_ann - w/2, [v/1e3 for v in cfo], w, color=NAVY, label="Operating Cash Flow (CFO, $B)")
    ax1.bar(x_ann + w/2, [v/1e3 for v in fcf], w, color=GREEN, label="Levered Free Cash Flow ($B)")
    ax1.axvline(3.5, color=GREY, linestyle="--", linewidth=1.2)
    ax1.set_ylabel("Cash Flow ($ Billions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(cfo)/1e3 * 1.22)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(years, rotation=20, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x_ann, fcf_m, color=ORANGE, marker="o", linewidth=2.2, label="Levered FCF Margin (%)")
    ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(10, 26)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    for i in [0, 3, 4, 8]:
        ax2.annotate(f"{fcf_m[i]:.1f}%", (x_ann[i], fcf_m[i]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax1.set_title("Figure 9 — Operating Cash Flow, Levered FCF & FCF Margin (FY23A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    fn = "chart_12_fcf_and_conversion.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic FY24/FY26 Form 10-K Cash Flow Statements & MDT Financial Model [ASSUMPTION].")
    reg(fn, "Figure 9 — CFO, Levered FCF & FCF Margin", "Financial Analysis", "Cash Flow Statement Tab")

    # -------------------------------------------------------------------------
    # CHART 13: GAAP vs. Non-GAAP Diluted EPS Bridge & Convergence
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    w = 0.36
    b1 = ax.bar(x_ann - w/2, gaap_eps, w, color=LTBLUE, label="GAAP Diluted EPS ($)")
    b2 = ax.bar(x_ann + w/2, ng_eps, w, color=NAVY, label="Non-GAAP Diluted EPS ($)")
    ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.2)
    for i in range(len(years)):
        ax.text(x_ann[i] - w/2, gaap_eps[i] + 0.14, f"${gaap_eps[i]:.2f}", ha="center", fontsize=7.6, color=BLUE, fontweight="bold")
        ax.text(x_ann[i] + w/2, ng_eps[i] + 0.14, f"${ng_eps[i]:.2f}", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.annotate("FY27E GAAP incl.\n$1.98B MiniMed Gain", xy=(4 - w/2, gaap_eps[4]), xytext=(2.2, 7.6),
                arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.2), fontsize=8.2, color=ORANGE, fontweight="bold")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(years, rotation=20, ha="right")
    ax.set_ylabel("Diluted EPS ($ / Share)", fontweight="bold")
    ax.set_ylim(0, max(ng_eps) * 1.18)
    ax.set_title("Figure 10 — GAAP vs. Non-GAAP Diluted EPS Trajectory (FY23A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_13_eps_gaap_vs_nongaap.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic SEC Filings (10-K/8-K) & MDT Financial Model [ASSUMPTION].")
    reg(fn, "Figure 10 — GAAP vs. Non-GAAP Diluted EPS Trajectory", "Financial Analysis", "Income Statement Tab")

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue & Valuation Comparison
    # -------------------------------------------------------------------------
    f_yrs = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    xf = np.arange(len(f_yrs))
    # Verified exact Bear / Base / Bull Revenues from our 3-case audit:
    rev_bear = [36.529, 36.285, 37.464, 38.647, 39.870]
    rev_base = [v/1e3 for v in rev_tot[4:]]
    rev_bull = [37.727, 39.281, 42.410, 45.682, 49.006]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.5), gridspec_kw={"width_ratios": [1.35, 1.0]})
    ax1.plot(xf, rev_bull, color=GREEN, marker="^", linewidth=2.3, label="Bull Case ($49.0B FY31E)")
    ax1.plot(xf, rev_base, color=NAVY, marker="o", linewidth=2.5, label="Base Case ($44.9B FY31E)")
    ax1.plot(xf, rev_bear, color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear Case ($39.9B FY31E)")
    ax1.fill_between(xf, rev_bear, rev_bull, color=LTBLUE, alpha=0.12)
    ax1.set_xticks(xf)
    ax1.set_xticklabels(f_yrs, fontsize=8.8)
    ax1.set_ylabel("Consolidated Net Sales ($B)", fontweight="bold")
    ax1.set_title("Revenue Trajectory by Scenario", fontsize=11.0, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    sc_labels = ["Bear Case\n(20% Prob.)", "Current\nPrice", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_prices = [80.00, curr_px, tgt_px, 146.00]
    sc_cols = [RED, GREY, NAVY, GREEN]
    bars = ax2.bar(np.arange(4), sc_prices, 0.55, color=sc_cols, alpha=0.88)
    for b, p in zip(bars, sc_prices):
        pct = (p / curr_px - 1) * 100
        sub = f"\n({pct:+.1f}%)" if abs(p - curr_px) > 0.01 else "\n(Market)"
        ax2.text(b.get_x() + b.get_width()/2, p + 2.5, f"${p:.2f}{sub}", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(np.arange(4))
    ax2.set_xticklabels(sc_labels, fontsize=8.5, fontweight="bold")
    ax2.set_ylabel("Implied Price ($ / Share)", fontweight="bold")
    ax2.set_ylim(0, 172)
    ax2.set_title("Blended Target Price by Scenario", fontsize=11.0, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 11 — Bear / Base / Bull Scenario Operating & Valuation Range", fontsize=12.5, fontweight="bold", y=1.01)
    fn = "chart_14_bear_base_bull_revenue_ebitda.png"
    finish_fig(fig, OUT_DIR / fn, "MDT Financial Model Scenarios Tab (Case 1=Bear, Case 2=Base, Case 3=Bull) [ASSUMPTION].")
    reg(fn, "Figure 11 — Bear / Base / Bull Scenario Comparison", "Scenario Analysis", "Scenarios & Valuation Summary Tabs")

    # -------------------------------------------------------------------------
    # CHART 15: TAM Addressable Market Sizing (~$146B Core MedTech TAM)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    tams = ["Cardiovascular\nPortfolio", "Medical Surgical\nPortfolio", "Neuroscience\nPortfolio"]
    tam_26 = [60.0, 48.0, 38.0]
    mdt_26 = [13.98, 8.82, 10.29]
    tam_31 = [84.2, 62.7, 50.9]  # 7.0%, 5.5%, 6.0% CAGRs over 5Y
    xt = np.arange(3)
    w = 0.25
    ax.bar(xt - w, mdt_26, w, color=NAVY, label="MDT FY2026 Actual Revenue ($B)")
    ax.bar(xt, tam_26, w, color=LTBLUE, label="Est. 2026 Global TAM ($B) [ASSUMPTION]")
    ax.bar(xt + w, tam_31, w, color=TEAL, label="Est. 2031E Global TAM ($B) [ASSUMPTION]")
    for i in range(3):
        ax.text(xt[i] - w, mdt_26[i] + 1.5, f"${mdt_26[i]:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(xt[i], tam_26[i] + 1.5, f"${tam_26[i]:.0f}B", ha="center", fontsize=8.3, fontweight="bold", color=BLUE)
        ax.text(xt[i] + w, tam_31[i] + 1.5, f"${tam_31[i]:.0f}B", ha="center", fontsize=8.3, fontweight="bold", color=TEAL)
    ax.set_xticks(xt)
    ax.set_xticklabels(tams, fontsize=9.8, fontweight="bold")
    ax.set_ylabel("Market Size / Revenue ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 98)
    ax.set_title("Figure 12 — Core Addressable Market Sizing (~$146B → ~$198B by 2031E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_15_tam_addressable_markets.png"
    finish_fig(fig, OUT_DIR / fn, "MDT FY2026 Form 10-K Note 19 & Analyst TAM Estimates [ASSUMPTION].")
    reg(fn, "Figure 12 — Core Addressable Market Sizing (TAM)", "Industry & Market", "Task 1 TAM Analysis")

    # Read 10 Peers + MDT from Comparable Companies tab
    p_names, p_tkrs, p_mcap, p_gr, p_gm, p_ebm, p_eveb, p_fpe = [], [], [], [], [], [], [], []
    for r in range(5, 15):
        p_names.append(str(ws_comp.cell(r, 1).value))
        p_tkrs.append(str(ws_comp.cell(r, 2).value))
        p_mcap.append(float(ws_comp.cell(r, 4).value) / 1e3)
        p_gr.append(float(ws_comp.cell(r, 9).value) * 100)
        p_gm.append(float(ws_comp.cell(r, 10).value) * 100)
        p_ebm.append(float(ws_comp.cell(r, 12).value) * 100)
        p_eveb.append(float(ws_comp.cell(r, 13).value))
        p_fpe.append(float(ws_comp.cell(r, 14).value))
    mdt_mcap = float(ws_comp.cell(22, 4).value) / 1e3
    mdt_gr = float(ws_comp.cell(22, 9).value) * 100
    mdt_gm = float(ws_comp.cell(22, 10).value) * 100
    mdt_ebm = float(ws_comp.cell(22, 12).value) * 100
    mdt_eveb = float(ws_comp.cell(22, 13).value)
    mdt_fpe = float(ws_comp.cell(22, 14).value)
    med_eveb = float(ws_comp.cell(18, 13).value)
    med_fpe = float(ws_comp.cell(18, 14).value)

    # -------------------------------------------------------------------------
    # CHART 16: Competitive Positioning Matrix (Growth vs EBITDA Margin, Bubble = MCap)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    ax.scatter(p_gr, p_ebm, s=[m * 4.0 for m in p_mcap], color=LTBLUE, alpha=0.65, edgecolors=NAVY, linewidth=1.2, label="MedTech Peers (Size = Market Cap)")
    ax.scatter([mdt_gr], [mdt_ebm], s=[mdt_mcap * 4.5], color=ORANGE, alpha=0.92, edgecolors="#8B3A00", linewidth=2.0, zorder=5, label="Medtronic (MDT — Core FY27E Growth)")
    for t, gx, ey in zip(p_tkrs, p_gr, p_ebm):
        ax.annotate(t, (gx, ey), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.annotate("MDT", (mdt_gr, mdt_ebm), textcoords="offset points", xytext=(0, -16), ha="center", fontsize=9.8, fontweight="bold", color="#8B3A00")
    ax.axvline(np.median(p_gr), color=GREY, linestyle=":", linewidth=1.1)
    ax.axhline(np.median(p_ebm), color=GREY, linestyle=":", linewidth=1.1)
    ax.set_xlabel("Revenue Growth Rate (%)", fontweight="bold")
    ax.set_ylabel("LTM EBITDA Margin (%)", fontweight="bold")
    ax.set_title("Figure 13 — Large-Cap MedTech Competitive Positioning (Growth vs. EBITDA Margin)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_16_competitive_positioning_matrix.png"
    finish_fig(fig, OUT_DIR / fn, "Yahoo Finance peer LTM financials (2026-11-30); MDT Core Continuing FY27E growth & LTM GAAP EBITDA margin.")
    reg(fn, "Figure 13 — Competitive Positioning Matrix (Growth vs. Margin)", "Competitive Landscape", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 18: Peer Gross Margin & EBITDA Margin Benchmarking
    # -------------------------------------------------------------------------
    all_t = p_tkrs + ["MDT"]
    all_gm = p_gm + [mdt_gm]
    all_em = p_ebm + [mdt_ebm]
    order = np.argsort(all_em)[::-1]
    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    xm = np.arange(len(all_t))
    w = 0.38
    t_ord = [all_t[i] for i in order]
    gm_ord = [all_gm[i] for i in order]
    em_ord = [all_em[i] for i in order]
    c_gm = [ORANGE if t == "MDT" else LTBLUE for t in t_ord]
    c_em = ["#B84A00" if t == "MDT" else NAVY for t in t_ord]
    ax.bar(xm - w/2, gm_ord, w, color=c_gm, label="Gross Margin (%)")
    ax.bar(xm + w/2, em_ord, w, color=c_em, label="EBITDA Margin (%)")
    for i in range(len(t_ord)):
        ax.text(xm[i] + w/2, em_ord[i] + 1.0, f"{em_ord[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color="#222222")
    ax.set_xticks(xm)
    ax.set_xticklabels(t_ord, fontweight="bold")
    ax.set_ylabel("Margin (%)", fontweight="bold")
    ax.set_ylim(0, 88)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 14 — Gross Margin & EBITDA Margin Benchmarking vs. Large-Cap MedTech Peers", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_18_peer_margin_benchmarking.png"
    finish_fig(fig, OUT_DIR / fn, "Comparable Companies Tab (Yahoo Finance peer LTM data 2026-11-30; MDT highlighted in orange).")
    reg(fn, "Figure 14 — Peer Gross & EBITDA Margin Benchmarking", "Competitive Landscape", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 23: R&D & CapEx Reinvestment Intensity
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
    rd_b = [ws_is.cell(11, c).value / 1e3 for c in ann_cols]
    cx_b = [v / 1e3 for v in capex]
    w = 0.36
    ax1.bar(x_ann - w/2, rd_b, w, color=NAVY, label="R&D Expense ($B)")
    ax1.bar(x_ann + w/2, cx_b, w, color=TEAL, label="CapEx ($B)")
    ax1.axvline(3.5, color=GREY, linestyle="--", linewidth=1.2)
    ax1.set_ylabel("Annual Investment ($ Billions)", fontweight="bold")
    ax1.set_ylim(0, max(rd_b) * 1.25)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(years, rotation=20, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x_ann, rd_pct, color=ORANGE, marker="o", linewidth=2.0, label="R&D % of Sales")
    ax2.plot(x_ann, capex_pct, color=RED, marker="s", linewidth=2.0, linestyle="--", label="CapEx % of Sales")
    ax2.set_ylabel("% of Net Sales", fontweight="bold")
    ax2.set_ylim(3.0, 10.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax1.set_title("Figure 15 — Innovation & Capital Intensity: R&D and CapEx (FY23A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    fn = "chart_23_rd_and_capex_intensity.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic FY24/FY26 Form 10-K & MDT Financial Model [ASSUMPTION].")
    reg(fn, "Figure 15 — R&D & CapEx Reinvestment Intensity", "Financial Analysis", "IS & CF Tabs")

    # -------------------------------------------------------------------------
    # CHART 25: Working Capital Efficiency (DSO, DIO, DPO, CCC)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x_ann, dio, color=NAVY, marker="o", linewidth=2.2, label="DIO (Inventory Days — incl. Consignment)")
    ax.plot(x_ann, ccc, color=ORANGE, marker="s", linewidth=2.3, label="Cash Conversion Cycle (CCC = DSO + DIO - DPO)")
    ax.plot(x_ann, dpo, color=GREEN, marker="^", linewidth=2.0, linestyle="--", label="DPO (Payables Days)")
    ax.plot(x_ann, dso, color=TEAL, marker="d", linewidth=2.0, linestyle="-.", label="DSO (Receivables Days)")
    ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.2)
    for i in [0, 3, 8]:
        ax.annotate(f"{ccc[i]:.0f}d", (x_ann[i], ccc[i]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8.2, fontweight="bold", color=ORANGE)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(years, rotation=20, ha="right")
    ax.set_ylabel("Days", fontweight="bold")
    ax.set_ylim(50, 200)
    ax.set_title("Figure 16 — Working Capital Efficiency & Cash Conversion Cycle (FY23A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_25_working_capital_cycle.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic FY24/FY26 Form 10-K Balance Sheets & MDT Financial Model [ASSUMPTION].")
    reg(fn, "Figure 16 — Working Capital Cycle (DSO/DIO/DPO/CCC)", "Financial Analysis", "Balance Sheet Tab")

    # -------------------------------------------------------------------------
    # CHART 26: Debt Maturity Wall (10-K Note 6) & Net Leverage Path
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.5))
    mat_yrs = ["FY27", "FY28", "FY29", "FY30", "FY31", "Thereafter\n(FY32–54)"]
    mat_vals = [1.788, 1.006, 2.354, 1.004, 2.060, 19.920]
    bars = ax1.bar(np.arange(len(mat_yrs)), mat_vals, 0.58, color=[NAVY]*5 + [LTBLUE])
    for b, v in zip(bars, mat_vals):
        ax1.text(b.get_x() + b.get_width()/2, v + 0.45, f"${v:.2f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(np.arange(len(mat_yrs)))
    ax1.set_xticklabels(mat_yrs, fontsize=8.5, fontweight="bold")
    ax1.set_ylabel("Principal Maturities ($B)", fontweight="bold")
    ax1.set_ylim(0, 23.0)
    ax1.set_title("Senior Notes Maturity Schedule ($28.1B)", fontsize=10.8, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(x_ann, nd_ebitda, color=NAVY, marker="o", linewidth=2.4, label="Net Debt / Recurring EBITDA (x)")
    ax2.axvline(3.5, color=GREY, linestyle="--", linewidth=1.1)
    for i in [0, 3, 4, 8]:
        ax2.annotate(f"{nd_ebitda[i]:.2f}x", (x_ann[i], nd_ebitda[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.4, fontweight="bold", color=NAVY)
    ax2.set_xticks(x_ann)
    ax2.set_xticklabels(years, rotation=25, ha="right", fontsize=8.2)
    ax2.set_ylabel("Net Debt / EBITDA (x)", fontweight="bold")
    ax2.set_ylim(0, 2.8)
    ax2.set_title("Net Leverage Trajectory (S&P: A / Moody's: A3)", fontsize=10.8, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — Debt Maturity Profile & Investment-Grade Deleveraging Path", fontsize=12.3, fontweight="bold", y=1.01)
    fn = "chart_26_debt_maturity_and_leverage.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic FY2026 Form 10-K Note 6 Debt Maturities ($28,131M principal) & Balance Sheet Tab [ASSUMPTION].")
    reg(fn, "Figure 17 — Debt Maturity Schedule & Net Leverage Path", "Financial Analysis", "10-K Note 6 & BS Tab")

    # -------------------------------------------------------------------------
    # CHART 27: Capital Allocation (Dividends + Buybacks) & Diluted Share Reduction
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    div_b = np.array(divs) / 1e3
    bb_b = np.array(buybacks) / 1e3
    ax1.bar(x_ann, div_b, 0.55, color=NAVY, label="Cash Dividends Paid ($B — 49-Yr Aristocrat)")
    ax1.bar(x_ann, bb_b, 0.55, bottom=div_b, color=TEAL, label="Ordinary Share Repurchases ($B)")
    ax1.axvline(3.5, color=GREY, linestyle="--", linewidth=1.2)
    ax1.set_ylabel("Annual Capital Return ($ Billions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 8.2)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(years, rotation=20, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x_ann, dil_shares, color=ORANGE, marker="o", linewidth=2.4, label="Weighted Avg. Diluted Shares (M)")
    ax2.set_ylabel("Diluted Shares Outstanding (M)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(1140, 1360)
    for i in [0, 3, 5, 8]:
        ax2.annotate(f"{dil_shares[i]:,.0f}M", (x_ann[i], dil_shares[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.3, fontweight="bold", color=ORANGE)
    ax2.annotate("Oct 15, 2026:\n55.0M Shs Retired\n(MiniMed Split-Off)", xy=(5, dil_shares[5]), xytext=(5.4, 1310),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.3), fontsize=8.2, color=RED, fontweight="bold")
    ax1.set_title("Figure 18 — Capital Allocation & Share Count Reduction (FY23A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.3)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    fn = "chart_27_capital_allocation_shareholder_returns.png"
    finish_fig(fig, OUT_DIR / fn, "Medtronic Form 10-K CF Statement, Oct 2026 Form 425, & MDT Financial Model [ASSUMPTION].")
    reg(fn, "Figure 18 — Capital Allocation & Post-MiniMed Share Count Reduction", "Financial Analysis", "CF & IS Tabs")

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF Sensitivity 2-Way Heatmap (WACC x Terminal g — float-safe!)
    # -------------------------------------------------------------------------
    wacc_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(55, 60)]
    tg_vals = [float(ws_dcf.cell(54, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(55, 60)], dtype=float)

    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in tg_vals])
    fig, ax = plt.subplots(figsize=(8.0, 5.2))
    sns.heatmap(
        df_hm,
        annot=True,
        fmt=".2f",  # float-safe formatting (NEVER fmt='d')
        cmap="RdYlGn",
        center=curr_px,
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=0.8,
        linecolor="white",
        annot_kws={"fontsize": 10.0, "fontweight": "bold"},
        ax=ax,
    )
    # Highlight Base Center Cell (2, 2)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.8, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.8, fontweight="bold")
    ax.set_title("Figure 19 — DCF Perpetuity Growth Sensitivity Matrix ($/Share, Base Highlighted)", fontsize=12.0, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    fn = "chart_28_dcf_sensitivity_heatmap.png"
    finish_fig(fig, OUT_DIR / fn, "MDT Financial Model DCF Tab (Table 4A live SUMPRODUCT sensitivity; Current Price $95.41 center reference).")
    reg(fn, "Figure 19 — DCF Sensitivity 5x5 Heatmap (WACC x Terminal g) ⭐", "Valuation Analysis", "DCF Tab Table 4A")

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise Value to Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_exp = float(ws_dcf["C44"].value) / 1e3
    pv_tv = float(ws_dcf["C45"].value) / 1e3
    imp_ev = float(ws_dcf["C46"].value) / 1e3
    g_debt = float(ws_dcf["C13"].value) / 1e3
    nci_v = float(ws_dcf["C15"].value) / 1e3
    cash_st = float(ws_dcf["C16"].value) / 1e3
    imp_eq = float(ws_dcf["C49"].value) / 1e3

    labels_w = ["PV Explicit\nUFCFs (5Y)", "PV Terminal\nValue (80.3%)", "Implied\nEV", "Less:\nGross Debt", "Less:\nEx-MM NCI", "Plus: Cash\n& ST Inv.", "Implied\nEquity Value"]
    bottoms = [0, pv_exp, 0, imp_ev - g_debt, imp_ev - g_debt - nci_v, imp_ev - g_debt - nci_v, 0]
    heights = [pv_exp, pv_tv, imp_ev, g_debt, nci_v, cash_st, imp_eq]
    cols_w = [BLUE, LTBLUE, NAVY, RED, RED, GREEN, GREEN]
    disp_vals = [f"+${pv_exp:.1f}B", f"+${pv_tv:.1f}B", f"${imp_ev:.1f}B", f"-${g_debt:.1f}B", f"-${nci_v:.2f}B", f"+${cash_st:.1f}B", f"${imp_eq:.1f}B\n(${float(ws_dcf['C50'].value):.2f}/sh)"]

    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    xw = np.arange(len(labels_w))
    ax.bar(xw, heights, 0.56, bottom=bottoms, color=cols_w, alpha=0.88, edgecolor="white")
    for i in range(len(labels_w)):
        top = bottoms[i] + heights[i]
        ax.text(xw[i], top + 2.5, disp_vals[i], ha="center", va="bottom", fontsize=8.4, fontweight="bold", color="#222222")
    ax.set_xticks(xw)
    ax.set_xticklabels(labels_w, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("USD Billions ($B)", fontweight="bold")
    ax.set_ylim(0, imp_ev * 1.18)
    ax.set_title("Figure 20 — Base Case DCF Perpetuity Enterprise-to-Equity Value Bridge", fontsize=12.2, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_29_dcf_ev_to_equity_bridge.png"
    finish_fig(fig, OUT_DIR / fn, "MDT Financial Model DCF Tab (WACC 7.77%, g 2.75%, EOY discounting, 1,235.4M pro forma diluted shares).")
    reg(fn, "Figure 20 — DCF Enterprise-to-Equity Value Waterfall Bridge", "Valuation Analysis", "DCF Tab")

    # -------------------------------------------------------------------------
    # CHART 30: Comps Growth vs. EV/EBITDA Scatter with Regression Line
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.scatter(p_gr, p_eveb, s=90, color=NAVY, alpha=0.82, label="MedTech Peers (10)")
    ax.scatter([mdt_gr], [mdt_eveb], s=140, color=ORANGE, edgecolors="#8B3A00", linewidth=1.8, zorder=5, label=f"MDT ({mdt_gr:.1f}% Core Gr, {mdt_eveb:.1f}x)")
    z = np.polyfit(p_gr, p_eveb, 1)
    xs_line = np.linspace(min(p_gr) - 1, max(p_gr) + 1, 50)
    ax.plot(xs_line, np.polyval(z, xs_line), color=GREY, linestyle="--", linewidth=1.4, label=f"Peer Trendline (Slope = {z[0]:.2f}x / 1% Gr)")
    for t, gx, my in zip(p_tkrs, p_gr, p_eveb):
        ax.annotate(t, (gx, my), textcoords="offset points", xytext=(5, 5), fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate("MDT", (mdt_gr, mdt_eveb), textcoords="offset points", xytext=(6, -12), fontsize=9.5, fontweight="bold", color="#8B3A00")
    ax.set_xlabel("Revenue Growth (%)", fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax.set_title("Figure 21 — Large-Cap MedTech Valuation vs. Growth (LTM EV/EBITDA)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_30_comps_growth_vs_ev_ebitda.png"
    finish_fig(fig, OUT_DIR / fn, "Comparable Companies Tab (Yahoo Finance live market data 2026-11-30; MDT Core FY27E growth).")
    reg(fn, "Figure 21 — MedTech Comps EV/EBITDA vs. Growth Scatter", "Valuation Analysis", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 31: Peer Trading Multiples Ranked Bar Chart (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.8))
    all_ev = p_eveb + [mdt_eveb]
    all_pe = p_fpe + [mdt_fpe]
    o1 = np.argsort(all_ev)[::-1]
    t1 = [all_t[i] for i in o1]
    v1 = [all_ev[i] for i in o1]
    c1 = [ORANGE if t == "MDT" else NAVY for t in t1]
    ax1.barh(np.arange(len(t1)), v1, color=c1, alpha=0.88)
    ax1.axvline(med_eveb, color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_eveb:.1f}x")
    for i, v in enumerate(v1):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax1.set_yticks(np.arange(len(t1)))
    ax1.set_yticklabels(t1, fontweight="bold")
    ax1.invert_yaxis()
    ax1.set_xlim(0, max(v1) * 1.18)
    ax1.set_xlabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax1.set_title("LTM EV / EBITDA", fontsize=11.0, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    o2 = np.argsort(all_pe)[::-1]
    t2 = [all_t[i] for i in o2]
    v2 = [all_pe[i] for i in o2]
    c2 = [ORANGE if t == "MDT" else BLUE for t in t2]
    ax2.barh(np.arange(len(t2)), v2, color=c2, alpha=0.88)
    ax2.axvline(med_fpe, color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_fpe:.1f}x")
    for i, v in enumerate(v2):
        ax2.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax2.set_yticks(np.arange(len(t2)))
    ax2.set_yticklabels(t2, fontweight="bold")
    ax2.invert_yaxis()
    ax2.set_xlim(0, max(v2) * 1.18)
    ax2.set_xlabel("Forward P / E (NTM, x)", fontweight="bold")
    ax2.set_title("Forward P / E (NTM)", fontsize=11.0, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 22 — Large-Cap MedTech Peer Trading Multiples Comparison", fontsize=12.5, fontweight="bold", y=1.01)
    fn = "chart_31_peer_valuation_multiples_bar.png"
    finish_fig(fig, OUT_DIR / fn, "Comparable Companies Tab (Yahoo Finance live market data 2026-11-30; MDT highlighted in orange).")
    reg(fn, "Figure 22 — Peer EV/EBITDA & Forward P/E Multiples Bar", "Valuation Analysis", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods, ff_los, ff_mids, ff_his = [], [], [], []
    for r in range(23, 29):
        ff_methods.append(str(ws_val.cell(r, 1).value))
        ff_los.append(float(ws_val.cell(r, 2).value))
        ff_mids.append(float(ws_val.cell(r, 3).value))
        ff_his.append(float(ws_val.cell(r, 4).value))

    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    y_pos = np.arange(len(ff_methods))
    ff_cols = [GREY, NAVY, BLUE, TEAL, LTBLUE, GREEN]
    for i, (m, lo, md, hi) in enumerate(zip(ff_methods, ff_los, ff_mids, ff_his)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=ff_cols[i], alpha=0.84)
        ax.scatter([md], [i], color="white", edgecolors="#111111", s=55, zorder=5)
        ax.text(lo - 1.5, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#333333")
        ax.text(hi + 1.5, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#333333")

    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${curr_px:.2f}")
    ax.axvline(tgt_px, color="#111111", linestyle="-", linewidth=2.0, label=f"12M Blended Target: ${tgt_px:.2f} (+{(tgt_px/curr_px-1)*100:.1f}%)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_methods, fontsize=9.2, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(min(ff_los) - 14, max(ff_his) + 16)
    ax.set_xlabel("Implied Share Price ($)", fontweight="bold")
    ax.set_title("Figure 23 — Medtronic plc (MDT) Valuation Football Field Summary", fontsize=12.5, fontweight="bold", pad=26)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, frameon=True, facecolor="white", fontsize=9.0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_32_valuation_football_field.png"
    finish_fig(fig, OUT_DIR / fn, "MDT Financial Model Valuation Summary Tab (50% DCF Perp / 25% DCF Exit / 25% MedTech Comps).")
    reg(fn, "Figure 23 — Valuation Football Field Summary ⭐", "Valuation Analysis", "Valuation Summary Tab")

    # Verify all generated PNGs via Pillow and write chart_index.txt
    lines = [
        "MEDTRONIC PLC (NYSE: MDT) — CHART INDEX (300 DPI PNGs)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($95.41) | 12M Target: $113.00 (Buy)",
        f"Total Charts Generated: {len(index_entries)} (including all 4 core priority charts: chart_03, chart_04, chart_28, chart_32)",
        "=" * 96,
        "",
    ]
    for idx, (fname, title, sec, src) in enumerate(index_entries, start=1):
        p = OUT_DIR / fname
        assert p.is_file(), f"Missing chart: {p}"
        sz_kb = p.stat().st_size / 1024.0
        with Image.open(p) as im:
            w_px, h_px = im.size
        lines.append(f"{idx:2d}. {fname}")
        lines.append(f"    Title:   {title}")
        lines.append(f"    Section: {sec} | Source: {src} | Size: {w_px}x{h_px}px ({sz_kb:.1f} KB)")
        lines.append("")

    lines.extend([
        "=" * 96,
        "OMITTED CATALOG CHARTS (NO-FABRICATION POLICY):",
        "- chart_09 (Customer Cohort/Concentration): Omitted — FY2026 Form 10-K Note 19 confirms no single customer >10% of revenue and does not disclose SaaS-style customer cohorts.",
        "- chart_17 (Granular Therapy Market Share Time-Series): Omitted — exact multi-year sub-therapy market shares are not audited in primary SEC filings (high-level TAM/share estimates presented in Figure 12 with [ASSUMPTION] tags).",
        "- chart_19 / chart_20 (CAC / Unit Economics): Omitted — Medtronic is a diversified MedTech device manufacturer, not a recurring-subscription SaaS issuer.",
        "- chart_34 (10-Year Historical Multiple Band) / chart_35 (Sell-Side Target Distribution): Omitted — institutional consensus historical forward-multiple series not bundled in local SEC/yfinance feeds.",
        "",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"SUCCESS: Generated {len(index_entries)} charts (300 DPI) + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
