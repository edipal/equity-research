#!/usr/bin/env python3
"""
Generate 25 institutional 300 DPI PNG charts + chart_index.txt for
The Estée Lauder Companies Inc. (NYSE: EL) Initiating Coverage Report.

Reads verified cached values directly from EL_Financial_Model_2026-11-30.xlsx
(data_only=True) and live market history from price_history_5y.json.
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
EL_DIR = REPO_ROOT / "research" / "companies" / "EL"
MODEL_PATH = EL_DIR / "models" / "EL_Financial_Model_2026-11-30.xlsx"
DATA_DIR = EL_DIR / "data"
OUT_DIR = EL_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2B9398"
GREEN = "#548235"
AMBER = "#D9822B"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300


def finish_chart(fig, out_path: Path, source_text: str):
    fig.text(0.01, 0.008, f"Source: {source_text}", fontsize=7.8, style="italic", color="#595959")
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    ph = json.loads((DATA_DIR / "price_history_5y.json").read_text())

    # Helper to read row across cols B..F (2..6) and H..L (8..12) -> 10 annual periods FY22A..FY31E
    ANN_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    ANN_LABELS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    def read_ann(ws, row):
        return [float(ws.cell(row, c).value or 0.0) for c in ANN_COLS]

    chart_log: list[tuple[str, str, str, str]] = []

    def reg(fname, fig_label, section, src):
        p = OUT_DIR / fname
        img = Image.open(p)
        w, h = img.size
        kb = p.stat().st_size / 1024
        assert w >= 1000 and kb >= 30, f"Chart quality failure: {fname} ({w}x{h}, {kb:.1f}KB)"
        chart_log.append((fname, fig_label, section, src))

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Stock Price Performance vs. S&P 500 & XLP
    # -------------------------------------------------------------------------
    df_el = pd.DataFrame(ph["EL"])
    df_sp = pd.DataFrame(ph["^GSPC"])
    df_xlp = pd.DataFrame(ph["XLP"])
    for df in (df_el, df_sp, df_xlp):
        df["date"] = pd.to_datetime(df["date"])
    cutoff = pd.Timestamp("2024-11-30")
    m = df_el[df_el["date"] >= cutoff][["date", "close"]].rename(columns={"close": "EL"})
    m = m.merge(df_sp[["date", "close"]].rename(columns={"close": "SP500"}), on="date", how="inner")
    m = m.merge(df_xlp[["date", "close"]].rename(columns={"close": "XLP"}), on="date", how="inner")
    m["EL_idx"] = m["EL"] / m["EL"].iloc[0] * 100
    m["SP_idx"] = m["SP500"] / m["SP500"].iloc[0] * 100
    m["XLP_idx"] = m["XLP"] / m["XLP"].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
    ax1.plot(m["date"], m["EL"], color=NAVY, linewidth=2.1, label="NYSE: EL Share Price ($)")
    ax1.axhline(94.00, color=RED, linestyle="--", linewidth=1.4, label="12M Price Target: $94.00 (-18.2%)")
    ax1.axhline(114.94, color=GREY, linestyle=":", linewidth=1.1, label="Current Close (2026-11-30): $114.94")
    ax1.fill_between(m["date"], m["EL"], 60, color=SKY, alpha=0.10)
    ax1.set_ylabel("Share Price ($)", fontweight="bold")
    ax1.set_title("Figure 1 — Estée Lauder (NYSE: EL) 24-Month Share Price & Relative Performance", fontsize=12.5, fontweight="bold", color=NAVY, pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(m["date"], m["EL_idx"], color=NAVY, linewidth=1.8, label="EL (Indexed = 100)")
    ax2.plot(m["date"], m["SP_idx"], color=BLUE, linewidth=1.4, linestyle="--", label="S&P 500")
    ax2.plot(m["date"], m["XLP_idx"], color=TEAL, linewidth=1.4, linestyle="-.", label="Consumer Staples (XLP)")
    ax2.axhline(100, color="#AAAAAA", linewidth=0.8)
    ax2.set_ylabel("Indexed (100)", fontweight="bold")
    ax2.legend(loc="upper left", ncol=3, frameon=False, fontsize=8.3)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily closes through 2026-11-30; Analyst Model [ASSUMPTION].")
    reg("chart_01_stock_price_performance.png", "Figure 1 - 24M Stock Price & Relative Performance", "Page 1 / Executive Summary", "yfinance (2026-11-30)")

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A - FY31E)
    # -------------------------------------------------------------------------
    rev_ann = read_ann(ws_is, 6)
    yoy_ann = [0.0] + [(rev_ann[i] / rev_ann[i - 1] - 1) * 100 for i in range(1, len(rev_ann))]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(ANN_LABELS))
    colors = [NAVY] * 5 + [SKY] * 5
    bars = ax1.bar(x, rev_ann, width=0.58, color=colors, edgecolor="white", label="Consolidated Net Sales ($M)")
    ax1.axvline(4.5, color="#555555", linestyle="--", linewidth=1.1)
    ax1.text(4.65, max(rev_ann) * 0.96, "Base Case Projected [ASSUMPTION] →", fontsize=8.8, color="#444444", fontweight="bold")
    for b, v in zip(bars, rev_ann):
        ax1.text(b.get_x() + b.get_width() / 2, v + 220, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color="#222222")
    ax1.set_ylabel("Net Sales ($ Millions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_ann) * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy_ann[1:], color=AMBER, marker="o", linewidth=2.2, markersize=5.5, label="YoY Growth (%)")
    ax2.axhline(0, color="#999999", linewidth=0.8, linestyle=":")
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=AMBER)
    ax2.set_ylim(-15, 14)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 2 — Consolidated Net Sales Trajectory & YoY Growth (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_02_revenue_and_growth.png", "EL FY2024 & FY2026 Form 10-Ks; Base Case Model Projections [ASSUMPTION].")
    reg("chart_02_revenue_and_growth.png", "Figure 2 - Consolidated Net Sales & YoY Growth", "Financial Analysis", "FY24/FY26 10-K & Model")

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY): Revenue by Product Category — Stacked Area
    # -------------------------------------------------------------------------
    sc = read_ann(ws_rev, 6)
    mk = read_ann(ws_rev, 7)
    fr = read_ann(ws_rev, 8)
    hc = read_ann(ws_rev, 9)
    ot = read_ann(ws_rev, 10)
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(
        x, sc, mk, fr, hc, ot,
        labels=["Skin Care", "Makeup", "Fragrance", "Hair Care", "Other (incl. TOM FORD Royalties)"],
        colors=[NAVY, BLUE, TEAL, SKY, AMBER], alpha=0.90
    )
    ax.axvline(4.0, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(4.15, 18600, "Projected [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Segment Net Sales ($ Millions)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 21000)
    ax.set_title("Figure 3 — Revenue by Product Category (FY2022A–FY2031E, Stacked Area)", fontsize=12.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", ncol=2, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_03_revenue_by_product_stacked_area.png", "EL FY24 10-K Note 24, FY26 10-K Note 23; Base Case Model [ASSUMPTION].")
    reg("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Product Category (Stacked Area)", "Revenue Model", "10-K Segment Notes & Model")

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY): Revenue by Reorganized Geographic Region — Stacked Bar (FY24A-FY31E)
    # -------------------------------------------------------------------------
    GEO_COLS = [4, 5, 6, 8, 9, 10, 11, 12]
    GEO_LABELS = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    amer = [float(ws_rev.cell(27, c).value) for c in GEO_COLS]
    eukem = [float(ws_rev.cell(24, c).value) for c in GEO_COLS]
    apac = [float(ws_rev.cell(25, c).value) for c in GEO_COLS]
    china = [float(ws_rev.cell(26, c).value) for c in GEO_COLS]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    xg = np.arange(len(GEO_LABELS))
    w = 0.58
    b1 = np.array(amer)
    b2 = b1 + np.array(eukem)
    b3 = b2 + np.array(apac)
    ax.bar(xg, amer, w, label="The Americas", color=NAVY)
    ax.bar(xg, eukem, w, bottom=b1, label="EUKEM (Europe, UK/IE & Emerging Mkts)", color=BLUE)
    ax.bar(xg, apac, w, bottom=b2, label="Asia/Pacific (incl. Global Travel Retail)", color=TEAL)
    ax.bar(xg, china, w, bottom=b3, label="Mainland China (Standalone Region)", color=AMBER)
    totals_g = b3 + np.array(china)
    for i, t in enumerate(totals_g):
        ax.text(i, t + 250, f"${t/1000:.2f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.axvline(2.5, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(2.65, 19800, "Projected [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color="#333333")
    ax.set_xticks(xg); ax.set_xticklabels(GEO_LABELS)
    ax.set_ylabel("Net Sales ($ Millions)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 21500)
    ax.set_title("Figure 4 — Revenue by Reorganized Geographic Region (FY2024A–FY2031E)", fontsize=12.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", ncol=2, fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_04_revenue_by_geography_stacked_bar.png", "EL FY26 10-K Note 14 (reorganized July 1, 2025); Base Case Model [ASSUMPTION].")
    reg("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geographic Region (Stacked Bar)", "Revenue Model", "FY26 10-K Note 14 & Model")

    # -------------------------------------------------------------------------
    # CHART 05: Segment Operating Margin Inflection (FY24A, FY25A, FY26A, Q1 FY27A)
    # -------------------------------------------------------------------------
    cats = ["Skin Care", "Fragrance", "Makeup", "Hair Care"]
    # Exact segment operating margins from FY26 10-K Note 23 & Q1 FY27 8-K:
    # FY24: SC 735/7908=9.3%, FR 265/2487=10.7%, MK 93/4470=2.1%, HC -52/629=-8.3%
    # FY25: SC 574/6962=8.2%, FR -378/2491=-15.2% (impairments), MK -441/4205=-10.5%, HC -41/565=-7.3%
    # FY26: SC 1416/7338=19.3%, FR 204/2779=7.3%, MK -70/4276=-1.6%, HC -4/565=-0.7%
    # Q1 FY27: SC 262/1651=15.9%, FR 166/861=19.3%, MK 3/1048=0.3%, HC 5/128=3.9%
    m_fy24 = [9.3, 10.7, 2.1, -8.3]
    m_fy25 = [8.2, -15.2, -10.5, -7.3]
    m_fy26 = [19.3, 7.3, -1.6, -0.7]
    m_q127 = [15.9, 19.3, 0.3, 3.9]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    xc = np.arange(len(cats))
    bw = 0.20
    ax.bar(xc - 1.5*bw, m_fy24, bw, label="FY2024A", color=LGREY, edgecolor="#888888")
    ax.bar(xc - 0.5*bw, m_fy25, bw, label="FY2025A (Impairment Trough)", color=RED, alpha=0.75)
    ax.bar(xc + 0.5*bw, m_fy26, bw, label="FY2026A", color=BLUE)
    ax.bar(xc + 1.5*bw, m_q127, bw, label="Q1 FY2027A (Inflection)", color=NAVY)
    ax.axhline(0, color="#333333", linewidth=1.0)
    for i in range(len(cats)):
        ax.text(xc[i] + 1.5*bw, m_q127[i] + 0.7, f"{m_q127[i]:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(xc); ax.set_xticklabels(cats, fontweight="bold")
    ax.set_ylabel("Segment Operating Margin (%)", fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 5 — Product Category Operating Margin Inflection (FY2024A–Q1 FY2027A)", fontsize=12.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_05_segment_operating_profitability.png", "EL FY2026 Form 10-K Note 23; Q1 FY2027 Form 8-K (filed 2026-11-02).")
    reg("chart_05_segment_operating_profitability.png", "Figure 5 - Product Category Operating Margin Inflection", "Company 101 / Products", "FY26 10-K & Q1 FY27 8-K")

    # -------------------------------------------------------------------------
    # CHART 06: 80-Year Strategic & Turnaround Milestones Timeline
    # -------------------------------------------------------------------------
    milestones = [
        (1946, "Founded in NYC\nby Estée & Joseph Lauder"),
        (1968, "Clinique Launched\n(Derm Prestige Pioneer)"),
        (1982, "Advanced Night\nRepair Serum Debuts"),
        (1995, "NYSE IPO &\nLa Mer / MAC Acquired"),
        (2014, "Le Labo & Artisanal\nFragrance Roll-up"),
        (2023, "TOM FORD $2.8B\nAcquisition Completed"),
        (2025, "CEO de La Faverie &\nBeauty Reimagined"),
        (2026, "Q1 FY27 Inflection &\nShanghai FY30 CMD"),
    ]
    fig, ax = plt.subplots(figsize=(9.4, 4.4))
    xs_t = np.arange(len(milestones))
    ax.hlines(0, -0.3, len(milestones) - 0.7, color=NAVY, linewidth=2.8)
    for i, (yr, desc) in enumerate(milestones):
        up = 1 if i % 2 == 0 else -1
        ax.scatter(i, 0, s=110, color=AMBER if yr >= 2025 else NAVY, zorder=5)
        ax.vlines(i, 0, up * 0.55, color=GREY, linestyle="--", linewidth=1.0)
        ax.text(i, up * 0.62, f"{yr}\n{desc}", ha="center", va="bottom" if up > 0 else "top",
                fontsize=8.2, fontweight="bold" if yr >= 2025 else "normal",
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#EBF3FA" if yr >= 2025 else "#F7F7F7", edgecolor=NAVY if yr >= 2025 else "#CCCCCC"))
    ax.set_ylim(-1.35, 1.35); ax.set_xlim(-0.7, len(milestones) - 0.3)
    ax.axis("off")
    ax.set_title("Figure 6 — The Estée Lauder Companies: 80-Year Corporate & Turnaround Timeline (1946–2026)", fontsize=12.2, fontweight="bold", color=NAVY, pad=8)
    finish_chart(fig, OUT_DIR / "chart_06_company_milestones_timeline.png", "EL FY2026 Form 10-K; Form 8-K Capital Markets Experience (2026-11-04).")
    reg("chart_06_company_milestones_timeline.png", "Figure 6 - 80-Year Corporate & Turnaround Timeline", "Company History", "FY26 10-K & CMD 8-K")

    # -------------------------------------------------------------------------
    # CHART 07: PRGP Restructuring Charges vs. Gross Savings Target
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    prgp_yrs = ["FY2024A", "FY2025A", "FY2026A", "Total\nApproved"]
    prgp_chg = [187, 493, 1068, 1748]
    bars1 = ax1.bar(prgp_yrs, prgp_chg, color=[SKY, BLUE, NAVY, AMBER], width=0.55)
    for b, v in zip(bars1, prgp_chg):
        ax1.text(b.get_x() + b.get_width()/2, v + 35, f"${v:,}M", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax1.set_title("PRGP Approved Pre-Tax Charges ($M)", fontsize=10.8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("USD Millions", fontweight="bold")
    ax1.set_ylim(0, 2050)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Panel 2: Cost-Type Breakdown & Annualized Target Gross Savings ($1,200M) vs. 10,000 Roles
    cats_p = ["Employee\nSeverance", "Asset\nWrite-downs", "Other &\nContracts", "Target Annual\nGross Savings"]
    vals_p = [1044, 196, 508, 1200]
    bars2 = ax2.bar(cats_p, vals_p, color=[BLUE, SKY, GREY, GREEN], width=0.55)
    for b, v in zip(bars2, vals_p):
        ax2.text(b.get_x() + b.get_width()/2, v + 25, f"${v:,}M", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax2.annotate("Final Approved Headcount\nReduction: ~10,000 Positions", xy=(0, 1044), xytext=(0.4, 1280),
                 arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.2, fontweight="bold", color=NAVY,
                 bbox=dict(boxstyle="round,pad=0.3", facecolor="#EBF3FA", edgecolor=NAVY))
    ax2.set_title("Charges by Type vs. Annualized Gross Savings", fontsize=10.8, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 1500)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 7 — Profit Recovery & Growth Plan (PRGP): Restructuring Scope & Savings", fontsize=12.5, fontweight="bold", color=NAVY, y=1.01)
    finish_chart(fig, OUT_DIR / "chart_07_prgp_restructuring_savings.png", "EL FY2026 Form 10-K Note 7 & Item 7 MD&A (filed 2026-08-19).")
    reg("chart_07_prgp_restructuring_savings.png", "Figure 7 - PRGP Restructuring Charges & Savings Target", "Turnaround Analysis", "FY26 10-K Note 7")

    # -------------------------------------------------------------------------
    # CHART 08: Gross Margin Rebuild vs. FY2030 Ambition Band (76%-78%)
    # -------------------------------------------------------------------------
    gm_ann = [v * 100 for v in read_ann(ws_is, 10)]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.axhspan(76.0, 78.0, color=GREEN, alpha=0.14, label="Management FY2030 Target Band (76%–78%)")
    ax.plot(x[:5], gm_ann[:5], color=NAVY, marker="o", linewidth=2.5, markersize=6.5, label="Actual GAAP Gross Margin")
    ax.plot(x[4:], gm_ann[4:], color=BLUE, marker="s", linestyle="--", linewidth=2.3, markersize=6.0, label="Base Case Projected [ASSUMPTION]")
    for i, v in enumerate(gm_ann):
        ax.text(i, v + 0.35, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=NAVY if i < 5 else BLUE)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Gross Margin (%)", fontweight="bold", color=NAVY)
    ax.set_ylim(70.0, 79.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 8 — Gross Margin Rebuild: Trough Recovery Toward 76%–78% FY2030 Target", fontsize=12.3, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_08_gross_margin_rebuild.png", "EL FY24 & FY26 10-Ks; Nov 4, 2026 CMD Exhibit 99.2; Base Case Model [ASSUMPTION].")
    reg("chart_08_gross_margin_rebuild.png", "Figure 8 - Gross Margin Rebuild vs. FY30 Target Band", "Financial Analysis", "10-Ks, CMD & Model")

    # -------------------------------------------------------------------------
    # CHART 09: GAAP vs. Non-GAAP Adjusted Operating Margin Recovery
    # -------------------------------------------------------------------------
    gaap_om = [v * 100 for v in read_ann(ws_is, 18)]
    adj_om = [v * 100 for v in read_ann(ws_is, 37)]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.axhspan(16.5, 18.5, color=GREEN, alpha=0.14, label="FY2030 Adjusted Operating Margin Ambition (16.5%–18.5%)")
    ax.plot(x, adj_om, color=NAVY, marker="o", linewidth=2.5, markersize=6.5, label="Adjusted Operating Margin % (Non-GAAP)")
    ax.plot(x, gaap_om, color=AMBER, marker="s", linestyle="--", linewidth=2.2, markersize=6.0, label="GAAP Operating Margin % (Incl. PRGP & Impairments)")
    ax.axhline(0, color="#444444", linewidth=0.9)
    ax.axvline(4.5, color="#555555", linestyle=":", linewidth=1.1)
    for i in range(len(x)):
        ax.text(i, adj_om[i] + 0.7, f"{adj_om[i]:.1f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
        if abs(gaap_om[i] - adj_om[i]) > 1.2:
            ax.text(i, gaap_om[i] - 1.5, f"{gaap_om[i]:.1f}%", ha="center", va="top", fontsize=7.8, color=AMBER, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Operating Margin (%)", fontweight="bold", color=NAVY)
    ax.set_ylim(-9.0, 23.0)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 9 — GAAP vs. Non-GAAP Adjusted Operating Margin Trajectory (FY2022A–FY2031E)", fontsize=12.2, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_09_gaap_vs_adjusted_operating_margin.png", "EL 10-Ks, FY26 & Q1 FY27 8-Ks; Nov 4, 2026 CMD; Base Case Model [ASSUMPTION].")
    reg("chart_09_gaap_vs_adjusted_operating_margin.png", "Figure 9 - GAAP vs. Adjusted Operating Margin", "Financial Analysis", "10-Ks, 8-Ks & Model")

    # -------------------------------------------------------------------------
    # CHART 10: Cost Structure Evolution (% of Revenue)
    # -------------------------------------------------------------------------
    cogs_pct = [(100 - v) for v in gm_ann]
    sga_pct = [v * 100 for v in read_ann(ws_is, 12)]
    spec_pct = [(ws_is.cell(13, c).value + ws_is.cell(14, c).value + ws_is.cell(15, c).value) / ws_is.cell(6, c).value * 100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x, cogs_pct, width=0.58, label="Cost of Sales (% of Rev)", color=NAVY)
    ax.bar(x, sga_pct, width=0.58, bottom=cogs_pct, label="SG&A Expense (% of Rev, incl. D&A & SBC)", color=BLUE)
    ax.bar(x, spec_pct, width=0.58, bottom=np.array(cogs_pct) + np.array(sga_pct), label="Restructuring, Impairments & Litigation (%)", color=RED, alpha=0.82)
    ax.axhline(100, color="#333333", linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("% of Consolidated Net Sales", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 114)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 10 — Operating Cost Structure & PRGP De-Layering (% of Net Sales)", fontsize=12.3, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_10_sga_and_cost_structure.png", "EL FY24 & FY26 10-Ks; Base Case Model [ASSUMPTION].")
    reg("chart_10_sga_and_cost_structure.png", "Figure 10 - Cost Structure Evolution (% of Revenue)", "Financial Analysis", "10-Ks & Model")

    # -------------------------------------------------------------------------
    # CHART 11: GAAP & Adjusted EBITDA ($M) and Adjusted EBITDA Margin %
    # -------------------------------------------------------------------------
    gaap_eb = read_ann(ws_is, 39)
    adj_eb = read_ann(ws_is, 41)
    adj_ebm = [v * 100 for v in read_ann(ws_is, 42)]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    w = 0.36
    ax1.bar(x - w/2, gaap_eb, w, label="GAAP EBITDA ($M)", color=SKY)
    ax1.bar(x + w/2, adj_eb, w, label="Adjusted EBITDA ($M, Incl. SBC)", color=NAVY)
    ax1.axvline(4.5, color="#555555", linestyle="--", linewidth=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS)
    ax1.set_ylabel("EBITDA ($ Millions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 5200)
    ax2 = ax1.twinx()
    ax2.plot(x, adj_ebm, color=AMBER, marker="o", linewidth=2.3, label="Adjusted EBITDA Margin (%)")
    for i, v in enumerate(adj_ebm):
        ax2.text(i, v + 0.8, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Adjusted EBITDA Margin (%)", fontweight="bold", color=AMBER)
    ax2.set_ylim(0, 30)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 11 — GAAP vs. Adjusted EBITDA & Margin Expansion (FY2022A–FY2031E)", fontsize=12.3, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_11_ebitda_and_margin.png", "EL 10-Ks & Non-GAAP Reconciliations; Base Case Model [ASSUMPTION].")
    reg("chart_11_ebitda_and_margin.png", "Figure 11 - GAAP & Adjusted EBITDA Trajectory", "Financial Analysis", "10-Ks & Model")

    # -------------------------------------------------------------------------
    # CHART 12: GAAP vs. Adjusted Diluted EPS Trajectory
    # -------------------------------------------------------------------------
    gaap_eps = read_ann(ws_is, 32)
    adj_eps = read_ann(ws_is, 45)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.plot(x, adj_eps, color=NAVY, marker="o", linewidth=2.5, markersize=6.5, label="Adjusted Diluted EPS (Non-GAAP)")
    ax.plot(x, gaap_eps, color=TEAL, marker="s", linestyle="--", linewidth=2.1, markersize=6.0, label="GAAP Diluted EPS")
    ax.axhline(0, color="#444444", linewidth=0.9)
    ax.axvline(4.5, color="#555555", linestyle=":", linewidth=1.1)
    # Annotate FY27 guidance range
    ax.errorbar(5, 3.325, yerr=0.125, fmt="none", ecolor=RED, elinewidth=2.5, capsize=6, label="FY27 Mgmt Adj. EPS Guide ($3.20–$3.45)")
    for i in range(len(x)):
        ax.text(i, adj_eps[i] + 0.30, f"${adj_eps[i]:.2f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold", color=NAVY)
    ax.set_ylim(-4.2, 8.5)
    ax.set_title("Figure 12 — GAAP vs. Adjusted Diluted EPS Recovery & FY2027 Guidance", fontsize=12.3, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_12_eps_trajectory_gaap_vs_adj.png", "EL 10-Ks, Q1 FY27 8-K Guidance (2026-11-02); Base Case Model [ASSUMPTION].")
    reg("chart_12_eps_trajectory_gaap_vs_adj.png", "Figure 12 - GAAP vs. Adjusted Diluted EPS", "Financial Analysis", "10-Ks, Q1 8-K & Model")

    # -------------------------------------------------------------------------
    # CHART 13: Operating Cash Flow, CapEx, Levered FCF & FCF Margin
    # -------------------------------------------------------------------------
    cfo = read_ann(ws_cf, 15)
    capex = [-v for v in read_ann(ws_cf, 18)]
    fcf = read_ann(ws_cf, 21)
    fcf_m = [v * 100 for v in read_ann(ws_cf, 22)]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    w = 0.28
    ax1.bar(x - w, cfo, w, label="Operating Cash Flow (CFO)", color=NAVY)
    ax1.bar(x, capex, w, label="Capital Expenditures (CapEx)", color=GREY)
    ax1.bar(x + w, fcf, w, label="Levered Free Cash Flow (FCF)", color=TEAL)
    ax1.axvline(4.5, color="#555555", linestyle="--", linewidth=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS)
    ax1.set_ylabel("USD Millions", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 4400)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=AMBER, marker="o", linewidth=2.2, label="Levered FCF Margin (%)")
    ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=AMBER)
    ax2.set_ylim(0, 22)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 13 — Cash Flow Generation: CFO, CapEx Optimization & Levered FCF", fontsize=12.3, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", ncol=2, fontsize=8.2)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_13_cash_flow_and_fcf_conversion.png", "EL FY24 & FY26 10-Ks; Base Case Model [ASSUMPTION].")
    reg("chart_13_cash_flow_and_fcf_conversion.png", "Figure 13 - CFO, CapEx & Free Cash Flow", "Cash Flow Analysis", "10-Ks & Model")

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenarios (Revenue & GAAP EBIT Margin FY26A-FY31E)
    # -------------------------------------------------------------------------
    s_yrs = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xs = np.arange(len(s_yrs))
    # Verified from exact Case 1, 2, 3 LibreOffice model runs:
    rev_bear = [15049, 15480, 15894, 16312, 16728, 17140]
    rev_base = [15049, 15913, 16745, 17565, 18366, 19118]
    rev_bull = [15049, 16250, 17522, 18786, 20008, 21154]
    om_bear = [5.2, 10.0, 12.0, 13.0, 14.0, 14.2]
    om_base = [5.2, 11.9, 15.1, 16.4, 17.2, 17.6]
    om_bull = [5.2, 13.3, 17.2, 18.6, 19.5, 20.0]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
    ax1.plot(xs, [v/1000 for v in rev_bull], color=GREEN, marker="^", linewidth=2.2, label="Bull Case (7.1% CAGR)")
    ax1.plot(xs, [v/1000 for v in rev_base], color=NAVY, marker="o", linewidth=2.5, label="Base Case (4.9% CAGR)")
    ax1.plot(xs, [v/1000 for v in rev_bear], color=RED, marker="v", linestyle="--", linewidth=2.0, label="Bear Case (2.6% CAGR)")
    ax1.fill_between(xs, [v/1000 for v in rev_bear], [v/1000 for v in rev_bull], color=SKY, alpha=0.14)
    ax1.set_xticks(xs); ax1.set_xticklabels(s_yrs)
    ax1.set_ylabel("Net Sales ($ Billions)", fontweight="bold")
    ax1.set_title("Net Sales Trajectory ($B)", fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=8.0, frameon=True, facecolor="white")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(xs, om_bull, color=GREEN, marker="^", linewidth=2.2, label="Bull Case (20.0% FY31E)")
    ax2.plot(xs, om_base, color=NAVY, marker="o", linewidth=2.5, label="Base Case (17.6% FY31E)")
    ax2.plot(xs, om_bear, color=RED, marker="v", linestyle="--", linewidth=2.0, label="Bear Case (14.2% FY31E)")
    ax2.axhspan(16.5, 18.5, color=GREEN, alpha=0.12, label="FY30 CMD Target (16.5%–18.5%)")
    ax2.set_xticks(xs); ax2.set_xticklabels(s_yrs)
    ax2.set_ylabel("GAAP Operating Margin (%)", fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("GAAP Operating Margin (%)", fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", fontsize=7.8, frameon=True, facecolor="white")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 — Bear, Base & Bull Scenario Projections (FY2026A–FY2031E)", fontsize=12.4, fontweight="bold", color=NAVY, y=1.01)
    finish_chart(fig, OUT_DIR / "chart_14_scenario_comparison_rev_ebit.png", "EL Financial Model Scenarios Tab (Cases 1, 2, 3) [ASSUMPTION].")
    reg("chart_14_scenario_comparison_rev_ebit.png", "Figure 14 - Bear/Base/Bull Revenue & Margin Scenarios", "Scenario Analysis", "Model Scenarios Tab")

    # -------------------------------------------------------------------------
    # CHART 15: China Prestige Beauty Market & Top-5 C-Beauty Deceleration (CMD Ex 99.4)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.5, 4.6))
    c_yrs = ["CY2015", "CY2025", "CY2030E\n(Midpoint)"]
    c_sz = [8, 27, 34]  # $32-$36B CY30E
    bars = ax1.bar(c_yrs, c_sz, color=[SKY, NAVY, TEAL], width=0.52)
    for b, v in zip(bars, c_sz):
        lbl = "$32–$36B" if v == 34 else f"${v}B"
        ax1.text(b.get_x() + b.get_width()/2, v + 0.8, lbl, ha="center", va="bottom", fontsize=9.0, fontweight="bold")
    ax1.set_ylabel("Market Size ($ Billions)", fontweight="bold")
    ax1.set_ylim(0, 41)
    ax1.set_title("China Prestige Beauty Market (4%–6% CAGR)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    cb_p = ["CY2023", "CY2024", "CY2025", "1H CY2026"]
    cb_g = [37.0, 30.8, 9.1, 2.1]
    bars2 = ax2.bar(cb_p, cb_g, color=[AMBER, AMBER, BLUE, NAVY], width=0.52)
    for b, v in zip(bars2, cb_g):
        ax2.text(b.get_x() + b.get_width()/2, v + 0.8, f"+{v:.1f}%", ha="center", va="bottom", fontsize=9.0, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold")
    ax2.set_ylim(0, 44)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("Top-5 Local C-Beauty Groups YoY Growth", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 15 — Mainland China: Prestige Runway vs. Local C-Beauty Normalization", fontsize=12.4, fontweight="bold", color=NAVY, y=1.01)
    finish_chart(fig, OUT_DIR / "chart_15_china_prestige_market_and_cbeauty.png", "Euromonitor & Top-5 C-Beauty Financial Reports (Proya, Chicmax, MGP, Giant Biogene, Botanee) via EL CMD Exhibit 99.4 (2026-11-04).")
    reg("chart_15_china_prestige_market_and_cbeauty.png", "Figure 15 - China Prestige TAM & C-Beauty Normalization", "Industry & TAM", "CMD Exhibit 99.4 (2026-11-04)")

    # -------------------------------------------------------------------------
    # CHART 16: Global Travel Retail Prestige Beauty ($30B) Structure (CMD Ex 99.10)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    ax1.pie([18.5, 11.0], labels=["Travel Retail East\n$18.5B (63%)", "Travel Retail West\n$11.0B (37%)"],
            colors=[NAVY, SKY], startangle=90, autopct="%1.0f%%", textprops={"fontsize": 9.0, "fontweight": "bold"},
            wedgeprops=dict(edgecolor="white", linewidth=2))
    ax1.set_title("Global Prestige Travel Retail ($30B CY25)", fontsize=10.8, fontweight="bold", color=NAVY)

    # Category mix comparison: East vs West (CMD Ex 99.10: East SC 63%, MK 15%, FR 21%, HC 1%; West FR 78%, SC 12%, MK 9%, HC 1%)
    tr_cats = ["Skin Care", "Fragrance", "Makeup", "Hair Care"]
    east_mix = [63, 21, 15, 1]
    west_mix = [12, 78, 9, 1]
    xt = np.arange(len(tr_cats))
    ax2.bar(xt - 0.19, east_mix, 0.36, label="Travel Retail East ($18.5B)", color=NAVY)
    ax2.bar(xt + 0.19, west_mix, 0.36, label="Travel Retail West ($11.0B)", color=TEAL)
    for i in range(len(tr_cats)):
        ax2.text(xt[i] - 0.19, east_mix[i] + 1.5, f"{east_mix[i]}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax2.text(xt[i] + 0.19, west_mix[i] + 1.5, f"{west_mix[i]}%", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
    ax2.set_xticks(xt); ax2.set_xticklabels(tr_cats)
    ax2.set_ylabel("Category Share (%)", fontweight="bold")
    ax2.set_ylim(0, 92)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("Travel Retail Category Mix: East vs. West", fontsize=10.8, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper right", fontsize=8.3, frameon=True, facecolor="white")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 16 — Global Travel Retail Prestige Beauty Architecture (CY2025)", fontsize=12.4, fontweight="bold", color=NAVY, y=1.01)
    finish_chart(fig, OUT_DIR / "chart_16_travel_retail_market_structure.png", "Generation Research CY2025 Annual Report via EL Capital Markets Experience Exhibit 99.10 (2026-11-04).")
    reg("chart_16_travel_retail_market_structure.png", "Figure 16 - Global Travel Retail Market Structure", "Industry & Go-to-Market", "CMD Exhibit 99.10 (2026-11-04)")

    # -------------------------------------------------------------------------
    # CHART 17: Inventory Destocking & Working Capital Efficiency (DSO/DIO/DPO)
    # -------------------------------------------------------------------------
    inv_ann = read_ann(ws_bs, 8)
    ar_ann = read_ann(ws_bs, 7)
    ap_ann = read_ann(ws_bs, 21)
    cogs_ann = read_ann(ws_is, 8)
    dso_v = [ar_ann[i] / rev_ann[i] * 365 for i in range(len(ANN_COLS))]
    dio_v = [inv_ann[i] / cogs_ann[i] * 365 for i in range(len(ANN_COLS))]
    dpo_v = [ap_ann[i] / cogs_ann[i] * 365 for i in range(len(ANN_COLS))]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
    bars = ax1.bar(x, inv_ann, color=[RED if i <= 1 else (NAVY if i < 5 else SKY) for i in range(len(x))], width=0.58)
    ax1.axvline(4.5, color="#555555", linestyle="--", linewidth=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS, rotation=35, ha="right", fontsize=8.2)
    ax1.set_ylabel("Inventory ($ Millions)", fontweight="bold")
    ax1.set_title("Inventory Destocking & Normalization ($M)", fontsize=10.6, fontweight="bold", color=NAVY)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(x, dio_v, color=NAVY, marker="o", linewidth=2.2, label="DIO (Inventory Days)")
    ax2.plot(x, dpo_v, color=TEAL, marker="s", linewidth=2.0, label="DPO (Payables Days)")
    ax2.plot(x, dso_v, color=AMBER, marker="^", linewidth=2.0, label="DSO (Receivables Days)")
    ax2.axvline(4.5, color="#555555", linestyle="--", linewidth=1.0)
    ax2.set_xticks(x); ax2.set_xticklabels(ANN_LABELS, rotation=35, ha="right", fontsize=8.2)
    ax2.set_ylabel("Days", fontweight="bold")
    ax2.set_title("Working Capital Cycle (DSO / DIO / DPO)", fontsize=10.6, fontweight="bold", color=NAVY)
    ax2.legend(loc="center right", fontsize=8.0, frameon=True, facecolor="white")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — Working Capital Efficiency & Zero-Waste Inventory Turnaround", fontsize=12.4, fontweight="bold", color=NAVY, y=1.01)
    finish_chart(fig, OUT_DIR / "chart_17_working_capital_and_inventory.png", "EL FY24 & FY26 Form 10-Ks; Base Case Model [ASSUMPTION].")
    reg("chart_17_working_capital_and_inventory.png", "Figure 17 - Inventory Destocking & Working Capital Cycle", "Balance Sheet Analysis", "10-Ks & Model")

    # -------------------------------------------------------------------------
    # CHART 18: Senior Notes Maturity Wall & Leverage Trajectory
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
    # Senior Notes principal maturities from FY26 10-K Note 11:
    mat_yrs = ["FY27\n(Mar'27)", "FY28\n(May'28)", "FY30\n(Dec'29/\nApr'30)", "FY31\n(Mar'31)", "FY33-34", "FY37-45", "FY47-53"]
    mat_amt = [500, 700, 1300, 600, 1550, 1000, 1750]  # Exact carrying/principal groupings from Note 11
    bmat = ax1.bar(mat_yrs, mat_amt, color=[RED, AMBER, AMBER, BLUE, NAVY, NAVY, NAVY], width=0.56)
    for b, v in zip(bmat, mat_amt):
        ax1.text(b.get_x() + b.get_width()/2, v + 30, f"${v:,}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax1.set_ylabel("Principal Amount ($M)", fontweight="bold")
    ax1.set_ylim(0, 2050)
    ax1.set_title("Senior Notes Maturity Ladder (Note 11)", fontsize=10.6, fontweight="bold", color=NAVY)
    ax1.tick_params(axis="x", labelsize=7.6)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Panel 2: Gross Debt / Adj EBITDA & Net Debt / Adj EBITDA (FY24A-FY31E)
    l_cols = [4, 5, 6, 8, 9, 10, 11, 12]
    l_lbls = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    gd_eb = [float(ws_bs.cell(44, c).value) for c in l_cols]
    nd_eb = [float(ws_bs.cell(45, c).value) for c in l_cols]
    xl = np.arange(len(l_lbls))
    ax2.plot(xl, gd_eb, color=NAVY, marker="o", linewidth=2.3, label="Gross Debt / Adj. EBITDA")
    ax2.plot(xl, nd_eb, color=TEAL, marker="s", linestyle="--", linewidth=2.1, label="Net Debt / Adj. EBITDA")
    ax2.axhline(0, color="#666666", linewidth=0.8)
    ax2.axvline(2.5, color="#555555", linestyle=":", linewidth=1.0)
    ax2.set_xticks(xl); ax2.set_xticklabels(l_lbls, rotation=30, ha="right", fontsize=8.2)
    ax2.set_ylabel("Leverage Ratio (x)", fontweight="bold")
    ax2.set_title("Deleveraging Path (Excl. Operating Leases)", fontsize=10.6, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper right", fontsize=8.0, frameon=True, facecolor="white")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 18 — Debt Maturity Profile & Balance Sheet Deleveraging", fontsize=12.4, fontweight="bold", color=NAVY, y=1.01)
    finish_chart(fig, OUT_DIR / "chart_18_debt_maturity_and_deleveraging.png", "EL FY2026 Form 10-K Note 11; Base Case Model [ASSUMPTION].")
    reg("chart_18_debt_maturity_and_deleveraging.png", "Figure 18 - Debt Maturity Ladder & Leverage Path", "Balance Sheet & Credit", "FY26 10-K Note 11 & Model")

    # -------------------------------------------------------------------------
    # CHART 19: Capital Allocation & Dividend Reset (FY22A - FY31E)
    # -------------------------------------------------------------------------
    divs = [-v for v in read_ann(ws_cf, 25)]
    bbs = [-v for v in read_ann(ws_cf, 26)]
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.bar(x, capex, width=0.56, label="Capital Expenditures", color=NAVY)
    ax.bar(x, divs, width=0.56, bottom=capex, label="Cash Dividends (Reset -47% in Oct 2024)", color=TEAL)
    ax.bar(x, bbs, width=0.56, bottom=np.array(capex) + np.array(divs), label="Share Repurchases", color=AMBER)
    ax.axvline(4.5, color="#444444", linestyle="--", linewidth=1.1)
    ax.annotate("Dividend Cut\n$2.64 → $1.40/sh", xy=(3, 1220), xytext=(3.15, 2500),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.4), fontsize=8.4, fontweight="bold", color=RED,
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#FFF0F0", edgecolor=RED))
    ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Capital Deployed ($ Millions)", fontweight="bold", color=NAVY)
    ax.set_title("Figure 19 — Capital Allocation Shift: CapEx Discipline, Dividend Reset & Deleveraging", fontsize=12.2, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_19_capital_allocation_dividend_reset.png", "EL FY24 & FY26 10-K Cash Flow Statements; Base Case Model [ASSUMPTION].")
    reg("chart_19_capital_allocation_dividend_reset.png", "Figure 19 - Capital Allocation & Dividend Reset", "Capital Structure", "10-Ks & Model")

    # -------------------------------------------------------------------------
    # CHART 20: Dual-Class Ownership vs. Voting Control (DEF 14A / Q1 FY27 10-Q)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    cats_g = ["Economic Ownership\n(362.33M Total Shares)", "Combined Voting Power\n(Class A=1 Vote, Class B=10 Votes)"]
    # Class A = 247.82M (68.4% econ, 17.8% vote); Class B = 114.51M (31.6% econ, 82.2% vote — Lauder family ~82% per DEF 14A!)
    class_a_pct = [247.82 / 362.33 * 100, 247.82 / (247.82 + 1145.07) * 100]
    class_b_pct = [114.51 / 362.33 * 100, 1145.07 / (247.82 + 1145.07) * 100]
    yg = np.arange(len(cats_g))
    ax.barh(yg, class_b_pct, height=0.45, color=NAVY, label="Class B Common Stock (Lauder Family — 10 Votes/Share)")
    ax.barh(yg, class_a_pct, left=class_b_pct, height=0.45, color=SKY, label="Class A Common Stock (Public Float — 1 Vote/Share)")
    for i in range(2):
        ax.text(class_b_pct[i] / 2, i, f"{class_b_pct[i]:.1f}%", va="center", ha="center", color="white", fontweight="bold", fontsize=10.5)
        ax.text(class_b_pct[i] + class_a_pct[i] / 2, i, f"{class_a_pct[i]:.1f}%", va="center", ha="center", color="#111111", fontweight="bold", fontsize=10.5)
    ax.set_yticks(yg); ax.set_yticklabels(cats_g, fontweight="bold", fontsize=9.5)
    ax.set_xlim(0, 100); ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 20 — Dual-Class Share Architecture: Economic Equity vs. Lauder Family Voting Control", fontsize=11.8, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, -0.22), ncol=2, frameon=False, fontsize=8.6)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_20_governance_dual_class_voting.png", "EL Q1 FY2027 Form 10-Q (as of Oct 26, 2026) & 2026 DEF 14A (filed 2026-09-30).")
    reg("chart_20_governance_dual_class_voting.png", "Figure 20 - Dual-Class Economic vs. Voting Control", "Governance", "Q1 FY27 10-Q & DEF 14A")

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY): DCF Perpetuity 5x5 Sensitivity Heatmap
    # -------------------------------------------------------------------------
    wacc_vals = [ws_dcf.cell(r, 1).value * 100 for r in range(65, 70)]
    g_vals = [ws_dcf.cell(64, c).value * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(65, 70)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=94.00,
        cbar_kws={"label": "Implied Share Price ($/sh)"}, linewidths=0.8, linecolor="white",
        annot_kws={"size": 10.0, "weight": "bold"}, ax=ax
    )
    # Highlight center cell (Base WACC 10.32%, g 2.75% = $72.88)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.8, fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.8, fontweight="bold", color=NAVY)
    ax.set_title("Figure 21 — DCF Perpetuity Sensitivity Matrix ($/share; Center Base = $72.88)", fontsize=12.0, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    finish_chart(fig, OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png", "EL_Financial_Model_2026-11-30.xlsx (DCF Tab Live SUMPRODUCT Grid; Spot = $114.94).")
    reg("chart_28_dcf_sensitivity_heatmap.png", "Figure 21 - DCF Sensitivity 5x5 Heatmap", "Valuation Analysis", "Model DCF Tab")

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($M)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C48"].value)
    pv_tv = float(ws_dcf["C47"].value)
    imp_ev = float(ws_dcf["C49"].value)
    g_debt = float(ws_dcf["C15"].value)
    cash_q1 = float(ws_dcf["C18"].value)
    imp_eq = float(ws_dcf["C57"].value)
    dcf_px = float(ws_dcf["C59"].value)

    wf_labels = ["PV of 5Y\nExplicit UFCF", "PV of\nTerminal Value", "Implied\nEnterprise Value", "Less: Gross\nFinancial Debt", "Plus: Q1 FY27\nCash & Equiv.", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, imp_ev, -g_debt, cash_q1, imp_eq]
    wf_bot = [0, pv_ufcf, 0, imp_ev - g_debt, imp_ev - g_debt, 0]
    wf_h = [pv_ufcf, pv_tv, imp_ev, g_debt, cash_q1, imp_eq]
    wf_col = [BLUE, SKY, NAVY, RED, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    xw = np.arange(len(wf_labels))
    ax.bar(xw, wf_h, bottom=wf_bot, width=0.56, color=wf_col, edgecolor="white")
    for i, (v, b, h) in enumerate(zip(wf_vals, wf_bot, wf_h)):
        top = b + h
        sign = "-" if v < 0 else ("+" if i in (1, 4) else "")
        ax.text(i, top + 600, f"{sign}${abs(v):,.0f}M", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color="#222222")
    ax.text(5, imp_eq / 2, f"÷ 367.79M sh\n= ${dcf_px:.2f}/sh", ha="center", va="center", color="white", fontweight="bold", fontsize=9.2)
    ax.set_xticks(xw); ax.set_xticklabels(wf_labels, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("USD Millions", fontweight="bold", color=NAVY)
    ax.set_ylim(0, imp_ev * 1.18)
    ax.set_title("Figure 22 — Base Case DCF Enterprise-to-Equity Value Bridge (Perpetuity Method)", fontsize=12.2, fontweight="bold", color=NAVY, pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_29_dcf_value_bridge_waterfall.png", "EL_Financial_Model_2026-11-30.xlsx (DCF Tab; WACC 10.32%, g 2.75%, SBC Expensed).")
    reg("chart_29_dcf_value_bridge_waterfall.png", "Figure 22 - DCF Enterprise-to-Equity Bridge Waterfall", "Valuation Analysis", "Model DCF Tab")

    # -------------------------------------------------------------------------
    # CHART 30: Peer Benchmarking Scatter — EBITDA Margin vs. EV/LTM EBITDA
    # -------------------------------------------------------------------------
    p_syms, p_ebm, p_mult, p_mcap = [], [], [], []
    for r in range(5, 15):
        p_syms.append(ws_comp.cell(r, 2).value)
        p_ebm.append(float(ws_comp.cell(r, 12).value) * 100)
        p_mult.append(float(ws_comp.cell(r, 14).value))
        p_mcap.append(float(ws_comp.cell(r, 4).value))
    el_ebm = float(ws_comp["L22"].value) * 100
    el_mult = float(ws_comp["N22"].value)

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    sizes = [max(70, min(650, mc / 450)) for mc in p_mcap]
    ax.scatter(p_ebm, p_mult, s=sizes, color=SKY, edgecolor=NAVY, linewidth=1.2, alpha=0.82, label="Global Peers (Bubble = Market Cap)")
    ax.scatter([el_ebm], [el_mult], s=260, color=RED, edgecolor="black", linewidth=1.5, zorder=6, label=f"Estée Lauder (EL: {el_ebm:.1f}% Adj. Margin, {el_mult:.1f}x)")
    for s, x0, y0 in zip(p_syms, p_ebm, p_mult):
        ax.annotate(s, (x0, y0), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color="#333333")
    ax.annotate("EL (LTM Adj.)", (el_ebm, el_mult), xytext=(7, 5), textcoords="offset points", fontsize=9.2, fontweight="bold", color=RED)
    med_eb = float(ws_comp["N18"].value)
    med_ebm = float(ws_comp["L18"].value) * 100
    ax.axhline(med_eb, color=GREY, linestyle="--", linewidth=1.0, label=f"Peer Median EV/EBITDA ({med_eb:.1f}x)")
    ax.axvline(med_ebm, color=GREY, linestyle=":", linewidth=1.0, label=f"Peer Median EBITDA Margin ({med_ebm:.1f}%)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", color=NAVY)
    ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold", color=NAVY)
    ax.set_title("Figure 23 — Relative Valuation Map: EBITDA Margin vs. EV / LTM EBITDA", fontsize=12.2, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, OUT_DIR / "chart_30_comps_growth_vs_multiple_scatter.png", "Yahoo Finance (yfinance) 2026-11-30; EL_Financial_Model_2026-11-30.xlsx (Comparable Companies Tab).")
    reg("chart_30_comps_growth_vs_multiple_scatter.png", "Figure 23 - Peer EBITDA Margin vs. EV/EBITDA Scatter", "Comparable Companies", "Model Comps Tab")

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    p_fpe = [float(ws_comp.cell(r, 15).value) for r in range(5, 15)]
    el_fpe = float(ws_comp["O22"].value)
    all_syms = p_syms + ["EL"]
    all_eveb = p_mult + [el_mult]
    all_fpe = p_fpe + [el_fpe]
    med_fpe = float(ws_comp["O18"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.9))
    idx1 = np.argsort(all_eveb)
    s1 = [all_syms[i] for i in idx1]; v1 = [all_eveb[i] for i in idx1]
    c1 = [RED if s == "EL" else BLUE for s in s1]
    ax1.barh(s1, v1, color=c1, height=0.62)
    ax1.axvline(med_eb, color=NAVY, linestyle="--", linewidth=1.3, label=f"Peer Median: {med_eb:.1f}x")
    for i, v in enumerate(v1):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold" if s1[i] == "EL" else "normal")
    ax1.set_xlim(0, 32); ax1.set_title("EV / LTM EBITDA (x)", fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", fontsize=8.2); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    idx2 = np.argsort(all_fpe)
    s2 = [all_syms[i] for i in idx2]; v2 = [all_fpe[i] for i in idx2]
    c2 = [RED if s == "EL" else TEAL for s in s2]
    ax2.barh(s2, v2, color=c2, height=0.62)
    ax2.axvline(med_fpe, color=NAVY, linestyle="--", linewidth=1.3, label=f"Peer Median: {med_fpe:.1f}x")
    for i, v in enumerate(v2):
        ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold" if s2[i] == "EL" else "normal")
    ax2.set_xlim(0, 40); ax2.set_title("Forward P/E (x)", fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", fontsize=8.2); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 24 — Global Prestige Beauty & Personal Care Peer Multiples vs. EL", fontsize=12.4, fontweight="bold", color=NAVY, y=1.01)
    finish_chart(fig, OUT_DIR / "chart_31_peer_multiples_comparison.png", "Yahoo Finance (yfinance) 2026-11-30; EL reflects LTM Adj. EBITDA & FY27E Adj. EPS ($3.43).")
    reg("chart_31_peer_multiples_comparison.png", "Figure 24 - Peer EV/EBITDA & Forward P/E Bar Chart", "Comparable Companies", "Model Comps Tab")

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    methods = [
        "52-Week Trading Range\n(Market Reference)",
        "Bear / Base / Bull\nScenario Range",
        "DCF — Exit Multiple\n(Cross-Check, 0% Wt.)",
        "Trading Comps — Forward P/E\n(FY28E Adj. EPS, 20% Wt.)",
        "Trading Comps — EV/EBITDA\n(FY28E Adj. EBITDA, 30% Wt.)",
        "DCF — Perpetuity Growth\n(Primary, 50% Wt.)",
        "BLENDED 12M TARGET\n(50% DCF / 30% EBITDA / 20% P/E)",
    ]
    lows = [66.22, 68.52, float(ws_val["B20"].value), float(ws_val["B19"].value), float(ws_val["B18"].value), float(ws_val["B17"].value), float(ws_val["B21"].value)]
    highs = [121.64, 116.87, float(ws_val["D20"].value), float(ws_val["D19"].value), float(ws_val["D18"].value), float(ws_val["D17"].value), float(ws_val["D21"].value)]
    bases = [114.94, 94.29, float(ws_val["C20"].value), float(ws_val["C19"].value), float(ws_val["C18"].value), float(ws_val["C17"].value), float(ws_val["C21"].value)]
    bar_colors = [LGREY, AMBER, GREY, TEAL, BLUE, SKY, NAVY]

    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    yf_pos = np.arange(len(methods))
    for i, (lo, hi, ba, col) in enumerate(zip(lows, highs, bases, bar_colors)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=col, alpha=0.86, edgecolor="#333333" if i == 6 else "none", linewidth=1.1)
        ax.scatter([ba], [i], color="white", edgecolor="black", s=45, zorder=5)
        lbl_box = dict(facecolor="white", edgecolor="none", alpha=0.85, pad=0.8)
        ax.text(lo - 1.5, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.4, fontweight="bold" if i == 6 else "normal", bbox=lbl_box, zorder=7)
        ax.text(hi + 1.5, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.4, fontweight="bold" if i == 6 else "normal", bbox=lbl_box, zorder=7)

    ax.axvline(114.94, color=RED, linestyle="--", linewidth=1.9, label="Current Price (2026-11-30): $114.94")
    ax.axvline(94.00, color="black", linestyle="-", linewidth=2.0, label="12M Price Target (Sell): $94.00 (-18.2%)")
    ax.set_xlim(48, 160)
    ax.set_yticks(yf_pos); ax.set_yticklabels(methods, fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Equity Value Per Diluted Share ($)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax.set_title("Figure 25 — Valuation Football Field: Intrinsic DCF, Trading Comps & Scenarios", fontsize=12.4, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    finish_chart(fig, OUT_DIR / "chart_32_valuation_football_field.png", "EL_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab); Spot as of 2026-11-30.")
    reg("chart_32_valuation_football_field.png", "Figure 25 - Valuation Football Field", "Valuation Summary", "Model Valuation Summary Tab")

    # Write chart_index.txt
    idx_lines = [
        "THE ESTÉE LAUDER COMPANIES INC. (NYSE: EL) — INSTITUTIONAL CHART INDEX",
        "Date: 2026-11-30 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        f"Total Generated Charts: {len(chart_log)}",
        "=" * 96,
        f"{'#':<4} {'Filename':<48} {'Section':<24} {'Source'}",
        "-" * 96,
    ]
    for i, (fn, fig_lbl, sec, src) in enumerate(chart_log, start=1):
        idx_lines.append(f"{i:<4} {fn:<48} {sec:<24} {src}")
    idx_lines += [
        "",
        "=" * 96,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer Acquisition / Cohort Retention (chart_09/19/20): Not disclosed in EL Form 10-K/10-Q (prestige retail/wholesale CPG business, not subscription SaaS).",
        "- Precedent M&A Multiples Chart: Omitted as standalone valuation weight is 0% due to ~82% Lauder family Class B voting control.",
        "- Historical 5Y Forward Multiple Bands (chart_34): Omitted due to FY2025 negative GAAP earnings distortion and unavailable verified historical consensus time-series.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(chart_log)} verified 300 DPI PNG charts and chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
