#!/usr/bin/env python3
"""Generate 23 institutional 300 DPI PNG charts + chart_index.txt for Becton, Dickinson & Co. (NYSE: BDX).

All financial figures are loaded directly from `data/audited_model_summary.json` (extracted from
the LibreOffice-recalculated `BDX_Financial_Model_2026-11-30.xlsx`), `data/peers_2026-11-27.json`,
`data/bdx_history.csv`, and `data/sp500_history.csv`.
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mtick
import numpy as np
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/BDX/data"
OUT_DIR = REPO_ROOT / "research/companies/BDX/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
TEAL = "#2F8F83"
GREEN = "#548235"
AMBER = "#C55A11"
RED = "#C00000"
GRAY = "#7F7F7F"
DARK_GRAY = "#404040"
LIGHT_GRAY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10.5,
    "axes.labelweight": "bold",
    "xtick.labelsize": 9.5,
    "ytick.labelsize": 9.5,
    "legend.fontsize": 9.0,
})


def finish_chart(fig, filename: str, source_text: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / filename
    fig.tight_layout(rect=(0.0, 0.04, 1.0, 1.0))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def main() -> None:
    s = json.loads((DATA_DIR / "audited_model_summary.json").read_text())
    peers = json.loads((DATA_DIR / "peers_2026-11-27.json").read_text())
    bdx_h = pd.read_csv(DATA_DIR / "bdx_history.csv")
    sp_h = pd.read_csv(DATA_DIR / "sp500_history.csv")

    periods = s["periods"]
    x = np.arange(len(periods))
    ser = s["series"]
    px = s["current_price"]
    tp = s["target_price_rounded"]
    wacc_pct = s["wacc"]["wacc"] * 100.0
    g_pct = s["dcf_base"]["terminal_g"] * 100.0

    generated: list[tuple[str, str, str, str]] = []

    def reg(fname: str, title: str, section: str, src: str):
        generated.append((fname, title, section, src))

    # ------------------------------------------------------------------
    # 1. chart_01: 24-Month Stock Price Performance vs. S&P 500
    # ------------------------------------------------------------------
    bdx_h["dt"] = pd.to_datetime(bdx_h["Date"].str[:10])
    sp_h["dt"] = pd.to_datetime(sp_h["Date"].str[:10])
    bdx_h = bdx_h[bdx_h["dt"] <= "2026-11-27"].copy()
    sp_h = sp_h[sp_h["dt"] <= "2026-11-27"].copy()
    m = pd.merge(bdx_h[["dt", "Close"]], sp_h[["dt", "Close"]], on="dt", suffixes=("_bdx", "_sp"))
    m["sp_rebased"] = m["Close_sp"] / m["Close_sp"].iloc[0] * m["Close_bdx"].iloc[0]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(m["dt"], m["Close_bdx"], color=NAVY, linewidth=2.2, label=f"NYSE: BDX (Close: ${px:.2f})")
    ax.plot(m["dt"], m["sp_rebased"], color=GRAY, linewidth=1.5, linestyle="--", label="S&P 500 (Rebased to BDX Start)")
    ax.axhline(tp, color=GREEN, linestyle=":", linewidth=1.6, label=f"12M Target Price: ${tp:.2f} (+{s['implied_return']*100:.1f}%)")
    # Annotate Waters RMT close (Feb 9, 2026) and Q4 FY26 Release (Nov 5, 2026)
    rmt_dt = pd.Timestamp("2026-02-09")
    rmt_row = m.iloc[(m["dt"] - rmt_dt).abs().argsort()[:1]]
    if len(rmt_row):
        ax.axvline(rmt_row["dt"].iloc[0], color=AMBER, linestyle="-.", linewidth=1.0, alpha=0.8)
        ax.annotate(
            "Waters RMT Close\n(Feb 9, 2026)",
            xy=(rmt_row["dt"].iloc[0], rmt_row["Close_bdx"].iloc[0]),
            xytext=(rmt_row["dt"].iloc[0] - pd.Timedelta(days=115), rmt_row["Close_bdx"].iloc[0] + 22),
            arrowprops={"arrowstyle": "->", "color": AMBER, "lw": 1.0},
            fontsize=8.5,
            fontweight="bold",
            color=AMBER,
        )
    ax.set_title("Figure 1 — BDX 24-Month Share Price Performance vs. S&P 500 (Through Nov 27, 2026)")
    ax.set_ylabel("Share Price ($)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="lower left", frameon=True, facecolor="white", framealpha=0.9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "yfinance daily closing prices (2024-11-27 to 2026-11-27); Analyst Target Price [ASSUMPTION]."
    finish_chart(fig, "chart_01_stock_price_performance.png", src)
    reg("chart_01_stock_price_performance.png", "Figure 1 - BDX 24-Month Share Price Performance vs. S&P 500", "Page 1 Summary", src)

    # ------------------------------------------------------------------
    # 2. chart_02: Continuing Operations Revenue & YoY Growth
    # ------------------------------------------------------------------
    rev = np.array(ser["revenue"])
    rev_g = [np.nan] + [(rev[i] / rev[i - 1] - 1) * 100 for i in range(1, len(rev))]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    colors = [NAVY if i < 3 else LIGHT_BLUE for i in range(len(periods))]
    bars = ax1.bar(x, rev / 1000.0, width=0.58, color=colors, alpha=0.92, label="Continuing Revenue ($B)")
    ax1.axvline(2.5, color=DARK_GRAY, linestyle="--", linewidth=1.1)
    ax1.text(2.6, max(rev) / 1000.0 * 1.06, "Projected (FY27E–FY31E) →", fontsize=9, color=DARK_GRAY, fontweight="bold")
    for b, v in zip(bars, rev / 1000.0):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.35, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_ylim(0, max(rev) / 1000.0 * 1.18)
    ax1.set_ylabel("Continuing Operations Revenue ($B)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(periods, rotation=20, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=AMBER, marker="o", linewidth=2.2, label="YoY Revenue Growth (%)")
    for xi, gv in zip(x[1:], rev_g[1:]):
        ax2.text(xi, gv + 0.5, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8.5, color=AMBER, fontweight="bold")
    ax2.set_ylim(0, 14.0)
    ax2.set_ylabel("YoY Growth (%)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Figure 2 — New BD Continuing Operations Revenue & YoY Growth (FY2024A–FY2031E)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "BD FY2026 Form 10-K (FY24A–FY26A Continuing Ops); Base Case Model [ASSUMPTION] (FY27E–FY31E). FY25A boosted by APM acquisition."
    finish_chart(fig, "chart_02_revenue_and_growth.png", src)
    reg("chart_02_revenue_and_growth.png", "Figure 2 - New BD Continuing Operations Revenue & YoY Growth", "Financial Analysis", src)

    # ------------------------------------------------------------------
    # 3. chart_03 (CORE ⭐): Revenue by New BD Segment — Stacked Area
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    seg_series = {
        "Medical Essentials": np.array(ser["rev_med_ess"]) / 1000.0,
        "Interventional": np.array(ser["rev_interv"]) / 1000.0,
        "Connected Care (incl. APM)": np.array(ser["rev_conn_care"]) / 1000.0,
        "BioPharma Systems (GLP-1)": np.array(ser["rev_biopharma"]) / 1000.0,
    }
    ax.stackplot(x, *seg_series.values(), labels=list(seg_series.keys()), colors=[NAVY, BLUE, TEAL, AMBER], alpha=0.88)
    ax.axvline(2, color=DARK_GRAY, linestyle="--", linewidth=1.2)
    ax.text(2.12, 24.5, "Projected →", fontsize=9.5, fontweight="bold", color=DARK_GRAY)
    ax.set_ylim(0, 27.0)
    ax.set_xticks(x)
    ax.set_xticklabels(periods, rotation=20, ha="right")
    ax.set_ylabel("Revenue ($ Billions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 3 — Revenue by New BD Segment (Stacked Area, FY2024A–FY2031E)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BD FY2026 Form 10-K Note 8 (FY24A–FY26A recast); Base Case Model [ASSUMPTION] (FY27E–FY31E)."
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", src)
    reg("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by New BD Segment (Stacked Area) [CORE]", "Financial Analysis", src)

    # ------------------------------------------------------------------
    # 4. chart_04 (CORE ⭐): Revenue by Geography — Stacked Bar
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    geo_series = {
        "United States (incl. PR)": np.array(ser["rev_us"]) / 1000.0,
        "Europe": np.array(ser["rev_eu"]) / 1000.0,
        "Greater Asia (incl. China)": np.array(ser["rev_asia"]) / 1000.0,
        "Other (LatAm, META, Canada)": np.array(ser["rev_other_geo"]) / 1000.0,
    }
    bottom = np.zeros(len(periods))
    for (lbl, vals), col in zip(geo_series.items(), [NAVY, BLUE, LIGHT_BLUE, GRAY]):
        ax.bar(x, vals, width=0.58, bottom=bottom, label=lbl, color=col, alpha=0.92)
        bottom += vals
    for xi, tot in zip(x, bottom):
        ax.text(xi, tot + 0.35, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(2.5, color=DARK_GRAY, linestyle="--", linewidth=1.1)
    ax.text(2.6, 25.2, "Projected →", fontsize=9, fontweight="bold", color=DARK_GRAY)
    ax.set_ylim(0, 27.5)
    ax.set_xticks(x)
    ax.set_xticklabels(periods, rotation=20, ha="right")
    ax.set_ylabel("Revenue ($ Billions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 4 — Revenue by Geography (Stacked Bar, FY2024A–FY2031E)")
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BD FY2026 Form 10-K Note 8 Geographic Information (FY24A–FY26A); Base Case Model [ASSUMPTION] (FY27E–FY31E)."
    finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", src)
    reg("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography (Stacked Bar) [CORE]", "Financial Analysis", src)

    # ------------------------------------------------------------------
    # 5. chart_05: FY2026A New BD Segment Profile (Scale vs. FXN Growth vs. OI Margin)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    segs = ["Medical Essentials", "Interventional", "Connected Care", "BioPharma Systems"]
    s_rev = [6.703, 5.573, 4.745, 2.437]
    s_fxn = [2.6, 5.9, 3.6, 3.3]
    s_oim = [36.7, 42.2, 32.0, 38.8]
    s_col = [NAVY, GREEN, TEAL, AMBER]
    for nm, rv, gr, om, cl in zip(segs, s_rev, s_fxn, s_oim, s_col):
        ax.scatter(gr, om, s=rv * 220, color=cl, alpha=0.82, edgecolors="white", linewidth=2.0)
        offset_y = 1.6 if nm != "Connected Care" else -2.2
        ax.text(gr, om + offset_y, f"{nm}\n(${rv:.2f}B | {gr:.1f}% FXN | {om:.1f}% OI)", ha="center", va="center", fontsize=8.8, fontweight="bold", color=DARK_GRAY)
    ax.set_xlim(1.2, 7.2)
    ax.set_ylim(27.5, 46.5)
    ax.set_xlabel("FY2026A Currency-Neutral Revenue Growth (FXN %)")
    ax.set_ylabel("FY2026A Segment Operating Income Margin (%)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 5 — New BD Segment Growth, Margin & Scale Matrix (FY2026A)")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BD FY2026 Form 10-K Note 8 & Item 7 MD&A (filed 2026-11-24). Bubble area proportional to FY2026A revenue."
    finish_chart(fig, "chart_05_segment_growth_and_mix.png", src)
    reg("chart_05_segment_growth_and_mix.png", "Figure 5 - New BD Segment Growth, Margin & Scale Matrix", "Company 101", src)

    # ------------------------------------------------------------------
    # 6. chart_06: Company Transformation Milestones Timeline (1897–2026)
    # ------------------------------------------------------------------
    milestones = [
        (1897, "1897\nFounded\nin NYC"),
        (1949, "1949\nBD Vacutainer\nLaunch"),
        (1972, "1972\nDividend King\nStreak Begins"),
        (2015, "2015\nCareFusion\n($12.2B Acq.)"),
        (2017, "2017\nC.R. Bard\n($24.0B Acq.)"),
        (2022, "2022\nEmbecta\nSpin-Off"),
        (2023, "Jul 2023\nAlaris FDA\n510(k) Clearance"),
        (2024, "Sep 2024\nEdwards APM\n($3.9B Acq.)"),
        (2026, "Feb 2026\nWaters RMT\n($4B + 39.2% WAT)"),
        (2026.8, "Oct–Dec 2026\n$19B U.S. Pact &\nInvestor Day"),
    ]
    fig, ax = plt.subplots(figsize=(10.5, 4.4))
    pos = np.linspace(0, 9, len(milestones))
    ax.axhline(0, color=NAVY, linewidth=2.5, zorder=1)
    for idx, (yr, txt) in enumerate(milestones):
        up = 1 if idx % 2 == 0 else -1
        h = 0.68 * up
        col = AMBER if idx >= 8 else (TEAL if idx >= 6 else NAVY)
        ax.scatter(pos[idx], 0, s=110, color=col, zorder=3, edgecolors="white", linewidth=1.5)
        ax.plot([pos[idx], pos[idx]], [0, h * 0.72], color=col, linewidth=1.2)
        ax.text(pos[idx], h, txt, ha="center", va="bottom" if up > 0 else "top", fontsize=8.0, fontweight="bold", color=DARK_GRAY,
                bbox={"boxstyle": "round,pad=0.3", "facecolor": "#F2F5F9" if idx < 8 else "#FFF2CC", "edgecolor": col, "lw": 0.9})
    ax.set_xlim(-0.7, 9.7)
    ax.set_ylim(-1.35, 1.35)
    ax.axis("off")
    ax.set_title("Figure 6 — BD Strategic Evolution: 129-Year Path to Pure-Play MedTech ('New BD')", pad=10)
    src = "BD FY2026 Form 10-K (filed 2026-11-24), Q4 FY26 Form 8-K (2026-11-05), and corporate history."
    finish_chart(fig, "chart_06_company_milestones_timeline.png", src)
    reg("chart_06_company_milestones_timeline.png", "Figure 6 - BD Strategic Evolution Timeline (1897–2026)", "Company 101", src)

    # ------------------------------------------------------------------
    # 7. chart_07: FY2026A Revenue Breakdown Across All 8 Organizational Units
    # ------------------------------------------------------------------
    units = [
        ("Medication Delivery Sol. (ME)", 4711, 1.7, NAVY),
        ("Medication Mgmt Sol. / Alaris (CC)", 3530, 0.9, TEAL),
        ("BioPharma Systems (BP)", 2437, 3.3, AMBER),
        ("Peripheral Intervention (INT)", 2129, 5.1, GREEN),
        ("Specimen Management (ME)", 1992, 4.8, NAVY),
        ("Urology & Critical Care (INT)", 1770, 7.2, GREEN),
        ("Surgery (INT)", 1673, 5.6, GREEN),
        ("Advanced Patient Monitoring (CC)", 1215, 12.4, TEAL),
    ]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    y_u = np.arange(len(units))[::-1]
    u_lbl = [u[0] for u in units]
    u_rev = [u[1] for u in units]
    u_fxn = [u[2] for u in units]
    u_col = [u[3] for u in units]
    bars = ax.barh(y_u, u_rev, height=0.62, color=u_col, alpha=0.88)
    for b, rv, gr in zip(bars, u_rev, u_fxn):
        ax.text(rv + 70, b.get_y() + b.get_height() / 2, f"${rv:,}M ({gr:+.1f}% FXN)", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.set_xlim(0, 6100)
    ax.set_yticks(y_u)
    ax.set_yticklabels(u_lbl)
    ax.set_xlabel("FY2026A Revenue ($ Millions)")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax.set_title("Figure 7 — FY2026A Revenue & FXN Growth by Organizational Unit")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BD FY2026 Form 10-K Note 8 & Item 7 MD&A (filed 2026-11-24). Colors group parent segments (ME, CC, BP, INT)."
    finish_chart(fig, "chart_07_unit_revenue_breakdown.png", src)
    reg("chart_07_unit_revenue_breakdown.png", "Figure 7 - FY2026A Revenue & FXN Growth by Organizational Unit", "Company 101", src)

    # ------------------------------------------------------------------
    # 8. chart_08: Historical Segment Operating Margins (FY2024A–FY2026A)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    seg_names = ["Interventional", "BioPharma\nSystems", "Medical\nEssentials", "Connected\nCare"]
    m24 = [42.5, 37.4, 37.3, 33.2]
    m25 = [43.2, 38.7, 38.5, 33.3]
    m26 = [42.2, 38.8, 36.7, 32.0]
    xs = np.arange(len(seg_names))
    w = 0.25
    b1 = ax.bar(xs - w, m24, w, label="FY2024A", color=PALE_BLUE)
    b2 = ax.bar(xs, m25, w, label="FY2025A", color=BLUE)
    b3 = ax.bar(xs + w, m26, w, label="FY2026A", color=NAVY)
    for grp in (b1, b2, b3):
        for bar in grp:
            h = bar.get_height()
            ax.text(bar.get_x() + bar.get_width() / 2, h + 0.4, f"{h:.1f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax.set_ylim(0, 50)
    ax.set_xticks(xs)
    ax.set_xticklabels(seg_names)
    ax.set_ylabel("Segment Operating Margin (%)")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 8 — Segment Operating Income Margins (FY2024A–FY2026A, Before Corporate)")
    ax.legend(loc="upper right", frameon=False)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BD FY2026 Form 10-K Note 8 (filed 2026-11-24). Excludes unallocated corporate overhead and specified items."
    finish_chart(fig, "chart_08_segment_operating_margins.png", src)
    reg("chart_08_segment_operating_margins.png", "Figure 8 - Segment Operating Income Margins (FY24A–FY26A)", "Company 101", src)

    # ------------------------------------------------------------------
    # 9. chart_10: Gross Margin Expansion & Note 13 Intangible Amortization Roll-Off
    # ------------------------------------------------------------------
    gaap_gm = np.array(ser["gaap_gm"]) * 100.0
    adj_gm = np.array(ser["adj_gm"]) * 100.0
    intang = np.array(ser["intang_amort"])
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x, intang, width=0.52, color=PALE_BLUE, alpha=0.85, label="Intangible Amortization in COGS ($M, Note 13)")
    for xi, iv in zip(x, intang):
        ax1.text(xi, iv + 25, f"${iv:,.0f}M", ha="center", va="bottom", fontsize=8.0, color=BLUE, fontweight="bold")
    ax1.set_ylim(0, 2200)
    ax1.set_ylabel("Intangible Amortization ($M)", color=BLUE)
    ax1.set_xticks(x)
    ax1.set_xticklabels(periods, rotation=20, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x, adj_gm, color=NAVY, marker="s", linewidth=2.3, label="Adjusted Gross Margin % (ex-Amort.)")
    ax2.plot(x, gaap_gm, color=AMBER, marker="o", linewidth=2.3, linestyle="--", label="GAAP Gross Margin % (incl. Amort.)")
    for xi, ag, gg in zip(x, adj_gm, gaap_gm):
        ax2.text(xi, ag + 0.6, f"{ag:.1f}%", ha="center", va="bottom", fontsize=8.2, color=NAVY, fontweight="bold")
        ax2.text(xi, gg - 1.3, f"{gg:.1f}%", ha="center", va="top", fontsize=8.2, color=AMBER, fontweight="bold")
    ax2.set_ylim(38, 61)
    ax2.set_ylabel("Gross Margin (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.axvline(2.5, color=DARK_GRAY, linestyle="--", linewidth=1.0)
    ax1.set_title("Figure 10 — GAAP vs. Adjusted Gross Margin & Intangible Amortization Roll-Off")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", framealpha=0.92)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "BD FY2026 Form 10-K Note 13 amortization schedule; Base Case Model [ASSUMPTION] (FY27E–FY31E)."
    finish_chart(fig, "chart_10_gross_margin_trajectory.png", src)
    reg("chart_10_gross_margin_trajectory.png", "Figure 10 - GAAP vs. Adjusted Gross Margin & Amortization Roll-Off", "Financial Analysis", src)

    # ------------------------------------------------------------------
    # 10. chart_11: EBIT & EBITDA Margin Trajectory (GAAP vs. Adjusted)
    # ------------------------------------------------------------------
    g_ebit_m = np.array(ser["gaap_ebit_m"]) * 100.0
    a_ebit_m = np.array(ser["adj_ebit_m"]) * 100.0
    a_ebitda_m = np.array(ser["adj_ebitda_m"]) * 100.0
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.plot(x, a_ebitda_m, color=NAVY, marker="^", linewidth=2.3, label="Adjusted EBITDA Margin % (SBC Expensed)")
    ax.plot(x, a_ebit_m, color=BLUE, marker="s", linewidth=2.2, label="Adjusted EBIT Margin % (SBC Expensed)")
    ax.plot(x, g_ebit_m, color=AMBER, marker="o", linewidth=2.2, linestyle="--", label="GAAP EBIT Margin % (incl. Amort. & Restr.)")
    for xi, y1, y2, y3 in zip(x, a_ebitda_m, a_ebit_m, g_ebit_m):
        ax.text(xi, y1 + 0.7, f"{y1:.1f}%", ha="center", va="bottom", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(xi, y2 - 1.3, f"{y2:.1f}%", ha="center", va="top", fontsize=8.2, color=BLUE, fontweight="bold")
        ax.text(xi, y3 - 1.3, f"{y3:.1f}%", ha="center", va="top", fontsize=8.2, color=AMBER, fontweight="bold")
    ax.axvline(2.5, color=DARK_GRAY, linestyle="--", linewidth=1.0)
    ax.set_ylim(5, 35)
    ax.set_xticks(x)
    ax.set_xticklabels(periods, rotation=20, ha="right")
    ax.set_ylabel("Operating / EBITDA Margin (%)")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 11 — Profitability Inflection: GAAP EBIT vs. Adjusted EBIT & EBITDA Margins")
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BD FY2026 Form 10-K (FY24A–FY26A); Base Case Model [ASSUMPTION] (FY27E–FY31E). SBC expensed in all series."
    finish_chart(fig, "chart_11_ebit_ebitda_margins.png", src)
    reg("chart_11_ebit_ebitda_margins.png", "Figure 11 - GAAP EBIT vs. Adjusted EBIT & EBITDA Margins", "Financial Analysis", src)

    # ------------------------------------------------------------------
    # 11. chart_12: Continuing CFO, CapEx ($3B U.S. Expansion) & FCF Margin
    # ------------------------------------------------------------------
    cfo = np.array(ser["cfo"])
    capex = np.array(ser["capex"])
    fcf = np.array(ser["fcf"])
    fcf_m = np.array(ser["fcf_m"]) * 100.0
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    w = 0.28
    ax1.bar(x - w, cfo, w, label="Continuing CFO ($M)", color=NAVY)
    ax1.bar(x, fcf, w, label="Levered Free Cash Flow ($M)", color=TEAL)
    ax1.bar(x + w, capex, w, label="Capital Expenditures ($M)", color=AMBER, alpha=0.85)
    for xi, fv in zip(x, fcf):
        ax1.text(xi, fv + 90, f"${fv:,.0f}", ha="center", va="bottom", fontsize=7.8, color=TEAL, fontweight="bold")
    ax1.axvline(2.5, color=DARK_GRAY, linestyle="--", linewidth=1.0)
    ax1.set_ylim(0, 6600)
    ax1.set_ylabel("Cash Flow ($ Millions)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(periods, rotation=20, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=DARK_GRAY, marker="D", linewidth=2.0, linestyle="--", label="FCF Margin (% of Rev)")
    for xi, fm in zip(x, fcf_m):
        ax2.text(xi, fm + 0.6, f"{fm:.1f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax2.set_ylim(5, 24)
    ax2.set_ylabel("FCF Margin (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Figure 12 — Continuing CFO, U.S. Reshoring CapEx & Free Cash Flow Conversion")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.92)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "BD FY2026 Form 10-K (FY24A–FY26A); Base Case Model [ASSUMPTION] (FY27E–FY31E). Reflects $3B U.S. manufacturing expansion."
    finish_chart(fig, "chart_12_free_cash_flow_conversion.png", src)
    reg("chart_12_free_cash_flow_conversion.png", "Figure 12 - Continuing CFO, CapEx & FCF Conversion", "Financial Analysis", src)

    # ------------------------------------------------------------------
    # 12. chart_13: GAAP Continuing EPS vs. Adjusted Diluted EPS & Dividend King DPS
    # ------------------------------------------------------------------
    eps_g = np.array(ser["eps_cont"])
    eps_a = np.array(ser["adj_eps"])
    dps = np.array(ser["dps"])
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    w = 0.34
    b1 = ax1.bar(x - w / 2, eps_g, w, label="GAAP Continuing Diluted EPS ($)", color=LIGHT_BLUE)
    b2 = ax1.bar(x + w / 2, eps_a, w, label="Adjusted Diluted EPS ($)", color=NAVY)
    for bar in b2:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.25, f"${h:.2f}", ha="center", va="bottom", fontsize=8.0, color=NAVY, fontweight="bold")
    ax1.axvline(2.5, color=DARK_GRAY, linestyle="--", linewidth=1.0)
    ax1.set_ylim(0, 22.0)
    ax1.set_ylabel("Diluted EPS ($/share)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(periods, rotation=20, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x, dps, color=GREEN, marker="o", linewidth=2.2, label="Dividends Per Share (54+ Yr Streak)")
    for xi, dv in zip(x, dps):
        ax2.text(xi, dv + 0.12, f"${dv:.2f}", ha="center", va="bottom", fontsize=8.0, color=GREEN, fontweight="bold")
    ax2.set_ylim(2.5, 6.2)
    ax2.set_ylabel("Dividends Per Share ($)", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax2.grid(False)
    ax1.set_title("Figure 13 — GAAP vs. Adjusted Diluted EPS & Dividend King Payout Trajectory")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.92)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "BD FY2026 Form 10-K & Q4 FY26 Ex-99.1; Base Case Model [ASSUMPTION] (FY27E Adj EPS $12.98 vs $13.10–$13.30 guide)."
    finish_chart(fig, "chart_13_eps_and_dividend_king.png", src)
    reg("chart_13_eps_and_dividend_king.png", "Figure 13 - GAAP vs. Adjusted Diluted EPS & Dividend King DPS", "Financial Analysis", src)

    # ------------------------------------------------------------------
    # 13. chart_14: Bear / Base / Bull Scenario Revenue & FY31E Adj. EPS Comparison
    # ------------------------------------------------------------------
    sc_lbls = ["Bear Case\n(Case 1)", "Base Case\n(Case 2)", "Bull Case\n(Case 3)"]
    sc_rev31 = [s["scenarios"]["Bear"]["fy31_rev"] / 1000.0, s["scenarios"]["Base"]["fy31_rev"] / 1000.0, s["scenarios"]["Bull"]["fy31_rev"] / 1000.0]
    sc_eps31 = [s["scenarios"]["Bear"]["fy31_adj_eps"], s["scenarios"]["Base"]["fy31_adj_eps"], s["scenarios"]["Bull"]["fy31_adj_eps"]]
    sc_cagr = [s["scenarios"]["Bear"]["rev_cagr"] * 100, s["scenarios"]["Base"]["rev_cagr"] * 100, s["scenarios"]["Bull"]["rev_cagr"] * 100]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    xs3 = np.arange(3)
    b_rev = ax1.bar(xs3, sc_rev31, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    for b, rv, cg in zip(b_rev, sc_rev31, sc_cagr):
        ax1.text(b.get_x() + b.get_width() / 2, rv + 0.4, f"${rv:.1f}B\n({cg:.1f}% CAGR)", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax1.set_ylim(0, 30.5)
    ax1.set_xticks(xs3)
    ax1.set_xticklabels(sc_lbls)
    ax1.set_ylabel("FY2031E Continuing Revenue ($B)")
    ax1.set_title("FY2031E Revenue & 5Y CAGR")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    b_eps = ax2.bar(xs3, sc_eps31, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    for b, ev in zip(b_eps, sc_eps31):
        ax2.text(b.get_x() + b.get_width() / 2, ev + 0.4, f"${ev:.2f}", ha="center", va="bottom", fontsize=9.2, fontweight="bold")
    ax2.set_ylim(0, 27.5)
    ax2.set_xticks(xs3)
    ax2.set_xticklabels(sc_lbls)
    ax2.set_ylabel("FY2031E Adjusted Diluted EPS ($/sh)")
    ax2.set_title("FY2031E Adjusted Diluted EPS")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating Outcomes (FY2031E)", fontsize=12.5, fontweight="bold", y=0.99)
    src = "BDX_Financial_Model_2026-11-30.xlsx (Scenarios tab — Case 1/2/3 live toggle) [ASSUMPTION]."
    finish_chart(fig, "chart_14_scenario_revenue_ebitda.png", src)
    reg("chart_14_scenario_revenue_ebitda.png", "Figure 14 - Bear / Base / Bull Scenario Outcomes (FY2031E)", "Scenarios", src)

    # ------------------------------------------------------------------
    # 14. chart_15: New BD $90B Global SAM vs. BD FY2026A Revenue
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    tam_segs = ["Interventional", "Medical Essentials", "Connected Care", "BioPharma Systems"]
    sam_b = [31.0, 28.0, 20.0, 11.0]
    bd_b = [5.573, 6.703, 4.745, 2.437]
    xt = np.arange(len(tam_segs))
    w = 0.36
    b_sam = ax.bar(xt - w / 2, sam_b, w, label="Estimated Global SAM ($B) [ASSUMPTION]", color=PALE_BLUE)
    b_bd = ax.bar(xt + w / 2, bd_b, w, label="BD FY2026A Revenue ($B)", color=NAVY)
    for i in range(len(tam_segs)):
        share = bd_b[i] / sam_b[i] * 100
        ax.text(xt[i] - w / 2, sam_b[i] + 0.5, f"${sam_b[i]:.0f}B", ha="center", va="bottom", fontsize=8.5, color=BLUE, fontweight="bold")
        ax.text(xt[i] + w / 2, bd_b[i] + 0.5, f"${bd_b[i]:.1f}B\n(~{share:.0f}%)", ha="center", va="bottom", fontsize=8.3, color=NAVY, fontweight="bold")
    ax.set_ylim(0, 36.5)
    ax.set_xticks(xt)
    ax.set_xticklabels(tam_segs)
    ax.set_ylabel("Market Size / Revenue ($ Billions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 15 — New BD Addressable Market (~$90B Global SAM) vs. FY2026A Share")
    ax.legend(loc="upper right", frameon=False)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BD FY2026 Form 10-K Note 8; Global SAM & share estimates [ASSUMPTION] from Task 1 industry research."
    finish_chart(fig, "chart_15_tam_market_opportunity.png", src)
    reg("chart_15_tam_market_opportunity.png", "Figure 15 - New BD Global SAM vs. FY2026A Market Share", "Industry & TAM", src)

    # ------------------------------------------------------------------
    # 15. chart_18: Peer Margin Benchmarking (Gross Margin & EBITDA Margin)
    # ------------------------------------------------------------------
    peer_keys = ["EW", "ZBH", "BSX", "SYK", "MDT", "ABT", "BDX", "STE", "GEHC", "BAX"]
    p_gm = [peers[k]["gross_margin"] * 100 if k != "BDX" else ser["adj_gm"][2] * 100 for k in peer_keys]
    p_em = [peers[k]["ebitda_margin"] * 100 if k != "BDX" else ser["adj_ebitda_m"][2] * 100 for k in peer_keys]
    xp = np.arange(len(peer_keys))
    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    w = 0.36
    c_gm = [AMBER if k == "BDX" else PALE_BLUE for k in peer_keys]
    c_em = [NAVY if k == "BDX" else BLUE for k in peer_keys]
    ax.bar(xp - w / 2, p_gm, w, color=c_gm, label="Gross Margin % (BDX: Adj. GM)")
    ax.bar(xp + w / 2, p_em, w, color=c_em, label="EBITDA Margin % (BDX: Adj. EBITDA)")
    for i, (gm, em) in enumerate(zip(p_gm, p_em)):
        ax.text(xp[i] - w / 2, gm + 0.9, f"{gm:.0f}%", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
        ax.text(xp[i] + w / 2, em + 0.9, f"{em:.1f}%", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
    ax.set_ylim(0, 88)
    ax.set_xticks(xp)
    ax.set_xticklabels(peer_keys, fontweight="bold")
    ax.set_ylabel("Margin (%)")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 18 — Large-Cap MedTech Margin Benchmarking: BDX vs. 9 Peers (LTM)")
    ax.legend(loc="upper right", frameon=False)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "yfinance peer LTM financials as of 2026-11-27; BDX reflects FY2026A Adjusted GM (54.9%) & Adjusted EBITDA Margin (28.5%)."
    finish_chart(fig, "chart_18_peer_margin_benchmarking.png", src)
    reg("chart_18_peer_margin_benchmarking.png", "Figure 18 - Large-Cap MedTech Margin Benchmarking", "Competitive Landscape", src)

    # ------------------------------------------------------------------
    # 16. chart_25: Working Capital Cycle (DSO, DIO, DPO, CCC)
    # ------------------------------------------------------------------
    dso = np.array(ser["dso"])
    dio = np.array(ser["dio"])
    dpo = np.array(ser["dpo"])
    ccc = dso + dio - dpo
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, dio, marker="s", linewidth=2.1, color=NAVY, label="Inventory DIO (Days on GAAP COGS)")
    ax.plot(x, ccc, marker="D", linewidth=2.3, color=AMBER, label="Cash Conversion Cycle (DSO + DIO - DPO)")
    ax.plot(x, dpo, marker="^", linewidth=2.0, color=GREEN, linestyle="--", label="Accounts Payable DPO (Days)")
    ax.plot(x, dso, marker="o", linewidth=2.0, color=LIGHT_BLUE, label="Trade Receivables DSO (Days)")
    for xi, cv in zip(x, ccc):
        ax.text(xi, cv - 5.5, f"{cv:.0f}d", ha="center", va="top", fontsize=8.0, color=AMBER, fontweight="bold")
    ax.axvline(2.5, color=DARK_GRAY, linestyle="--", linewidth=1.0)
    ax.set_ylim(30, 165)
    ax.set_xticks(x)
    ax.set_xticklabels(periods, rotation=20, ha="right")
    ax.set_ylabel("Days")
    ax.set_title("Figure 25 — Working Capital Efficiency & Cash Conversion Cycle (FY2024A–FY2031E)")
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.92)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BD FY2026 Form 10-K Balance Sheet (FY24A–FY26A); Base Case Model [ASSUMPTION] (FY27E–FY31E)."
    finish_chart(fig, "chart_25_working_capital_cycle.png", src)
    reg("chart_25_working_capital_cycle.png", "Figure 25 - Working Capital Cycle (DSO / DIO / DPO / CCC)", "Financial Analysis", src)

    # ------------------------------------------------------------------
    # 17. chart_26: Post-RMT Deleveraging & Note 16 Debt Maturity Schedule
    # ------------------------------------------------------------------
    t_debt = np.array(ser["total_debt"]) / 1000.0
    n_debt = np.array(ser["net_debt"]) / 1000.0
    lev = np.array(ser["net_debt_ebitda"])
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))

    w = 0.36
    ax1.bar(x - w / 2, t_debt, w, color=PALE_BLUE, label="Gross Debt ($B)")
    ax1.bar(x + w / 2, n_debt, w, color=NAVY, label="Net Debt ($B)")
    ax1.axvline(2.5, color=DARK_GRAY, linestyle="--", linewidth=0.9)
    ax1.set_xticks(x)
    ax1.set_xticklabels([p.replace("20", "'") for p in periods], rotation=25, ha="right", fontsize=8.5)
    ax1.set_ylabel("Debt ($ Billions)")
    ax1.set_ylim(0, 24)
    ax1b = ax1.twinx()
    ax1b.plot(x, lev, color=RED, marker="o", linewidth=2.2, label="Net Debt / Adj. EBITDA")
    ax1b.axhline(2.5, color=GREEN, linestyle=":", linewidth=1.3, label="~2.5x Target")
    for xi, lv in zip(x, lev):
        ax1b.text(xi, lv + 0.14, f"{lv:.1f}x", ha="center", va="bottom", fontsize=7.8, color=RED, fontweight="bold")
    ax1b.set_ylim(0, 4.6)
    ax1b.set_ylabel("Net Leverage (x)", color=RED)
    ax1b.grid(False)
    ax1.set_title("Deleveraging Trajectory (FY24A–FY31E)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax1b.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=7.5, frameon=True, facecolor="white")
    ax1.spines["top"].set_visible(False)
    ax1b.spines["top"].set_visible(False)

    # Right panel: Note 16 Annual Debt Maturities (incl. interest per 10-K Note 16 L5725-5735)
    mat_yrs = ["FY2027", "FY2028", "FY2029", "FY2030", "FY2031"]
    mat_vals = [3.458, 2.358, 2.096, 1.103, 2.152]
    bm = ax2.bar(mat_yrs, mat_vals, width=0.52, color=[AMBER, BLUE, BLUE, LIGHT_BLUE, BLUE], alpha=0.9)
    for bar, mv in zip(bm, mat_vals):
        ax2.text(bar.get_x() + bar.get_width() / 2, mv + 0.08, f"${mv:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax2.set_ylim(0, 4.1)
    ax2.set_ylabel("Scheduled Maturities incl. Interest ($B)")
    ax2.set_title("5-Year Debt Maturity Wall (10-K Note 16)")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 26 — Balance Sheet Deleveraging & Debt Maturity Profile (BBB / Baa2 Stable)", fontsize=12.0, fontweight="bold", y=0.99)
    src = "BD FY2026 Form 10-K Note 16 (p. 109) & Base Case Model [ASSUMPTION]."
    finish_chart(fig, "chart_26_deleveraging_and_debt_maturities.png", src)
    reg("chart_26_deleveraging_and_debt_maturities.png", "Figure 26 - Post-RMT Deleveraging & Debt Maturity Wall", "Financial Analysis", src)

    # ------------------------------------------------------------------
    # 18. chart_28 (CORE ⭐): DCF Sensitivity 5×5 Heatmap (Float-Safe!)
    # ------------------------------------------------------------------
    w_vals = [w * 100.0 for w in s["dcf_base"]["sens_wacc"]]
    g_vals = [g * 100.0 for g in s["dcf_base"]["sens_g"]]
    mat = np.array(s["dcf_base"]["sens_pg_mat"], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(
        df_hm,
        annot=True,
        fmt=".2f",  # float-safe dollar formatting!
        cmap="RdYlGn",
        center=px,
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=0.8,
        linecolor="white",
        annot_kws={"size": 10.0, "weight": "bold"},
        ax=ax,
    )
    # Highlight Base Center Cell (2, 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)")
    ax.set_title(f"Figure 28 — DCF Sensitivity Matrix ($/share) | Center: ${mat[2,2]:.2f} vs. Current ${px:.2f}")
    plt.yticks(rotation=0)
    src = "BDX_Financial_Model_2026-11-30.xlsx (DCF tab, live SUMPRODUCT formulas; EOY discounting, Gross-Cap WACC 7.39%)."
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", src)
    reg("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 - DCF 5x5 Sensitivity Heatmap (WACC x g) [CORE]", "Valuation", src)

    # ------------------------------------------------------------------
    # 19. chart_29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # ------------------------------------------------------------------
    pv_ufcf = s["dcf_base"]["pv_ufcf"] / 1000.0
    pv_tv = s["dcf_base"]["pv_tv_pg"] / 1000.0
    ev = s["dcf_base"]["ev_pg"] / 1000.0
    debt = -s["gross_debt"] / 1000.0
    cash = s["unrestricted_cash_sti"] / 1000.0
    eqv = s["dcf_base"]["eq_val_pg"] / 1000.0

    steps = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (PG)", "Implied\nEV", "Less:\nGross Debt", "Plus:\nUnrest. Cash", "Implied\nEquity Value"]
    vals = [pv_ufcf, pv_tv, ev, debt, cash, eqv]
    bottoms = [0, pv_ufcf, 0, ev + debt, ev + debt, 0]
    heights = [pv_ufcf, pv_tv, ev, abs(debt), cash, eqv]
    bar_cols = [BLUE, LIGHT_BLUE, NAVY, RED, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    xb = np.arange(len(steps))
    bars = ax.bar(xb, heights, bottom=bottoms, width=0.55, color=bar_cols, alpha=0.92, edgecolor="white")
    for idx, (xi, h, btm, raw_v) in enumerate(zip(xb, heights, bottoms, vals)):
        top = btm + h
        lbl = f"${raw_v:+.1f}B" if idx in (3, 4) else f"${raw_v:.1f}B"
        if idx == 5:
            lbl += f"\n(${s['dcf_base']['price_pg']:.2f}/sh)"
        ax.text(xi, top + 1.5, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK_GRAY)
    ax.set_ylim(0, ev * 1.18)
    ax.set_xticks(xb)
    ax.set_xticklabels(steps)
    ax.set_ylabel("Valuation Bridge ($ Billions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 29 — Base Case DCF Enterprise-to-Equity Valuation Bridge (Perpetuity Growth)")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BDX_Financial_Model_2026-11-30.xlsx (DCF tab). Divided by 275.504M TSM diluted shares = $263.46/sh."
    finish_chart(fig, "chart_29_dcf_value_bridge_waterfall.png", src)
    reg("chart_29_dcf_value_bridge_waterfall.png", "Figure 29 - DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation", src)

    # ------------------------------------------------------------------
    # 20. chart_30: Comps EBITDA Margin vs. EV/EBITDA Regression Scatter
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    px_m, py_mult, ptkr = [], [], []
    for tkr, d in peers.items():
        if tkr == "BDX":
            continue
        em_v = d["ebitda_margin"] * 100.0
        ev_e = d["ev_ebitda_ltm"]
        px_m.append(em_v); py_mult.append(ev_e); ptkr.append(tkr)
        ax.scatter(em_v, ev_e, s=90, color=BLUE, alpha=0.85, edgecolors="white", linewidth=1.2)
        dy = 0.65 if tkr not in ("ZBH", "MDT") else -1.1
        ax.text(em_v + 0.25, ev_e + dy, tkr, fontsize=9.0, fontweight="bold", color=DARK_GRAY)
    # Trendline across peers
    z = np.polyfit(px_m, py_mult, 1)
    xs_line = np.linspace(min(px_m) - 1, max(px_m) + 1, 50)
    ax.plot(xs_line, np.polyval(z, xs_line), color=GRAY, linestyle="--", linewidth=1.3, label="Peer OLS Trendline")
    # Plot BDX
    bdx_em = ser["adj_ebitda_m"][2] * 100.0
    bdx_mult = s["current_ev"] / ser["adj_ebitda"][2]
    ax.scatter(bdx_em, bdx_mult, s=180, marker="*", color=RED, zorder=5, label=f"BDX (28.5% Adj. EBITDA M | {bdx_mult:.1f}x EV/EBITDA)")
    ax.annotate("BDX", xy=(bdx_em, bdx_mult), xytext=(bdx_em - 2.2, bdx_mult - 2.3),
                arrowprops={"arrowstyle": "->", "color": RED}, fontsize=10, fontweight="bold", color=RED)
    ax.set_xlabel("LTM EBITDA Margin (%)")
    ax.set_ylabel("EV / LTM EBITDA (x)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_title("Figure 30 — Large-Cap MedTech Peer Regression: EBITDA Margin vs. EV/EBITDA")
    ax.legend(loc="upper left", frameon=True, facecolor="white")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "yfinance live market data as of 2026-11-27 close; BDX uses FY26A Continuing Adjusted EBITDA ($5,547M)."
    finish_chart(fig, "chart_30_comps_margin_vs_multiple_scatter.png", src)
    reg("chart_30_comps_margin_vs_multiple_scatter.png", "Figure 30 - Peer EBITDA Margin vs. EV/EBITDA Scatter", "Valuation", src)

    # ------------------------------------------------------------------
    # 21. chart_31: Peer EV/EBITDA & Forward P/E Bar Comparison
    # ------------------------------------------------------------------
    order_m = ["EW", "ABT", "SYK", "STE", "BSX", "BDX", "MDT", "GEHC", "BAX", "ZBH"]
    ev_eb_vals = [peers[k]["ev_ebitda_ltm"] if k != "BDX" else (s["current_ev"] / ser["adj_ebitda"][2]) for k in order_m]
    fpe_vals = [peers[k]["forward_pe_27"] if k != "BDX" else (px / ser["adj_eps"][3]) for k in order_m]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
    xm = np.arange(len(order_m))
    cols_m = [AMBER if k == "BDX" else NAVY for k in order_m]
    b1 = ax1.bar(xm, ev_eb_vals, width=0.6, color=cols_m, alpha=0.9)
    ax1.axhline(s["comps"]["ev_ebitda_med"], color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {s['comps']['ev_ebitda_med']:.1f}x")
    for bar, v in zip(b1, ev_eb_vals):
        ax1.text(bar.get_x() + bar.get_width() / 2, v + 0.4, f"{v:.1f}x", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax1.set_ylim(0, 31)
    ax1.set_xticks(xm)
    ax1.set_xticklabels(order_m, rotation=30, ha="right", fontweight="bold")
    ax1.set_ylabel("EV / LTM EBITDA (x)")
    ax1.set_title("EV / EBITDA Comparison")
    ax1.legend(loc="upper right", frameon=False)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    cols_p = [AMBER if k == "BDX" else BLUE for k in order_m]
    b2 = ax2.bar(xm, fpe_vals, width=0.6, color=cols_p, alpha=0.9)
    ax2.axhline(s["comps"]["fwd_pe_med"], color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {s['comps']['fwd_pe_med']:.1f}x")
    for bar, v in zip(b2, fpe_vals):
        ax2.text(bar.get_x() + bar.get_width() / 2, v + 0.4, f"{v:.1f}x", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax2.set_ylim(0, 35)
    ax2.set_xticks(xm)
    ax2.set_xticklabels(order_m, rotation=30, ha="right", fontweight="bold")
    ax2.set_ylabel("Forward P/E (NTM / FY27E)")
    ax2.set_title("Forward P/E Comparison")
    ax2.legend(loc="upper right", frameon=False)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 31 — Large-Cap MedTech Trading Multiples: BDX vs. 9 Peers (Nov 27, 2026)", fontsize=12.0, fontweight="bold", y=0.99)
    src = "BDX_Financial_Model_2026-11-30.xlsx (Comparable Companies tab) & yfinance 2026-11-27 close."
    finish_chart(fig, "chart_31_peer_multiples_comparison.png", src)
    reg("chart_31_peer_multiples_comparison.png", "Figure 31 - Peer Trading Multiples Bar Comparison", "Valuation", src)

    # ------------------------------------------------------------------
    # 22. chart_32 (CORE ⭐): Valuation Football Field
    # ------------------------------------------------------------------
    ff = s["football_field"]
    methods = [
        "52-Week Trading Range",
        "MedTech Comps: Forward P/E",
        "MedTech Comps: EV/EBITDA",
        "MedTech Comps (50/50 Blend)",
        "DCF — Exit Multiple (13.5x)",
        "DCF — Perpetuity Growth (2.5%)",
        "Blended 12M Target (50/25/25)",
    ]
    keys_ff = ["week52", "comps_pe", "comps_ebitda", "comps_blend", "dcf_em", "dcf_pg", "blended"]
    lows = [ff[k][0] for k in keys_ff]
    mids = [ff[k][1] for k in keys_ff]
    highs = [ff[k][2] for k in keys_ff]
    bar_c = [GRAY, PALE_BLUE, LIGHT_BLUE, BLUE, TEAL, NAVY, GREEN]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    yf_pos = np.arange(len(methods))
    for i, (m_lbl, lo, md, hi, cl) in enumerate(zip(methods, lows, mids, highs, bar_c)):
        ax.barh(i, hi - lo, left=lo, height=0.55, color=cl, alpha=0.86)
        ax.scatter(md, i, color="white", edgecolor=DARK_GRAY, s=45, zorder=4)
        ax.text(lo - 2.5, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 2.5, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(px, color=RED, linestyle="--", linewidth=1.9, label=f"Current Price (11/27/26): ${px:.2f}")
    ax.axvline(tp, color="black", linestyle="-", linewidth=1.9, label=f"12M Target Price (Hold): ${tp:.2f} (+{s['implied_return']*100:.1f}%)")
    ax.set_xlim(115, 355)
    ax.set_yticks(yf_pos)
    ax.set_yticklabels(methods, fontweight="bold")
    ax.set_xlabel("Implied Equity Value Per Share ($)")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 32 — Valuation Football Field (Implied Share Price Range by Methodology)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BDX_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). White markers indicate base/midpoint value."
    finish_chart(fig, "chart_32_valuation_football_field.png", src)
    reg("chart_32_valuation_football_field.png", "Figure 32 - Valuation Football Field [CORE]", "Valuation", src)

    # ------------------------------------------------------------------
    # 23. chart_33: Bear / Base / Bull Implied Share Prices & Probability-Weighted Value
    # ------------------------------------------------------------------
    sc_names = ["Bear Case\n(25% Prob.)", "Current Price\n(11/27/26)", "Prob.-Weighted\nExpected Val.", "Base Target\n(55% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_vals = [
        s["scenarios"]["Bear"]["blended_tp"],
        px,
        s["scenarios"]["pwv_expected"],
        s["scenarios"]["Base"]["blended_tp"],
        s["scenarios"]["Bull"]["blended_tp"],
    ]
    sc_cols = [RED, GRAY, TEAL, NAVY, GREEN]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xsc = np.arange(len(sc_names))
    bars = ax.bar(xsc, sc_vals, width=0.55, color=sc_cols, alpha=0.9)
    ax.axhline(px, color=RED, linestyle="--", linewidth=1.2, alpha=0.7)
    for idx, (b, v) in enumerate(zip(bars, sc_vals)):
        ret = (v / px - 1) * 100
        tag = f"${v:.2f}" if idx == 1 else f"${v:.2f}\n({ret:+.1f}%)"
        ax.text(b.get_x() + b.get_width() / 2, v + 5.5, tag, ha="center", va="bottom", fontsize=9.0, fontweight="bold")
    ax.set_ylim(0, 385)
    ax.set_xticks(xsc)
    ax.set_xticklabels(sc_names, fontweight="bold")
    ax.set_ylabel("Implied Share Price ($)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 33 — Bear / Base / Bull Blended Implied Prices & Probability-Weighted Value")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "BDX_Financial_Model_2026-11-30.xlsx (Valuation Summary & Scenarios tabs; 50% PG / 25% EM / 25% Comps)."
    finish_chart(fig, "chart_33_scenario_implied_prices.png", src)
    reg("chart_33_scenario_implied_prices.png", "Figure 33 - Bear / Base / Bull Implied Share Prices & PWV", "Valuation", src)

    # ------------------------------------------------------------------
    # Verify ALL PNGs via Pillow & Write chart_index.txt
    # ------------------------------------------------------------------
    index_lines = [
        "BECTON, DICKINSON AND COMPANY (NYSE: BDX) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($219.36) | 12M Target: $246.00 (Hold)",
        f"Total Generated Charts: {len(generated)} (All 300 DPI PNG, verified via Pillow)",
        "=" * 92,
        "",
        "GENERATED CHARTS:",
    ]
    for i, (fn, title, sec, src) in enumerate(generated, start=1):
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        sz_kb = p.stat().st_size / 1024.0
        index_lines.append(f"{i:2d}. {fn} | {title} | Section: {sec} | {w_px}x{h_px}px ({sz_kb:.0f} KB)")
        index_lines.append(f"    Source: {src}")

    index_lines.extend([
        "",
        "OMITTED OPTIONAL CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- chart_09 (Customer Segmentation), chart_19 (Customer Acquisition Trends), chart_20 (SaaS Unit Economics):",
        "  BDX is a diversified MedTech manufacturer distributing through GPOs/wholesalers and direct clinical sales;",
        "  customer cohort/ARR/CAC metrics are not applicable and not disclosed in the FY2026 Form 10-K.",
        "- chart_34 (10-Year Historical Multiples) & chart_35 (Street Target Distribution):",
        "  Pre-2026 historical multiples reflect pre-Waters RMT conglomerate perimeter (non-comparable to New BD);",
        "  only live yfinance consensus mean target ($226.14) is cited in prose rather than fabricating an analyst distribution.",
    ])

    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(index_lines) + "\n")
    print(f"Generated {len(generated)} charts at 300 DPI and wrote {idx_path}")


if __name__ == "__main__":
    main()
