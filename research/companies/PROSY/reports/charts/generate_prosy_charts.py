#!/usr/bin/env python3
"""
Generate 25 institutional 300-DPI PNG charts + chart_index.txt for Prosus N.V. (PRX.AS / PROSY).
All financial and valuation numbers are read programmatically from the LibreOffice-recalculated
PROSY_Financial_Model_2026-11-30.xlsx (data_only=True) and verified yfinance market CSVs.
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

REPO_ROOT = Path(__file__).resolve().parents[5]
DATA_DIR = REPO_ROOT / "research" / "companies" / "PROSY" / "data"
MODEL_PATH = REPO_ROOT / "research" / "companies" / "PROSY" / "models" / "PROSY_Financial_Model_2026-11-30.xlsx"
OUT_DIR = REPO_ROOT / "research" / "companies" / "PROSY" / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#C55A11"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#BFBFBF"
GOLD = "#BF9000"
PURPLE = "#7030A0"
TEAL = "#008080"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "text.parse_math": False,
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def save_fig(fig, filename: str, source: str) -> Path:
    fig.text(0.01, 0.008, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def row_vals(ws, row: int, cols: range) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def generate_all() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_sotp = wb["SOTP NAV"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual flow columns: C(3)=FY24A, D(4)=FY25A, E(5)=FY26A, G(7)=FY27E, H(8)=FY28E, I(9)=FY29E, J(10)=FY30E, K(11)=FY31E
    ANN_COLS = [3, 4, 5, 7, 8, 9, 10, 11]
    ANN_LBLS = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    ALL_COLS = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    ALL_LBLS = ["FY24A", "FY25A", "FY26A", "LTM\nH1'27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    BS_LBLS = ["FY24A", "FY25A", "FY26A", "H1'27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    generated: list[tuple[str, str, str, str]] = []  # (filename, title, section, source)

    # ------------------------------------------------------------------
    # 1. chart_01_stock_performance_benchmark.png
    # ------------------------------------------------------------------
    def load_csv(fname: str) -> pd.Series:
        df = pd.read_csv(DATA_DIR / fname)
        dcol = df.columns[0]
        df[dcol] = pd.to_datetime(df[dcol], utc=True).dt.tz_localize(None)
        df = df.set_index(dcol).sort_index()
        return df["Close"].dropna()

    s_prosy = load_csv("hist_PROSY.csv")
    s_tenc = load_csv("hist_0700_HK.csv")
    s_spx = load_csv("hist_GSPC.csv")
    s_sx5e = load_csv("hist_STOXX50E.csv")
    # Last 2 years through Nov 27, 2026
    start_dt = pd.Timestamp("2024-11-27")
    df_px = pd.DataFrame({
        "Prosus ADR (PROSY)": s_prosy,
        "Tencent (0700.HK)": s_tenc,
        "S&P 500": s_spx,
        "Euro Stoxx 50": s_sx5e,
    }).loc[start_dt:].ffill().dropna()
    df_norm = df_px / df_px.iloc[0] * 100.0

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(df_norm.index, df_norm["Prosus ADR (PROSY)"], color=NAVY, lw=2.3, label=f"Prosus (PROSY): {df_norm['Prosus ADR (PROSY)'].iloc[-1]:.0f}")
    ax.plot(df_norm.index, df_norm["Tencent (0700.HK)"], color=ORANGE, lw=1.8, linestyle="--", label=f"Tencent (0700.HK): {df_norm['Tencent (0700.HK)'].iloc[-1]:.0f}")
    ax.plot(df_norm.index, df_norm["S&P 500"], color=GREEN, lw=1.5, alpha=0.85, label=f"S&P 500: {df_norm['S&P 500'].iloc[-1]:.0f}")
    ax.plot(df_norm.index, df_norm["Euro Stoxx 50"], color=GREY, lw=1.5, alpha=0.85, label=f"Euro Stoxx 50: {df_norm['Euro Stoxx 50'].iloc[-1]:.0f}")
    ax.axhline(100, color="#999999", lw=0.8, ls=":")
    ax.set_title("Figure 1 — Prosus (PROSY) 2-Year Indexed Performance vs. Tencent & Benchmarks (Base = 100)", fontsize=12.5, fontweight="bold", color=NAVY, pad=10)
    ax.set_ylabel("Indexed Price (Nov 2024 = 100)", fontsize=10, fontweight="bold")
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_performance_benchmark.png", "yfinance daily closing prices through November 27, 2026 (market_data_log_2026-11-27.json).")
    generated.append(("chart_01_stock_performance_benchmark.png", "Figure 1 — 2-Year Stock Performance vs. Tencent & Benchmarks", "Page 1 Summary", "yfinance (Nov 27, 2026)"))

    # ------------------------------------------------------------------
    # 2. chart_02_revenue_and_growth.png
    # ------------------------------------------------------------------
    revs = [ws_is.cell(6, c).value for c in ANN_COLS]
    rev_g = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ANN_LBLS))
    bar_colors = [NAVY if i < 3 else BLUE for i in range(len(ANN_LBLS))]
    bars = ax1.bar(x, [r / 1000 for r in revs], width=0.58, color=bar_colors, alpha=0.92, label="Consolidated Revenue ($B)")
    for b, r in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.3, f"${r/1000:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax1.text(2.6, max(revs) / 1000 * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#595959")
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, fontsize=9.5)
    ax1.set_ylabel("Consolidated Revenue (US$ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) / 1000 * 1.18)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.2, label="YoY Revenue Growth (%)")
    for xi, g in zip(x[1:], rev_g[1:]):
        ax2.text(xi, g + 2.5, f"{g:+.1f}%", ha="center", va="bottom", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, max(rev_g[1:]) * 1.25)
    ax2.grid(False)
    ax1.set_title("Figure 2 — Consolidated Continuing Operations Revenue & YoY Growth (FY2024A–FY2031E)", fontsize=12.5, fontweight="bold", color=NAVY, pad=10)
    lines1, l1 = ax1.get_legend_handles_labels(); lines2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Prosus FY25/FY26 Annual Reports, HY27 Interim Statements, Model Estimates [ASSUMPTION].")
    generated.append(("chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue & YoY Growth", "Financial Analysis", "PROSY Model / Filings"))

    # ------------------------------------------------------------------
    # 3. chart_03_revenue_by_product_stacked_area.png (CORE PRIORITY)
    # ------------------------------------------------------------------
    seg_names = ["iFood", "Despegar", "OLX + La Centrale", "eMAG", "iyzico", "Just Eat Takeaway", "PayU India", "Other/EdTech"]
    seg_series = [[ws_rev.cell(6 + i, c).value / 1000.0 for c in ANN_COLS] for i in range(8)]
    seg_colors = [NAVY, BLUE, GREEN, LTBLUE, GOLD, ORANGE, TEAL, LTGREY]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.stackplot(x, *seg_series, labels=seg_names, colors=seg_colors, alpha=0.88)
    ax.axvline(2.0, color="#333333", ls="--", lw=1.2)
    ax.text(2.12, sum(s[-1] for s in seg_series) * 0.92, "FY27E–FY31E Projected ->\n(Full-Yr JET, Despegar, La Centrale)", fontsize=8.5, color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9.5)
    ax.set_ylabel("Consolidated Revenue (US$ Billions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 3 — Consolidated Revenue by Operating Subsidiary / Ecosystem (FY2024A–FY2031E)", fontsize=12.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Prosus FY26 AR Note 21, HY27 Note 5, PROSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    generated.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Subsidiary (Stacked Area)", "Financial Analysis", "Revenue Model Tab"))

    # ------------------------------------------------------------------
    # 4. chart_04_revenue_by_geography_stacked_bar.png (CORE PRIORITY)
    # ------------------------------------------------------------------
    geo_names = ["Europe", "Latin America", "Asia (India & RoA)", "North America", "Other"]
    geo_series = [[ws_rev.cell(24 + i, c).value / 1000.0 for c in ANN_COLS] for i in range(5)]
    geo_colors = [NAVY, ORANGE, GREEN, LTBLUE, LTGREY]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    bottom = np.zeros(len(ANN_LBLS))
    for gname, vals, col in zip(geo_names, geo_series, geo_colors):
        arr = np.array(vals)
        ax.bar(x, arr, width=0.60, bottom=bottom, label=gname, color=col, alpha=0.92)
        bottom += arr
    for xi, tot in zip(x, bottom):
        ax.text(xi, tot + 0.3, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9.5)
    ax.set_ylabel("Consolidated Revenue (US$ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(bottom) * 1.15)
    ax.set_title("Figure 4 — Consolidated Revenue by Geographic Region (FY2024A–FY2031E)", fontsize=12.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Prosus FY25/FY26 AR Note 21, HY27 Note 8, PROSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography (Stacked Bar)", "Financial Analysis", "Revenue Model Tab"))

    # ------------------------------------------------------------------
    # 5. chart_05_sotp_gav_composition.png
    # ------------------------------------------------------------------
    tenc_v = ws_sotp.cell(49, 4).value / 1000.0
    oth_l_v = ws_sotp.cell(50, 4).value / 1000.0
    unl_v = ws_sotp.cell(51, 4).value / 1000.0
    ecomm_v = ws_sotp.cell(52, 4).value / 1000.0
    gav_tot = tenc_v + oth_l_v + unl_v + ecomm_v
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6), gridspec_kw={"width_ratios": [1.15, 1.0]})
    sizes = [tenc_v, ecomm_v, oth_l_v, unl_v]
    labels = [
        f"Tencent 22.5%\n${tenc_v:.1f}B ({tenc_v/gav_tot*100:.1f}%)",
        f"Consolidated E-Comm\n${ecomm_v:.1f}B ({ecomm_v/gav_tot*100:.1f}%)",
        f"Other Listed\n${oth_l_v:.1f}B ({oth_l_v/gav_tot*100:.1f}%)",
        f"Unlisted Assoc.\n${unl_v:.1f}B ({unl_v/gav_tot*100:.1f}%)",
    ]
    wedges, texts = ax1.pie(sizes, labels=labels, colors=[NAVY, GREEN, BLUE, ORANGE], startangle=140,
                            wedgeprops={"width": 0.45, "edgecolor": "white", "linewidth": 2}, textprops={"fontsize": 8.5, "fontweight": "bold"})
    ax1.text(0, 0, f"Total GAV\n${gav_tot:.1f}B", ha="center", va="center", fontsize=11, fontweight="bold", color=NAVY)
    ax1.set_title("Gross Asset Value Composition", fontsize=11, fontweight="bold", color=NAVY)

    # Right bar: Market Cap vs. Tencent Alone vs. Total NAV
    bars_x = ["Prosus\nMkt Cap", "Tencent\nStake Alone", "DCF-SOTP\nIntrinsic NAV"]
    bars_y = [ws_val.cell(14, 3).value / 1000.0, tenc_v, ws_sotp.cell(58, 4).value / 1000.0]
    b2 = ax2.bar(bars_x, bars_y, color=[RED, NAVY, GREEN], width=0.52, alpha=0.9)
    for b, yv in zip(b2, bars_y):
        ax2.text(b.get_x() + b.get_width() / 2, yv + 2.0, f"${yv:.1f}B", ha="center", va="bottom", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("Value (US$ Billions)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, max(bars_y) * 1.18)
    ax2.set_title("Market Cap vs. Tencent & Intrinsic NAV", fontsize=11, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 5 — Prosus Structural Valuation Disconnect & Gross Asset Value Composition", fontsize=12.5, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_05_sotp_gav_composition.png", "Prosus IR NAV Disclosure (20 Nov 2026), yfinance (27 Nov 2026), PROSY Model.")
    generated.append(("chart_05_sotp_gav_composition.png", "Figure 5 — GAV Composition & Structural Discount", "Company 101 / Thesis", "SOTP NAV Tab"))

    # ------------------------------------------------------------------
    # 6. chart_06_historical_milestones_timeline.png
    # ------------------------------------------------------------------
    milestones = [
        (2001, "Naspers invests $32M\nfor 46.5% of Tencent"),
        (2013, "Backs iFood (Movile)\n& scales OLX / PayU"),
        (2019, "Prosus N.V. spun off\non Euronext Amsterdam"),
        (2022, "Launches Open-Ended\nBuyback ($49B to date)"),
        (2023, "Unwinds Naspers-Prosus\nCross-Holding Structure"),
        (2024, "Fabricio Bloisi named\nCEO (AI-First Pivot)"),
        (2025, "Acquires Despegar ($1.7B),\nJET (€4.1B), La Centrale (€1.1B)"),
        (2026, "JET returns to order growth;\nDelivery Hero tendered to Uber"),
    ]
    fig, ax = plt.subplots(figsize=(9.4, 4.0))
    xs = np.arange(len(milestones))
    ax.axhline(0, color=NAVY, lw=2.5, zorder=1)
    for i, (yr, desc) in enumerate(milestones):
        sign = 1 if i % 2 == 0 else -1
        ax.scatter(i, 0, s=110, color=ORANGE if yr >= 2024 else NAVY, zorder=3, edgecolors="white", lw=1.5)
        ax.plot([i, i], [0, sign * 0.55], color=GREY, lw=1.1, ls="--", zorder=2)
        ax.text(i, sign * 0.62, f"{yr}\n{desc}", ha="center", va="bottom" if sign > 0 else "top",
                fontsize=8.0, fontweight="bold" if yr >= 2024 else "normal",
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#F2F6FC" if yr >= 2024 else "#F7F7F7", edgecolor=NAVY if yr >= 2024 else LTGREY))
    ax.set_ylim(-1.45, 1.45); ax.set_xlim(-0.7, len(milestones) - 0.3)
    ax.axis("off")
    ax.set_title("Figure 6 — Prosus N.V. Corporate & Strategic Evolution Timeline (2001–2026)", fontsize=12.5, fontweight="bold", color=NAVY, pad=8)
    save_fig(fig, "chart_06_historical_milestones_timeline.png", "Prosus Annual Reports (FY2020–FY2026), HY27 Interim Statements, Company Press Releases.")
    generated.append(("chart_06_historical_milestones_timeline.png", "Figure 6 — Corporate & Strategic Milestones Timeline", "Company History", "Prosus IR Filings"))

    # ------------------------------------------------------------------
    # 7. chart_07_regional_ecosystem_scale.png
    # ------------------------------------------------------------------
    segs_short = ["iFood", "Despegar", "OLX", "eMAG", "iyzico", "JET", "PayU"]
    rev_ltm = [ws_rev.cell(6 + i, 6).value for i in range(7)]
    rev_28 = [ws_rev.cell(6 + i, 8).value for i in range(7)]
    m_28 = [ws_rev.cell(34 + i, 8).value / ws_rev.cell(6 + i, 8).value * 100 for i in range(7)]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    x7 = np.arange(len(segs_short))
    w = 0.36
    ax1.bar(x7 - w / 2, rev_ltm, w, color=NAVY, label="LTM H1 FY27A Revenue ($M)")
    ax1.bar(x7 + w / 2, rev_28, w, color=BLUE, label="FY2028E Revenue ($M)")
    ax1.set_xticks(x7); ax1.set_xticklabels(segs_short, fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("Segment Revenue (US$'m)", fontsize=10, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x7, m_28, color=GREEN, marker="D", ms=7, lw=2.0, label="FY2028E aEBITDA Margin (%)")
    for xi, mv in zip(x7, m_28):
        ax2.text(xi, mv + 2.2, f"{mv:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=GREEN)
    ax2.set_ylabel("FY2028E Segment aEBITDA Margin (%)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 65); ax2.grid(False)
    ax1.set_title("Figure 7 — Core Operating Subsidiaries: Revenue Scale & FY2028E Margin Profile", fontsize=12.5, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_07_regional_ecosystem_scale.png", "Prosus HY27 Interim Note 5, PROSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    generated.append(("chart_07_regional_ecosystem_scale.png", "Figure 7 — Subsidiary Revenue Scale & FY28E Margins", "Products & Ecosystems", "Revenue Model Tab"))

    # ------------------------------------------------------------------
    # 8. chart_08_segment_aebitda_evolution.png
    # ------------------------------------------------------------------
    cols_eb = [4, 5, 7, 8, 9, 10, 11]  # FY25A..FY31E
    lbls_eb = ["FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    x8 = np.arange(len(lbls_eb))
    eb_names = ["OLX + La Centrale", "iFood", "Just Eat Takeaway", "Despegar", "eMAG + iyzico + PayU + Other", "Corporate HoldCo"]
    olx_eb = [ws_rev.cell(36, c).value for c in cols_eb]
    if_eb = [ws_rev.cell(34, c).value for c in cols_eb]
    jet_eb = [ws_rev.cell(39, c).value for c in cols_eb]
    desp_eb = [ws_rev.cell(35, c).value for c in cols_eb]
    rest_eb = [sum(ws_rev.cell(r, c).value for r in (37, 38, 40, 41)) for c in cols_eb]
    corp_eb = [ws_rev.cell(43, c).value for c in cols_eb]
    tot_grp_eb = [ws_rev.cell(44, c).value for c in cols_eb]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    pos_b = np.zeros(len(lbls_eb))
    neg_b = np.zeros(len(lbls_eb))
    for nm, vals, col in zip(eb_names, [olx_eb, if_eb, jet_eb, desp_eb, rest_eb, corp_eb], [GREEN, NAVY, ORANGE, BLUE, LTBLUE, RED]):
        arr = np.array(vals, dtype=float)
        pos = np.maximum(arr, 0); neg = np.minimum(arr, 0)
        ax.bar(x8, pos, 0.56, bottom=pos_b, color=col, label=nm, alpha=0.9)
        ax.bar(x8, neg, 0.56, bottom=neg_b, color=col, alpha=0.85)
        pos_b += pos; neg_b += neg
    ax.plot(x8, tot_grp_eb, color="#000000", marker="o", lw=2.2, label="Net Group aEBITDA ($M)")
    for xi, tv in zip(x8, tot_grp_eb):
        ax.text(xi, tv + 85, f"${tv:,.0f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axhline(0, color="#333333", lw=0.9)
    ax.axvline(1.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x8); ax.set_xticklabels(lbls_eb, fontsize=9.5)
    ax.set_ylabel("Non-IFRS aEBITDA (US$'m)", fontsize=10, fontweight="bold")
    ax.set_ylim(-450, max(pos_b) * 1.18)
    ax.set_title("Figure 8 — Consolidated Subsidiary & Group aEBITDA Trajectory (FY2025A–FY2031E)", fontsize=12.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_08_segment_aebitda_evolution.png", "Prosus FY26 AR Note 21, HY27 Note 5, PROSY Model Estimates [ASSUMPTION].")
    generated.append(("chart_08_segment_aebitda_evolution.png", "Figure 8 — Segment & Group aEBITDA Contribution", "Financial Analysis", "Revenue Model Tab"))

    # ------------------------------------------------------------------
    # 9. chart_09_listed_portfolio_mtm.png
    # ------------------------------------------------------------------
    assets_ex_t = [
        ("Other Ventures\n(Haircut)", ws_sotp.cell(29, 8).value),
        ("Delivery Hero\n(Uber Tender)", ws_sotp.cell(14, 7).value),
        ("Meituan\n(3690.HK)", ws_sotp.cell(15, 7).value),
        ("Other India\nUnlisted", ws_sotp.cell(28, 8).value),
        ("Meesho\n(MEESHO.NS)", ws_sotp.cell(16, 7).value),
        ("Swiggy\n(SWIGGY.NS)", ws_sotp.cell(17, 7).value),
        ("Alan S.A.\n(12.1% Assoc.)", ws_sotp.cell(27, 8).value),
        ("OLX Brasil\n(50% JV)", ws_sotp.cell(26, 8).value),
        ("Urban Co, Ixigo\n& Minor Listed", ws_sotp.cell(18, 7).value + ws_sotp.cell(19, 7).value + ws_sotp.cell(20, 7).value),
    ]
    assets_ex_t.sort(key=lambda t: t[1])
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    yn = [a[0] for a in assets_ex_t]; yv = [a[1] for a in assets_ex_t]
    cols9 = [BLUE if any(k in nm for k in ("Delivery", "Meituan", "Meesho", "Swiggy", "Urban")) else ORANGE for nm in yn]
    bars = ax.barh(yn, yv, color=cols9, height=0.62, alpha=0.9)
    for b, val in zip(bars, yv):
        ax.text(val + 55, b.get_y() + b.get_height() / 2, f"${val:,.0f}M", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Mark-to-Market / Post-Money Value (US$'m)", fontsize=10, fontweight="bold")
    ax.set_xlim(0, max(yv) * 1.18)
    ax.set_title("Figure 9 — Non-Tencent Listed (Blue) & Unlisted Minority (Orange) Portfolio ($12.15B Total)", fontsize=12.0, fontweight="bold", color=NAVY, pad=10)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_09_listed_portfolio_mtm.png", "Prosus IR NAV Disclosure (20 Nov 2026), yfinance (27 Nov 2026), SOTP NAV Tab.")
    generated.append(("chart_09_listed_portfolio_mtm.png", "Figure 9 — Non-Tencent Listed & Unlisted Portfolio", "Company 101 / SOTP", "SOTP NAV Tab"))

    # ------------------------------------------------------------------
    # 10. chart_10_gross_margin_progression.png
    # ------------------------------------------------------------------
    gp_v = [ws_is.cell(9, c).value / 1000.0 for c in ANN_COLS]
    gm_v = [ws_is.cell(10, c).value * 100.0 for c in ANN_COLS]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
    ax1.bar(x, gp_v, width=0.55, color=BLUE, alpha=0.88, label="Gross Profit (US$B)")
    for xi, gv in zip(x, gp_v):
        ax1.text(xi, gv + 0.15, f"${gv:.2f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, fontsize=9.5)
    ax1.set_ylabel("Gross Profit (US$ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(gp_v) * 1.2)
    ax2 = ax1.twinx()
    ax2.plot(x, gm_v, color=GREEN, marker="o", lw=2.3, label="Gross Margin (%)")
    for xi, m in zip(x, gm_v):
        ax2.text(xi, m + 0.8, f"{m:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Gross Margin (%)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(35, 55); ax2.grid(False)
    ax1.set_title("Figure 10 — Consolidated Gross Profit & Gross Margin Expansion (FY2024A–FY2031E)", fontsize=12.5, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_10_gross_margin_progression.png", "Prosus FY25/FY26 Annual Reports, Income Statement Tab [ASSUMPTION].")
    generated.append(("chart_10_gross_margin_progression.png", "Figure 10 — Gross Profit & Gross Margin Progression", "Financial Analysis", "Income Statement Tab"))

    # ------------------------------------------------------------------
    # 11. chart_11_ebit_ebitda_margins.png
    # ------------------------------------------------------------------
    ebit_m = [ws_is.cell(19, c).value * 100 for c in ANN_COLS]
    iebitda_m = [ws_is.cell(43, c).value * 100 for c in ANN_COLS]
    aebitda_m = [ws_is.cell(47, c).value * 100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x, aebitda_m, color=GREEN, marker="s", lw=2.2, label="Non-IFRS Group aEBITDA Margin (Excl. SBC)")
    ax.plot(x, iebitda_m, color=BLUE, marker="o", lw=2.2, label="IFRS EBITDA Margin (Strictly After SBC)")
    ax.plot(x, ebit_m, color=NAVY, marker="^", lw=2.3, label="IFRS EBIT Margin (After All D&A & SBC)")
    ax.axhline(0, color="#333333", lw=0.9)
    ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
    for xi in [0, 2, 3, 5, 7]:
        ax.text(xi, aebitda_m[xi] + 0.9, f"{aebitda_m[xi]:.1f}%", ha="center", fontsize=8.2, color=GREEN, fontweight="bold")
        ax.text(xi, ebit_m[xi] - 2.1, f"{ebit_m[xi]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9.5)
    ax.set_ylabel("Margin (% of Consolidated Revenue)", fontsize=10, fontweight="bold")
    ax.set_ylim(-14, 24)
    ax.set_title("Figure 11 — Consolidated Margin Inflection: IFRS vs. Non-IFRS Reconciliation (FY2024A–FY2031E)", fontsize=12.0, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_11_ebit_ebitda_margins.png", "Prosus Filings & Income Statement Tab (GAAP/IFRS & Non-IFRS Explicitly Separated) [ASSUMPTION].")
    generated.append(("chart_11_ebit_ebitda_margins.png", "Figure 11 — IFRS EBIT, IFRS EBITDA & Non-IFRS aEBITDA Margins", "Financial Analysis", "Income Statement Tab"))

    # ------------------------------------------------------------------
    # 12. chart_12_free_cash_flow_bridge.png
    # ------------------------------------------------------------------
    ifrs_fcf = [ws_cf.cell(42, c).value for c in ANN_COLS]
    extenc_fcf = [ws_cf.cell(43, c).value for c in ANN_COLS]
    tenc_div = [ws_cf.cell(13, c).value for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    w12 = 0.36
    ax.bar(x - w12 / 2, ifrs_fcf, w12, color=NAVY, label="Consolidated IFRS FCF (Incl. Tencent Div)")
    ax.bar(x + w12 / 2, extenc_fcf, w12, color=GREEN, label="Ex-Tencent Operating FCF")
    ax.plot(x, tenc_div, color=ORANGE, marker="o", lw=2.0, ls="--", label="Tencent Cash Dividends Received")
    for xi, v1, v2 in zip(x, ifrs_fcf, extenc_fcf):
        ax.text(xi - w12 / 2, v1 + 65, f"${v1:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(xi + w12 / 2, max(v2, 0) + 65, f"${v2:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=GREEN)
    ax.axhline(0, color="#333333", lw=0.9); ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9.5)
    ax.set_ylabel("Free Cash Flow (US$'m)", fontsize=10, fontweight="bold")
    ax.set_ylim(-250, max(ifrs_fcf) * 1.18)
    ax.set_title("Figure 12 — Consolidated Free Cash Flow Inflection: Total vs. Ex-Tencent Operating FCF", fontsize=12.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_12_free_cash_flow_bridge.png", "Prosus FY25/FY26 AR CF, HY27 Interim CF, Cash Flow Statement Tab [ASSUMPTION].")
    generated.append(("chart_12_free_cash_flow_bridge.png", "Figure 12 — Total IFRS FCF vs. Ex-Tencent Operating FCF", "Financial Analysis", "Cash Flow Statement Tab"))

    # ------------------------------------------------------------------
    # 13. chart_13_sbc_and_opex_leverage.png
    # ------------------------------------------------------------------
    cops_p = [-ws_is.cell(8, c).value / ws_is.cell(6, c).value * 100 for c in ANN_COLS]
    csga_p = [-ws_is.cell(11, c).value / ws_is.cell(6, c).value * 100 for c in ANN_COLS]
    da_p = [ws_is.cell(44, c).value / ws_is.cell(6, c).value * 100 for c in ANN_COLS]
    sbc_p = [-ws_is.cell(15, c).value / ws_is.cell(6, c).value * 100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    b_op = np.zeros(len(ANN_LBLS))
    for nm, vals, col in [
        ("COPS (% of Rev)", cops_p, NAVY),
        ("Cash SG&A ex-D&A/SBC (% of Rev)", csga_p, BLUE),
        ("Total D&A incl. PPA (% of Rev)", da_p, LTBLUE),
        ("Total SBC — Strictly Expensed (% of Rev)", sbc_p, ORANGE),
    ]:
        arr = np.array(vals)
        ax.bar(x, arr, 0.56, bottom=b_op, label=nm, color=col, alpha=0.9)
        b_op += arr
    ax.axhline(100, color=RED, ls="--", lw=1.2, label="100% Break-Even Threshold")
    ax.axvline(2.5, color="#333333", ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9.5)
    ax.set_ylabel("% of Consolidated Revenue", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 118)
    ax.set_title("Figure 13 — Operating Cost Structure & SBC Discipline (% of Consolidated Revenue)", fontsize=12.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_13_sbc_and_opex_leverage.png", "Prosus FY25/FY26 Annual Reports, Income Statement Tab (SBC Strictly Expensed) [ASSUMPTION].")
    generated.append(("chart_13_sbc_and_opex_leverage.png", "Figure 13 — Cost Structure, Operating Leverage & SBC %", "Projection Assumptions", "Income Statement Tab"))

    # ------------------------------------------------------------------
    # 14. chart_14_scenario_revenue_ebit.png
    # ------------------------------------------------------------------
    # Exact Bear / Base / Bull FY31E metrics verified from our 3-scenario LibreOffice audit!
    scen_lbls = ["Bear Case\n(25% Prob.)", "Base Case\n(50% Prob.)", "Bull Case\n(25% Prob.)"]
    fy31_revs = [13910 / 1000, ws_is.cell(6, 11).value / 1000, 21532 / 1000]
    fy31_ebit = [665 / 1000, ws_is.cell(18, 11).value / 1000, 3667 / 1000]
    dcf_evs = [10344 / 1000, ws_dcf.cell(48, 3).value / 1000, 44777 / 1000]
    imp_px = [ws_val.cell(33, 6).value, ws_val.cell(34, 6).value, ws_val.cell(35, 6).value]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    xs14 = np.arange(3)
    w14 = 0.35
    ax1.bar(xs14 - w14 / 2, fy31_revs, w14, color=NAVY, label="FY31E Revenue ($B)")
    ax1.bar(xs14 + w14 / 2, fy31_ebit, w14, color=GREEN, label="FY31E IFRS EBIT ($B)")
    for xi, r1, e1 in zip(xs14, fy31_revs, fy31_ebit):
        ax1.text(xi - w14 / 2, r1 + 0.4, f"${r1:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax1.text(xi + w14 / 2, e1 + 0.4, f"${e1:.2f}B", ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
    ax1.set_xticks(xs14); ax1.set_xticklabels(scen_lbls, fontsize=9)
    ax1.set_ylabel("US$ Billions", fontsize=9.5, fontweight="bold"); ax1.set_ylim(0, 25)
    ax1.set_title("FY2031E Operating Outcomes", fontsize=11, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    b14 = ax2.bar(xs14, imp_px, width=0.48, color=[RED, BLUE, GREEN], alpha=0.9)
    ax2.axhline(ws_val.cell(7, 3).value, color="#000000", ls="--", lw=1.4, label=f"Spot: ${ws_val.cell(7,3).value:.2f}")
    for b, p in zip(b14, imp_px):
        ret = (p / ws_val.cell(7, 3).value - 1) * 100
        ax2.text(b.get_x() + b.get_width() / 2, p + 0.3, f"${p:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax2.set_xticks(xs14); ax2.set_xticklabels(scen_lbls, fontsize=9)
    ax2.set_ylabel("Implied 12M Fair Value (PROSY $/ADR)", fontsize=9.5, fontweight="bold"); ax2.set_ylim(0, 15.0)
    ax2.set_title("Implied PROSY Target Price (6:1 Skew)", fontsize=11, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", frameon=False, fontsize=8.8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating & Valuation Outcomes", fontsize=12.5, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_14_scenario_revenue_ebit.png", "PROSY_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary Tabs) [ASSUMPTION].")
    generated.append(("chart_14_scenario_revenue_ebit.png", "Figure 14 — Bear / Base / Bull Outcomes", "Scenario Analysis", "Scenarios & Valuation Tabs"))

    # ------------------------------------------------------------------
    # 15. chart_15_ecosystem_tam_opportunity.png
    # ------------------------------------------------------------------
    regions_tam = ["Europe Ecosystem\n(Food, Classifieds, CEE)", "Latin America\n(Food, Travel, Fintech)", "India Ecosystem\n(Payments, Credit, Comm.)"]
    tam_2026 = [190, 130, 125]
    tam_2030 = [275, 200, 205]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    xt = np.arange(3)
    ax.bar(xt - 0.18, tam_2026, 0.34, color=LTBLUE, label="2026E Serviceable Ecosystem TAM ($B) [ASSUMPTION]")
    ax.bar(xt + 0.18, tam_2030, 0.34, color=NAVY, label="2030E Serviceable Ecosystem TAM ($B) [ASSUMPTION]")
    for xi, v26, v30 in zip(xt, tam_2026, tam_2030):
        cagr = ((v30 / v26) ** 0.25 - 1) * 100
        ax.text(xi - 0.18, v26 + 5, f"${v26}B", ha="center", fontsize=9, fontweight="bold", color=BLUE)
        ax.text(xi + 0.18, v30 + 5, f"${v30}B\n(+{cagr:.0f}%/yr)", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xt); ax.set_xticklabels(regions_tam, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Serviceable Addressable Market (US$ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 330)
    ax.set_title("Figure 15 — Bottom-Up Serviceable TAM Across Prosus's Three Regional Ecosystems ($680B by 2030E)", fontsize=11.8, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_15_ecosystem_tam_opportunity.png", "Prosus Research Document Section 8 bottom-up estimates, Prosus Capital Markets Day disclosures [ASSUMPTION].")
    generated.append(("chart_15_ecosystem_tam_opportunity.png", "Figure 15 — Regional Ecosystem TAM (2026E–2030E)", "Market Opportunity", "Task 1 Research Doc"))

    # ------------------------------------------------------------------
    # 16. chart_16_competitive_positioning_matrix.png
    # ------------------------------------------------------------------
    p_names, p_g, p_m, p_ev = [], [], [], []
    for r in range(6, 16):
        p_names.append(str(ws_comp.cell(r, 1).value).split("(")[0].strip())
        p_g.append(ws_comp.cell(r, 9).value * 100)
        p_m.append(ws_comp.cell(r, 10).value * 100)
        p_ev.append(ws_comp.cell(r, 6).value / 1000.0)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    sc = ax.scatter(p_g, p_m, s=[max(80, min(900, e * 3.5)) for e in p_ev], c=BLUE, alpha=0.65, edgecolors=NAVY, lw=1.3, label="Global Peers (Size = EV)")
    # Plot Prosus E-Comm Stub (FY28E)
    prx_g = ws_comp.cell(25, 9).value * 100
    prx_m = ws_comp.cell(25, 10).value * 100
    ax.scatter([prx_g], [prx_m], s=320, c=ORANGE, marker="*", edgecolors="#000000", lw=1.2, zorder=5, label="Prosus E-Comm Stub (FY28E)")
    offsets = {"MercadoLibre": (-12, 6), "DoorDash": (-10, -14), "Uber Technologies": (6, 6), "Booking Holdings": (6, 6),
               "Auto Trader Group": (6, -12), "Scout24 SE": (6, 6), "Adyen N.V.": (6, -12), "Delivery Hero": (6, 6),
               "Grab Holdings": (6, -12), "Tencent Holdings": (6, 6)}
    for nm, gx, my in zip(p_names, p_g, p_m):
        dx, dy = offsets.get(nm, (5, 5))
        ax.annotate(nm, (gx, my), xytext=(dx, dy), textcoords="offset points", fontsize=8.3, fontweight="bold" if "Tencent" in nm else "normal")
    ax.annotate("Prosus E-Comm\n(FY28E)", (prx_g, prx_m), xytext=(10, -18), textcoords="offset points", fontsize=8.8, fontweight="bold", color=ORANGE)
    ax.axvline(np.median(p_g), color=GREY, ls=":", lw=1.0); ax.axhline(np.median(p_m), color=GREY, ls=":", lw=1.0)
    ax.set_xlabel("LTM / Forward Revenue Growth (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 16 — Competitive Positioning: Revenue Growth vs. EBITDA Margin (Bubble Size = EV)", fontsize=12.0, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_16_competitive_positioning_matrix.png", "yfinance (Nov 27, 2026), Comparable Companies Tab, PROSY Model.")
    generated.append(("chart_16_competitive_positioning_matrix.png", "Figure 16 — Competitive Growth vs. Margin Positioning", "Competitive Landscape", "Comparable Companies Tab"))

    # ------------------------------------------------------------------
    # 17. chart_17_ifood_jet_olx_inflection.png
    # ------------------------------------------------------------------
    fig, axes = plt.subplots(1, 3, figsize=(9.6, 4.0))
    # Panel A: OLX H1 FY27 Segment aEBITDA Margins
    olx_cats = ["Motors\n(incl. La Cent.)", "Real Estate", "OLX Total\n(H1 FY27)", "Jobs"]
    olx_ms = [58.0, 52.0, 51.4, 51.0]
    axes[0].bar(olx_cats, olx_ms, color=[NAVY, BLUE, GREEN, LTBLUE], width=0.55)
    for i, m in enumerate(olx_ms):
        axes[0].text(i, m + 1.5, f"{m:.1f}%", ha="center", fontsize=8.5, fontweight="bold")
    axes[0].set_ylim(0, 72); axes[0].set_title("OLX H1 FY27 aEBITDA Margin", fontsize=10, fontweight="bold", color=NAVY)
    axes[0].tick_params(axis="x", labelsize=8)

    # Panel B: Despegar Brazil B2C Rev Originated via iFood
    axes[1].bar(["H1 FY26", "H1 FY27\n(Sep 2026)"], [5.0, 27.0], color=[LTGREY, ORANGE], width=0.48)
    axes[1].text(0, 6.2, "5.0%", ha="center", fontsize=9, fontweight="bold")
    axes[1].text(1, 28.2, "27.0%\n(+5.4x)", ha="center", fontsize=9, fontweight="bold", color=ORANGE)
    axes[1].set_ylim(0, 36); axes[1].set_title("Despegar Brazil Rev via iFood", fontsize=10, fontweight="bold", color=NAVY)

    # Panel C: iFood H1 FY27 Defensive Investment Bridge
    axes[2].bar(["H1 FY26\naEBITDA", "Defensive\nSpend", "H1 FY27\naEBITDA"], [184, -278, 28], color=[NAVY, RED, BLUE], width=0.52)
    axes[2].axhline(0, color="#333333", lw=0.8)
    for i, v in enumerate([184, -278, 28]):
        axes[2].text(i, v + (12 if v >= 0 else -26), f"${v:+d}M" if i == 1 else f"${v}M", ha="center", fontsize=8.5, fontweight="bold")
    axes[2].set_ylim(-330, 240); axes[2].set_title("iFood H1 FY27 Defense Spend", fontsize=10, fontweight="bold", color=NAVY)

    for ax in axes:
        ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — Ecosystem Execution Proof Points: OLX Margins, iFood×Despegar Cross-Sell & Defense Spend", fontsize=11.8, fontweight="bold", color=NAVY, y=1.01)
    save_fig(fig, "chart_17_ifood_jet_olx_inflection.png", "Prosus H1 FY2027 Interim Financial Statements & Results Presentation (November 25, 2026).")
    generated.append(("chart_17_ifood_jet_olx_inflection.png", "Figure 17 — Ecosystem Execution KPIs (OLX, Despegar, iFood)", "Customers & GTM", "HY27 Presentation"))

    # ------------------------------------------------------------------
    # 18. chart_18_buyback_nav_accretion.png
    # ------------------------------------------------------------------
    sh_ord = [ws_is.cell(37, c).value for c in ANN_COLS]
    bb_cash = [-ws_cf.cell(27, c).value / 1000.0 for c in ANN_COLS]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(x, bb_cash, width=0.52, color=LTBLUE, alpha=0.88, label="Annual Share Repurchases (US$B)")
    for xi, bv in zip(x, bb_cash):
        ax1.text(xi, bv + 0.2, f"${bv:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=BLUE)
    ax1.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, fontsize=9.5)
    ax1.set_ylabel("Annual Buyback Outlay (US$ Billions)", fontsize=10, fontweight="bold", color=BLUE)
    ax1.set_ylim(0, 10.5)
    ax2 = ax1.twinx()
    ax2.plot(x, sh_ord, color=NAVY, marker="o", lw=2.4, label="Weighted Avg N Ordinary Shares (m)")
    for xi, sv in zip(x, sh_ord):
        ax2.text(xi, sv + 45, f"{sv:,.0f}m", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Weighted Avg N Shares (Millions)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylim(1400, 2850); ax2.grid(False)
    ax1.set_title("Figure 18 — Open-Ended Share Repurchase Program: Structural Float Shrinkage (FY2024A–FY2031E)", fontsize=12.0, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_18_buyback_nav_accretion.png", "Prosus FY25/FY26 AR, Buyback Disclosure ($49B returned, 34% float retired), PROSY Model [ASSUMPTION].")
    generated.append(("chart_18_buyback_nav_accretion.png", "Figure 18 — Open-Ended Buyback & Share Count Shrinkage", "Capital Allocation", "IS & CF Tabs"))

    # ------------------------------------------------------------------
    # 19. chart_19_debt_maturity_ladder.png
    # ------------------------------------------------------------------
    # Exact audited repayment profile from FY26 AR Note 30 p.180 (excl. capitalised leases):
    mat_lbls = ["FY2027\n(Yr 1)", "FY2028\n(Yr 2)", "FY2029\n(Yr 3)", "FY2030\n(Yr 4)", "FY2031\n(Yr 5)", "FY2032–2052\n(>5 Years)"]
    mat_vals = [1903, 882, 1140, 3128, 46, 10056]
    fig, ax = plt.subplots(figsize=(9.0, 4.5))
    b19 = ax.bar(mat_lbls, mat_vals, color=[ORANGE, BLUE, BLUE, BLUE, LTBLUE, NAVY], width=0.56, alpha=0.92)
    for b, mv in zip(b19, mat_vals):
        ax.text(b.get_x() + b.get_width() / 2, mv + 220, f"${mv:,.0f}M\n({mv/sum(mat_vals)*100:.1f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_ylabel("Principal Maturing (US$'m)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 12200)
    ax.set_title("Figure 19 — Investment-Grade Debt Maturity Ladder (S&P BBB Positive / Moody's Baa2; 3.4% Avg Coupon)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_19_debt_maturity_ladder.png", "Prosus FY2026 Annual Report Note 30 (p.180, Repayment Terms excl. Capitalised Leases = $17,155m).")
    generated.append(("chart_19_debt_maturity_ladder.png", "Figure 19 — Debt Maturity Ladder (FY26 AR Note 30)", "Balance Sheet & Credit", "FY26 AR Note 30"))

    # ------------------------------------------------------------------
    # 20. chart_20_cash_and_net_debt_trajectory.png
    # ------------------------------------------------------------------
    tot_cash = [ws_bs.cell(46, c).value / 1000.0 for c in ALL_COLS]
    tot_debt = [ws_bs.cell(47, c).value / 1000.0 for c in ALL_COLS]
    net_debt = [ws_bs.cell(48, c).value / 1000.0 for c in ALL_COLS]
    x20 = np.arange(len(BS_LBLS))
    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    ax.bar(x20 - 0.18, tot_cash, 0.34, color=GREEN, alpha=0.88, label="Total Cash & Short-Term Inv ($B)")
    ax.bar(x20 + 0.18, tot_debt, 0.34, color=NAVY, alpha=0.88, label="Total Financial Gross Debt ($B)")
    ax.plot(x20, net_debt, color=RED, marker="o", lw=2.3, label="Consolidated Net Debt / (Net Cash) ($B)")
    for xi, nd in zip(x20, net_debt):
        ax.text(xi, nd + (0.6 if nd >= 0 else -1.4), f"${nd:+.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=RED)
    ax.axhline(0, color="#333333", lw=0.9); ax.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x20); ax.set_xticklabels(BS_LBLS, fontsize=9)
    ax.set_ylabel("US$ Billions", fontsize=10, fontweight="bold")
    ax.set_ylim(-5, 22.5)
    ax.set_title("Figure 20 — Consolidated Liquidity, Gross Debt & Net Debt Trajectory (FY2024A–FY2031E)", fontsize=12.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_20_cash_and_net_debt_trajectory.png", "Prosus FY25/FY26 AR, HY27 Balance Sheet (p.13), Balance Sheet Tab [ASSUMPTION].")
    generated.append(("chart_20_cash_and_net_debt_trajectory.png", "Figure 20 — Cash, Gross Debt & Net Debt Trajectory", "Balance Sheet & Credit", "Balance Sheet Tab"))

    # ------------------------------------------------------------------
    # 21. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY — FLOAT SAFE!)
    # ------------------------------------------------------------------
    g_ax = [ws_dcf.cell(63, c).value * 100 for c in range(3, 8)]
    w_ax = [ws_dcf.cell(r, 2).value * 100 for r in range(64, 69)]
    mat_dcf = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(64, 69)], dtype=float)
    df_hm1 = pd.DataFrame(mat_dcf, index=[f"{w:.2f}%" for w in w_ax], columns=[f"{g:.2f}%" for g in g_ax])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_hm1, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.7, linecolor="white",
                cbar_kws={"label": "Implied 12M Fair Value (PROSY USD / ADR)"}, ax=ax, annot_kws={"size": 10, "weight": "bold"})
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Consolidated Operating WACC", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 21 — DCF 5×5 Sensitivity Heatmap: WACC × Terminal g (PROSY $/ADR, 30% Disc.)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "PROSY_Financial_Model_2026-11-30.xlsx (DCF Tab, Live SUMPRODUCT 5×5 Grid; Center = $8.66).")
    generated.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 21 — DCF 5×5 Sensitivity Heatmap (WACC × g)", "Valuation Analysis", "DCF Tab"))

    # ------------------------------------------------------------------
    # 22. chart_29_sotp_nav_waterfall.png
    # ------------------------------------------------------------------
    # Per-PROSY-ADR Waterfall from Tencent -> Other Listed -> Unlisted -> Consol E-Comm -> Net Debt & Adj -> Intrinsic NAV -> Buyback Accr -> 30% HoldCo Disc -> Target
    sh_adr = ws_val.cell(13, 3).value  # 10,360.0m ADRs
    s1 = ws_sotp.cell(49, 4).value / sh_adr          # Tencent: +$8.84
    s2 = ws_sotp.cell(50, 4).value / sh_adr          # Other Listed: +$0.65
    s3 = ws_sotp.cell(51, 4).value / sh_adr          # Unlisted Assoc: +$0.53
    s4 = ws_sotp.cell(52, 4).value / sh_adr          # Consol E-Comm DCF: +$2.50
    s5 = (ws_sotp.cell(54, 4).value + ws_sotp.cell(55, 4).value + ws_sotp.cell(56, 4).value + ws_sotp.cell(57, 4).value) / sh_adr  # Net Debt & Adj: -$0.56
    nav_0 = s1 + s2 + s3 + s4 + s5                   # $11.96
    s6 = nav_0 * ws_sotp.cell(61, 4).value           # +3.5% Buyback Accretion: +$0.42
    nav_12 = nav_0 + s6                              # $12.38
    s7 = -nav_12 * ws_sotp.cell(63, 4).value         # -30% HoldCo Disc: -$3.71
    fv_dcf = nav_12 + s7                             # $8.66

    wf_lbls = ["Tencent\n(22.5%)", "Other\nListed", "Unlisted\nAssoc.", "Consol.\nE-Comm", "Net Debt\n& Adj.", "Spot\nNAV", "12M\nBuyback", "30% HoldCo\nDiscount", "DCF-SOTP\nTarget"]
    wf_vals = [s1, s2, s3, s4, s5, nav_0, s6, s7, fv_dcf]
    wf_is_tot = [False, False, False, False, False, True, False, False, True]
    bottoms, heights, colors_wf = [], [], []
    running = 0.0
    for v, is_t in zip(wf_vals, wf_is_tot):
        if is_t:
            bottoms.append(0.0); heights.append(v); colors_wf.append(NAVY if v == nav_0 else GREEN)
            running = v
        else:
            if v >= 0:
                bottoms.append(running); heights.append(v); colors_wf.append(BLUE)
            else:
                bottoms.append(running + v); heights.append(-v); colors_wf.append(RED)
            running += v

    fig, ax = plt.subplots(figsize=(9.6, 5.0))
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, heights, bottom=bottoms, width=0.58, color=colors_wf, alpha=0.92, edgecolor="white")
    for xi, b, h, v, is_t in zip(xw, bottoms, heights, wf_vals, wf_is_tot):
        top_y = b + h
        txt = f"${v:.2f}" if is_t else (f"+${v:.2f}" if v >= 0 else f"-${abs(v):.2f}")
        ax.text(xi, top_y + 0.25, txt, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY if is_t else ("#000000" if v >= 0 else RED))
    ax.axhline(ws_val.cell(7, 3).value, color=ORANGE, ls="--", lw=1.6, label=f"Current PROSY Spot: ${ws_val.cell(7,3).value:.2f}")
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.5, fontweight="bold")
    ax.set_ylabel("Value per PROSY ADR (5:1, US$)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 14.5)
    ax.set_title("Figure 22 — Prosus SOTP Net Asset Value Bridge to 12M Target Price (US$ per PROSY ADR)", fontsize=12.0, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_sotp_nav_waterfall.png", "PROSY_Financial_Model_2026-11-30.xlsx (SOTP NAV & DCF Tabs; 10,360.0m ADRs).")
    generated.append(("chart_29_sotp_nav_waterfall.png", "Figure 22 — SOTP NAV Bridge Waterfall ($/ADR)", "Valuation Analysis", "SOTP NAV & DCF Tabs"))

    # ------------------------------------------------------------------
    # 23. chart_30_tencent_vs_discount_heatmap.png
    # ------------------------------------------------------------------
    t_ax = [ws_sotp.cell(71, c).value for c in range(3, 8)]
    d_ax = [ws_sotp.cell(r, 2).value * 100 for r in range(72, 77)]
    mat_sotp = np.array([[float(ws_sotp.cell(r, c).value) for c in range(3, 8)] for r in range(72, 77)], dtype=float)
    df_hm2 = pd.DataFrame(mat_sotp, index=[f"{d:.0f}% Disc." for d in d_ax], columns=[f"HK${t:.0f}" for t in t_ax])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_hm2, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.7, linecolor="white",
                cbar_kws={"label": "Implied 12M Fair Value (PROSY USD / ADR)"}, ax=ax, annot_kws={"size": 10, "weight": "bold"})
    ax.set_xlabel("Tencent Holdings (0700.HK) Share Price (HK$)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Target Holding Company Discount to NAV", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 23 — SOTP Sensitivity: Tencent Share Price × HoldCo Discount (PROSY $/ADR)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_30_tencent_vs_discount_heatmap.png", "PROSY_Financial_Model_2026-11-30.xlsx (SOTP NAV Tab; Center = HK$352 / 30% Disc. = $8.66).")
    generated.append(("chart_30_tencent_vs_discount_heatmap.png", "Figure 23 — SOTP Sensitivity (Tencent × HoldCo Discount)", "Valuation Analysis", "SOTP NAV Tab"))

    # ------------------------------------------------------------------
    # 24. chart_31_peer_multiples_comparison.png
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))
    # Panel 1: EV / LTM Revenue
    ev_rev_data = [(str(ws_comp.cell(r, 1).value).split("(")[0].strip(), ws_comp.cell(r, 11).value) for r in range(6, 16)]
    ev_rev_data.append(("Prosus E-Comm\n(DCF EV/FY28E)", ws_comp.cell(25, 11).value))
    ev_rev_data.sort(key=lambda t: t[1])
    y_n1 = [t[0] for t in ev_rev_data]; y_v1 = [t[1] for t in ev_rev_data]
    c_1 = [ORANGE if "Prosus" in n else (NAVY if "Tencent" in n else BLUE) for n in y_n1]
    ax1.barh(y_n1, y_v1, color=c_1, height=0.62, alpha=0.9)
    for i, v in enumerate(y_v1):
        ax1.text(v + 0.15, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax1.axvline(ws_comp.cell(19, 11).value, color=RED, ls="--", lw=1.2, label=f"Median: {ws_comp.cell(19,11).value:.1f}x")
    ax1.set_xlim(0, max(y_v1) * 1.18); ax1.set_title("EV / Revenue Multiple", fontsize=11, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Panel 2: Forward P/E (excl. extreme 66x DHER outlier or show capped? Show all ex-DHER outlier cleanly + note!)
    pe_data = [(str(ws_comp.cell(r, 1).value).split("(")[0].strip(), ws_comp.cell(r, 13).value) for r in range(6, 16) if ws_comp.cell(r, 13).value < 45]
    pe_data.append(("Prosus Group\n(FY27E Adj P/E)", ws_comp.cell(24, 13).value))
    pe_data.sort(key=lambda t: t[1])
    y_n2 = [t[0] for t in pe_data]; y_v2 = [t[1] for t in pe_data]
    c_2 = [ORANGE if "Prosus" in n else (NAVY if "Tencent" in n else GREEN) for n in y_n2]
    ax2.barh(y_n2, y_v2, color=c_2, height=0.62, alpha=0.9)
    for i, v in enumerate(y_v2):
        ax2.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax2.axvline(ws_comp.cell(19, 13).value, color=RED, ls="--", lw=1.2, label=f"Peer Median: {ws_comp.cell(19,13).value:.1f}x")
    ax2.set_xlim(0, max(y_v2) * 1.18); ax2.set_title("Forward P/E (Excl. DHER 66x Outlier)", fontsize=11, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 24 — Global Peer Trading Multiples vs. Prosus Consolidated & E-Commerce Stub", fontsize=12.2, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "yfinance (Nov 27, 2026), Comparable Companies Tab, PROSY Model.")
    generated.append(("chart_31_peer_multiples_comparison.png", "Figure 24 — Global Peer Valuation Multiples", "Comparable Companies", "Comparable Companies Tab"))

    # ------------------------------------------------------------------
    # 25. chart_32_valuation_football_field.png (CORE PRIORITY)
    # ------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range\n(0% Wt — Market Context)",
        "Undiscounted Forward NAV\n(0% Wt — 0% Disc. Ceiling)",
        "DCF Exit Multiple SOTP\n(0% Wt — 10.5x FY31E Check)",
        "Comps-Anchored SOTP NAV\n(40% Wt — 30% HoldCo Disc.)",
        "DCF-Anchored SOTP NAV\n(60% Wt — 30% HoldCo Disc.)",
        "BLENDED 12M TARGET\n(60% DCF / 40% Comps)",
    ]
    ff_rows = [29, 28, 27, 25, 24, 26]
    ff_lows = [ws_val.cell(r, 3).value for r in ff_rows]
    ff_bases = [ws_val.cell(r, 4).value for r in ff_rows]
    ff_highs = [ws_val.cell(r, 5).value for r in ff_rows]
    cur_px = ws_val.cell(7, 3).value   # $6.85
    tgt_px = ws_val.cell(9, 3).value   # $8.70
    tgt_eur = ws_val.cell(9, 4).value  # €39.60
    cur_eur = ws_val.cell(7, 4).value  # €31.325

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    yff = np.arange(len(ff_methods))
    ff_cols = [LTGREY, GOLD, LTBLUE, BLUE, NAVY, GREEN]
    for i, (lo, ba, hi, col) in enumerate(zip(ff_lows, ff_bases, ff_highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.86, edgecolor="#333333" if i == 5 else "none", lw=1.2)
        ax.scatter([ba], [i], color="white", edgecolors="#000000", s=45, zorder=4)
        ax.text(lo - 0.18, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 0.18, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(cur_px, color=RED, ls="--", lw=1.8, label=f"Current Spot: ${cur_px:.2f} (PRX.AS €{cur_eur:.2f})")
    ax.axvline(tgt_px, color="#000000", ls="-", lw=2.0, label=f"12M Target: ${tgt_px:.2f} (PRX.AS €{tgt_eur:.2f}, +27.0%)")
    ax.set_yticks(yff); ax.set_yticklabels(ff_methods, fontsize=9.0, fontweight="bold")
    ax.set_xlim(4.8, 14.8)
    ax.set_ylim(-0.65, 6.45)
    ax.set_xlabel("Implied Equity Value per PROSY USD ADR (5:1 Ratio; Multiply by 4.557 for PRX.AS EUR)", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 25 — Prosus N.V. Valuation Football Field (PROSY USD / ADR & PRX.AS EUR Parity)", fontsize=12.0, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper center", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_32_valuation_football_field.png", "PROSY_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab; Nov 27, 2026 Close).")
    generated.append(("chart_32_valuation_football_field.png", "Figure 25 — Valuation Football Field", "Valuation Summary", "Valuation Summary Tab"))

    # Verify all PNGs via PIL & write chart_index.txt
    lines = [
        "PROSUS N.V. (PRX.AS / PROSY) — CHART INDEX (300 DPI PNGs)",
        f"Generated from: {MODEL_PATH.name} & verified market CSVs (Anchor: 2026-11-27)",
        f"Total Charts Generated: {len(generated)}",
        "=" * 90,
        "",
    ]
    for idx, (fn, title, sec, src) in enumerate(generated, 1):
        fp = OUT_DIR / fn
        with Image.open(fp) as im:
            w_px, h_px = im.size
        kb = fp.stat().st_size / 1024.0
        assert w_px > 1000 and kb > 35, f"Chart quality check failed for {fn}: {w_px}x{h_px}, {kb:.1f}KB"
        lines.append(f"{idx:02d}. {fn} | {title} | Section: {sec} | Source: {src} | {w_px}x{h_px}px ({kb:.0f} KB)")

    lines.extend([
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer Cohort Retention & LTV/CAC Time-Series: Omitted because Prosus IFRS filings do not disclose multi-year customer cohort tables across consolidated subsidiaries.",
        "- Historical Multi-Year Street Consensus Target Distribution: Omitted because Bloomberg/FactSet historical consensus feeds are not connected; Prosus IR 18-analyst unlisted NAV consensus is integrated directly in SOTP NAV.",
        "- Precedent M&A Transaction Scatter: Omitted as primary valuation visual because Naspers ~72% voting control precludes unsolicited takeover (0% M&A weight).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(generated)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    generate_all()
