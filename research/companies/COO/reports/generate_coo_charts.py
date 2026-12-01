#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator for The Cooper Companies, Inc. (NASDAQ: COO)
Generates 22 publication-grade 300 DPI PNGs directly from the LibreOffice-recalculated
Excel workbook (data_only=True) and live Yahoo Finance price history, plus chart_index.txt.
"""

from __future__ import annotations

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

MODEL_PATH = Path("research/companies/COO/models/COO_Financial_Model_2026-11-30.xlsx")
PRICE_CSV = Path("research/companies/COO/data/price_history_daily.csv")
OUT_DIR = Path("research/companies/COO/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8


def finalize(fig, ax_list, filename: str, source: str) -> Path:
    if not isinstance(ax_list, (list, tuple)):
        ax_list = [ax_list]
    for ax in ax_list:
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.text(0.02, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify readability via PIL
    with Image.open(out) as im:
        im.verify()
    return out


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns (skip LTM col 7 for smooth annual time-series FY22A..FY30E)
    ANN_COLS = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    YRS = [ws_is.cell(4, c).value for c in ANN_COLS]  # FY2022A..FY2030E
    LAST_ACT_IDX = 3  # FY2025A

    def get_series(ws, row, cols=ANN_COLS):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    index_entries = []

    def log_chart(fn: str, title: str, sec: str, src: str):
        index_entries.append((fn, title, sec, src))

    # ── CHART 01: 24M Stock Price Performance vs Benchmarks (Page 1 Figure 1) ──
    df_px = pd.read_csv(PRICE_CSV, index_col=0, parse_dates=True).loc["2024-11-27":"2026-11-27"].dropna(subset=["COO", "^GSPC"])
    norm = pd.DataFrame({
        "COO": df_px["COO"] / df_px["COO"].iloc[0] * 100.0,
        "S&P 500": df_px["^GSPC"] / df_px["^GSPC"].iloc[0] * 100.0,
        "Health Care (XLV)": df_px["XLV"] / df_px["XLV"].iloc[0] * 100.0,
        "Alcon (ALC)": df_px["ALC"] / df_px["ALC"].iloc[0] * 100.0,
    })
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.4), gridspec_kw={"height_ratios": [1.3, 1.0]}, sharex=True)
    ax1.plot(df_px.index, df_px["COO"], color=NAVY, lw=2.2, label="COO Share Price ($)")
    ax1.axhline(83.00, color=GREEN, ls="--", lw=1.4, label="12M Target: $83.00 (+33.3%)")
    ax1.axhline(62.28, color=RED, ls=":", lw=1.2, label="Close 11/27/26: $62.28")
    # Annotate key 2025-2026 catalysts (offset cleanly inside plot bounds)
    for dt_s, lbl, dx_days, dy in [
        ("2025-12-05", "Dec '25: Strategic\nReview Launch", -55, 8),
        ("2026-09-10", "Sep '26: No-Sale\n& CVI Destock ($54.17)", -95, -6),
        ("2026-10-27", "Oct '26: CEO Exit /\nRosebrough Chair", -85, 16),
    ]:
        sub = df_px.loc[dt_s:]
        if len(sub) > 0:
            xpt = sub.index[0]
            ypt = float(sub["COO"].iloc[0])
            ax1.annotate(lbl, xy=(xpt, ypt), xytext=(xpt + pd.Timedelta(days=dx_days), ypt + dy),
                         fontsize=7.3, fontweight="bold", color="#333333",
                         arrowprops=dict(arrowstyle="->", color="#555555", lw=0.8),
                         ha="center")
    ax1.set_ylim(44, 118)
    ax1.set_ylabel("Share Price ($)", fontweight="bold")
    ax1.set_title("Figure 1 - CooperCompanies (COO) 24-Month Share Price & Relative Performance", fontsize=11.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper right", frameon=True, facecolor="white", fontsize=7.8)

    ax2.plot(norm.index, norm["COO"], color=NAVY, lw=2.0, label="COO")
    ax2.plot(norm.index, norm["S&P 500"], color=GREY, lw=1.4, ls="--", label="S&P 500")
    ax2.plot(norm.index, norm["Health Care (XLV)"], color=LTBLUE, lw=1.4, label="Health Care (XLV)")
    ax2.plot(norm.index, norm["Alcon (ALC)"], color=ORANGE, lw=1.4, label="Alcon (ALC)")
    ax2.axhline(100, color="#999999", lw=0.7, ls=":")
    ax2.set_ylabel("Indexed (100)", fontweight="bold")
    ax2.legend(loc="lower left", ncol=4, frameon=False, fontsize=8.0)
    fn = "chart_01_stock_price_performance.png"
    finalize(fig, [ax1, ax2], fn, "Yahoo Finance daily closing prices through 2026-11-27; SEC Form 8-K filings.")
    log_chart(fn, "Figure 1 - COO 24-Month Stock Price & Relative Performance", "Page 1 Summary", "Yahoo Finance (2026-11-27)")

    # ── CHART 02: Consolidated Revenue & YoY Growth ────────────────────────────
    revs = get_series(ws_is, 5)
    grs = [None] + [float(ws_is.cell(6, c).value) * 100 for c in ANN_COLS[1:]]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(YRS))
    colors = [NAVY if i <= LAST_ACT_IDX else LTBLUE for i in range(len(YRS))]
    bars = ax1.bar(x, revs, width=0.58, color=colors, alpha=0.92, label="Consolidated Revenue ($M)")
    ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.text(LAST_ACT_IDX + 0.65, max(revs) * 1.02, "Projected [ASSUMPTION] →", fontsize=8.5, color="#595959")
    for idx_b, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 70, f"${revs[idx_b]:,.0f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(x[1:], grs[1:], color=ORANGE, marker="o", lw=2.2, label="YoY Growth %")
    for idx_g in range(1, len(YRS)):
        ax2.text(x[idx_g], grs[idx_g] + 0.45, f"{grs[idx_g]:.1f}%", ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(YRS, rotation=25, ha="right")
    ax1.set_ylabel("Revenue ($M)", fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax2.set_ylim(0, 12.5)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 - Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    fn = "chart_02_revenue_growth_trajectory.png"
    finalize(fig, [ax1], fn, "COO FY24/FY25 Form 10-K, Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")
    log_chart(fn, "Figure 2 - Consolidated Revenue & YoY Growth Trajectory", "Financial Performance", "COO 10-K/10-Q & Draft Model")

    # ── CHART 03 ⭐: Revenue by Product / Segment (Stacked Area) ───────────────
    s_dict = {
        "CVI: Toric & Multifocal": get_series(ws_rev, 6),
        "CVI: Sphere & Other": get_series(ws_rev, 8),
        "CSI: Office & Surgical": get_series(ws_rev, 14),
        "CSI: Fertility": get_series(ws_rev, 16),
    }
    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    ax.stackplot(x, *s_dict.values(), labels=list(s_dict.keys()), colors=[NAVY, BLUE, GREEN, ORANGE], alpha=0.88)
    ax.axvline(LAST_ACT_IDX, color="#333333", ls="--", lw=1.2)
    ax.text(LAST_ACT_IDX + 0.12, max(revs) * 1.03, "Projected [ASSUMPTION] →", fontsize=8.5, color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($M)", fontweight="bold")
    ax.set_ylim(0, max(revs) * 1.15)
    ax.set_title("Figure 3 - Revenue by Product / Segment (Stacked Area, FY2022A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    fn = "chart_03_revenue_by_product_stacked_area.png"
    finalize(fig, ax, fn, "COO FY24/FY25 Form 10-K Note 12 (ASC 280), Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")
    log_chart(fn, "Figure 3 - Revenue by Product / Segment (Stacked Area)", "Core Financial (Priority ⭐)", "Revenue Model Tab")

    # ── CHART 04 ⭐: Revenue by Geography (Stacked Bar) ──────────────────────
    g_dict = {
        "United States": get_series(ws_rev, 26),
        "Europe (EMEA)": get_series(ws_rev, 27),
        "Rest of World (APAC & Other)": get_series(ws_rev, 28),
    }
    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    bottom = np.zeros(len(YRS))
    for idx_g, (reg, vals) in enumerate(g_dict.items()):
        arr = np.asarray(vals)
        ax.bar(x, arr, width=0.60, bottom=bottom, label=reg, color=[NAVY, LTBLUE, ORANGE][idx_g], alpha=0.92)
        bottom += arr
    for i_t, tot in enumerate(bottom):
        ax.text(x[i_t], tot + 70, f"${tot:,.0f}", ha="center", fontsize=8.0, fontweight="bold")
    ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($M)", fontweight="bold")
    ax.set_ylim(0, max(bottom) * 1.15)
    ax.set_title("Figure 4 - Consolidated Revenue by Geography (FY2022A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.0)
    fn = "chart_04_revenue_by_geography_stacked_bar.png"
    finalize(fig, ax, fn, "COO FY24/FY25 Form 10-K Note 12 Unaffiliated Sales, internal draft model [ASSUMPTION].")
    log_chart(fn, "Figure 4 - Consolidated Revenue by Geography (Stacked Bar)", "Core Financial (Priority ⭐)", "Revenue Model Tab")

    # ── CHART 05: Dual-Segment Economics (CVI vs CSI Revenue & GAAP OpInc) ────
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.6))
    seg_yrs = ["FY2023A", "FY2024A", "FY2025A", "9M FY26A"]
    cvi_rev_s = [2423.7, 2609.4, 2743.8, 2135.6]
    csi_rev_s = [1169.5, 1286.0, 1348.6, 1036.2]
    cvi_opi_s = [587.7, 676.2, 729.6, 631.3]
    csi_opi_s = [16.1, 118.3, 43.4, -157.1]  # 9M FY26 includes -$272M fertility litigation
    xs = np.arange(len(seg_yrs))
    ax1.bar(xs - 0.18, cvi_rev_s, 0.35, color=NAVY, label="CooperVision (CVI)")
    ax1.bar(xs + 0.18, csi_rev_s, 0.35, color=GREEN, label="CooperSurgical (CSI)")
    ax1.set_xticks(xs); ax1.set_xticklabels(seg_yrs)
    ax1.set_ylabel("Net Sales ($M)", fontweight="bold")
    ax1.set_title("Segment Revenue ($M)", fontweight="bold")
    ax1.legend(frameon=False, fontsize=8.5)

    ax2.bar(xs - 0.18, cvi_opi_s, 0.35, color=NAVY, label="CVI GAAP OpInc (26-30% Margin)")
    ax2.bar(xs + 0.18, csi_opi_s, 0.35, color=ORANGE, label="CSI GAAP OpInc (Incl. Amort & 9M26 Litig)")
    ax2.axhline(0, color="#333333", lw=0.8)
    ax2.annotate("-$272M Fertility\nLitigation Accrual", xy=(3.18, -157.1), xytext=(2.2, -135),
                 fontsize=7.5, color=RED, fontweight="bold", arrowprops=dict(arrowstyle="->", color=RED))
    ax2.set_xticks(xs); ax2.set_xticklabels(seg_yrs)
    ax2.set_ylabel("GAAP Operating Income ($M)", fontweight="bold")
    ax2.set_title("Segment GAAP Operating Income ($M)", fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=7.8)
    fig.suptitle("Figure 5 - Dual-Segment Architecture: CVI Drives Profit Quality While CSI Absorbs Amortization", fontsize=11.5, fontweight="bold", y=1.02)
    fn = "chart_05_segment_mix_cvi_vs_csi.png"
    finalize(fig, [ax1, ax2], fn, "COO FY2025 Form 10-K Note 12 & Q3 FY2026 Form 10-Q Note 11.")
    log_chart(fn, "Figure 5 - Dual-Segment Revenue & GAAP Operating Income (CVI vs. CSI)", "Company 101", "FY25 10-K & Q3 FY26 10-Q")

    # ── CHART 06: CooperVision Regional Trajectory (Americas, EMEA, APAC) ──────
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    cvi_p = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3 FY26"]
    xp = np.arange(len(cvi_p))
    w = 0.25
    am = [991.3, 1067.3, 1124.3, 1158.8]
    em = [891.6, 988.3, 1064.4, 1158.6]
    ap = [540.8, 553.8, 555.1, 527.9]
    ax.bar(xp - w, am, w, color=NAVY, label="Americas (Q3 U.S. Destock)")
    ax.bar(xp, em, w, color=LTBLUE, label="EMEA (+12% in 9M FY26)")
    ax.bar(xp + w, ap, w, color=ORANGE, label="Asia Pacific (-7% in 9M FY26)")
    for i in range(len(cvi_p)):
        ax.text(xp[i]-w, am[i]+15, f"${am[i]:,.0f}", ha="center", fontsize=7.5)
        ax.text(xp[i], em[i]+15, f"${em[i]:,.0f}", ha="center", fontsize=7.5)
        ax.text(xp[i]+w, ap[i]+15, f"${ap[i]:,.0f}", ha="center", fontsize=7.5)
    ax.set_xticks(xp); ax.set_xticklabels(cvi_p)
    ax.set_ylabel("CooperVision Net Sales ($M)", fontweight="bold")
    ax.set_ylim(0, 1380)
    ax.set_title("Figure 6 - CooperVision Regional Revenue Mix: EMEA Surges to Parity with Americas", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    fn = "chart_06_cvi_regional_performance.png"
    finalize(fig, ax, fn, "COO FY2024 & FY2025 Form 10-K, Q3 FY2026 Form 10-Q MD&A.")
    log_chart(fn, "Figure 6 - CooperVision Regional Performance (Americas / EMEA / APAC)", "Company 101", "10-K & Q3 FY26 10-Q")

    # ── CHART 07: CVI Specialty Mix Shift (Toric & Multifocal > 50%) ──────────
    tm = get_series(ws_rev, 6)
    cvi_tot = get_series(ws_rev, 10)
    tm_pct = [100.0 * a / b for a, b in zip(tm, cvi_tot)]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(x, tm_pct, color=NAVY, marker="s", lw=2.5, markersize=7, label="Toric & Multifocal % of CVI Sales")
    ax.axhline(50.0, color=GREEN, ls="--", lw=1.2, label="50% Specialty Mix Threshold (Crossed in LTM Q3 FY26)")
    for i, val in enumerate(tm_pct):
        ax.text(x[i], val + 0.6, f"{val:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25, ha="right")
    ax.set_ylabel("Share of CooperVision Revenue (%)", fontweight="bold")
    ax.set_ylim(42, 58)
    ax.set_title("Figure 7 - CooperVision Structural Mix Shift Toward High-Margin Toric & Multifocal Lenses", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    fn = "chart_07_cvi_specialty_mix_shift.png"
    finalize(fig, ax, fn, "COO FY24/FY25 Form 10-K, Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")
    log_chart(fn, "Figure 7 - CooperVision Toric & Multifocal Mix Shift", "Company 101", "Revenue Model Tab")

    # ── CHART 08: Corporate & 2025-2026 Governance Inflection Timeline ────────
    fig, ax = plt.subplots(figsize=(9.2, 4.2))
    events = [
        ("2005", "Ocular Sciences\n($1.2B)"),
        ("2014", "Sauflon / clariti\n($1.2B)"),
        ("2017", "Paragard IUD\n($1.1B)"),
        ("2019", "MiSight FDA\nApproval"),
        ("2021", "Generate Life\nSci ($1.6B)"),
        ("Feb '24", "4-for-1 Split;\nCook Assets"),
        ("Dec '25", "Browning West;\nStrat. Review"),
        ("Sep '26", "Retain CSI;\n$3B Buyback"),
        ("Oct '26", "CEO Exit;\nRosebrough Chair"),
    ]
    xe = np.arange(len(events))
    ax.axhline(0, color=NAVY, lw=2.5, zorder=1)
    for i, (dt, txt) in enumerate(events):
        y_off = 0.65 if i % 2 == 0 else -0.65
        col_pt = RED if i >= 6 else NAVY
        ax.scatter(i, 0, s=110, color=col_pt, zorder=3)
        ax.plot([i, i], [0, y_off * 0.72], color="#777777", lw=1.0, zorder=2)
        ax.text(i, y_off, f"{dt}\n{txt}", ha="center", va="center", fontsize=8.0,
                fontweight="bold" if i >= 6 else "normal",
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#FFF2CC" if i >= 6 else "#D9E1F2", edgecolor=col_pt, lw=0.9))
    ax.set_xlim(-0.7, len(events) - 0.3); ax.set_ylim(-1.25, 1.25)
    ax.axis("off")
    ax.set_title("Figure 8 - CooperCompanies Corporate Milestones & 2025–2026 Governance Transformation", fontsize=12.0, fontweight="bold", pad=10)
    fn = "chart_08_corporate_timeline_milestones.png"
    finalize(fig, [], fn, "COO SEC Form 10-K & Form 8-K filings (2005–2026).")
    log_chart(fn, "Figure 8 - Corporate Milestones & 2025-2026 Activist/Governance Timeline", "Company 101", "SEC 10-K & 8-K Filings")

    # ── CHART 10: Gross Margin Expansion Trajectory ───────────────────────────
    gm_gaap = [float(ws_is.cell(9, c).value) * 100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(x, gm_gaap, color=NAVY, marker="o", lw=2.5, label="GAAP Gross Margin %")
    ax.fill_between(x, [62]*len(x), gm_gaap, color=LTBLUE, alpha=0.15)
    for i, v in enumerate(gm_gaap):
        ax.text(x[i], v + 0.35, f"{v:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25, ha="right")
    ax.set_ylabel("Gross Margin (%)", fontweight="bold")
    ax.set_ylim(62, 72)
    ax.set_title("Figure 9 - GAAP Gross Margin Recovery & Scale Expansion (FY2022A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=False, fontsize=9.0)
    fn = "chart_10_gross_margin_trajectory.png"
    finalize(fig, ax, fn, "COO FY24/FY25 Form 10-K, Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")
    log_chart(fn, "Figure 9 - GAAP Gross Margin Trajectory", "Financial Performance", "Income Statement Tab")

    # ── CHART 11: GAAP EBIT, Non-GAAP EBIT & GAAP EBITDA Margins ─────────────
    ebit_m = [float(ws_is.cell(17, c).value) * 100 for c in ANN_COLS]
    ng_ebit_m = [float(ws_is.cell(43, c).value) * 100 for c in ANN_COLS]
    ebitda_m = [float(ws_is.cell(35, c).value) * 100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", lw=2.4, label="GAAP EBITDA Margin % (SBC Expensed)")
    ax.plot(x, ng_ebit_m, color=GREEN, marker="s", lw=2.2, ls="--", label="Non-GAAP Operating Margin %")
    ax.plot(x, ebit_m, color=ORANGE, marker="^", lw=2.2, label="GAAP Operating Margin (EBIT) %")
    ax.annotate("FY26E Hit by One-Time\n-$272M Fertility Litig.", xy=(4, ebit_m[4]), xytext=(2.8, 10.5),
                fontsize=8.0, color=RED, fontweight="bold", arrowprops=dict(arrowstyle="->", color=RED))
    for i in [3, 5, 8]:
        ax.text(x[i], ebitda_m[i] + 0.8, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
        ax.text(x[i], ebit_m[i] - 1.6, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25, ha="right")
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax.set_ylim(8, 38)
    ax.set_title("Figure 10 - Margin Expansion Bridge: GAAP EBIT, Non-GAAP EBIT & GAAP EBITDA (FY22A–FY30E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    fn = "chart_11_ebit_ebitda_margins.png"
    finalize(fig, ax, fn, "COO SEC filings & internal draft model [ASSUMPTION]. SBC strictly expensed.")
    log_chart(fn, "Figure 10 - GAAP EBIT, Non-GAAP EBIT & EBITDA Margin Trajectory", "Financial Performance", "Income Statement Tab")

    # ── CHART 12: THE CORE FCF & CAPEX INFLECTION ────────────────────────────
    fcf = get_series(ws_cf, 32)
    capex_pct = [float(ws_cf.cell(35, c).value) * 100 for c in ANN_COLS]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.2))
    bar_c = [NAVY if i <= LAST_ACT_IDX else GREEN for i in range(len(YRS))]
    bars = ax1.bar(x, fcf, width=0.56, color=bar_c, alpha=0.90, label="Levered Free Cash Flow ($M)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 22, f"${fcf[i]:,.0f}", ha="center", fontsize=8.2, fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(x, capex_pct, color=RED, marker="D", lw=2.3, label="CapEx % of Revenue (RHS)")
    for i, v in enumerate(capex_pct):
        ax2.text(x[i], v + 0.35, f"{v:.1f}%", ha="center", fontsize=8.0, color=RED, fontweight="bold")
    ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.text(5.2, 1280, "FY26E–FY28E Cum. FCF = $2.53B\n(vs. Mgmt >$2.2B Objective)", fontsize=8.8, fontweight="bold",
             color=NAVY, bbox=dict(boxstyle="round,pad=0.35", facecolor="#D9E1F2", edgecolor=NAVY))
    ax1.set_xticks(x); ax1.set_xticklabels(YRS, rotation=25, ha="right")
    ax1.set_ylabel("Levered Free Cash Flow ($M)", fontweight="bold")
    ax2.set_ylabel("CapEx % of Revenue (%)", fontweight="bold", color=RED)
    ax1.set_ylim(0, 1450); ax2.set_ylim(0, 14)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 11 - The Free Cash Flow Inflection: MyDay CapEx Peaking -> FCF Tripling (FY22A–FY30E)", fontsize=12.0, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    fn = "chart_12_fcf_capex_inflection.png"
    finalize(fig, [ax1], fn, "COO FY24/FY25 Form 10-K, Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")
    log_chart(fn, "Figure 11 - CapEx Peak & Free Cash Flow Inflection", "Financial Performance", "Cash Flow Statement Tab")

    # ── CHART 13: GAAP vs Non-GAAP Diluted EPS Bridge (FY24A-FY30E) ──────────
    eps_cols = [5, 6, 8, 9, 10, 11, 12]
    eps_yrs = [ws_is.cell(4, c).value for c in eps_cols]
    xe2 = np.arange(len(eps_yrs))
    g_eps = [float(ws_is.cell(28, c).value) for c in eps_cols]
    ng_eps = [float(ws_is.cell(50, c).value) for c in eps_cols]
    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.bar(xe2 - 0.19, g_eps, 0.36, color=LTBLUE, label="GAAP Diluted EPS ($)")
    ax.bar(xe2 + 0.19, ng_eps, 0.36, color=NAVY, label="Non-GAAP Diluted EPS ($)")
    for i in range(len(eps_yrs)):
        ax.text(xe2[i] - 0.19, g_eps[i] + 0.12, f"${g_eps[i]:.2f}", ha="center", fontsize=8.0)
        ax.text(xe2[i] + 0.19, ng_eps[i] + 0.12, f"${ng_eps[i]:.2f}", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.set_xticks(xe2); ax.set_xticklabels(eps_yrs)
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold")
    ax.set_ylim(0, 7.9)
    ax.set_title("Figure 12 - GAAP vs. Non-GAAP Diluted EPS Reconciliation Trajectory (FY2024A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.0)
    fn = "chart_13_gaap_to_nongaap_eps_bridge.png"
    finalize(fig, ax, fn, "COO Q4 FY25 & Q3 FY26 Earnings Releases, FY25 10-K, internal draft model [ASSUMPTION].")
    log_chart(fn, "Figure 12 - GAAP vs. Non-GAAP Diluted EPS Bridge", "Financial Performance", "Income Statement Tab")

    # ── CHART 14: Bear / Base / Bull Scenario Comparison ──────────────────────
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.6))
    sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)"]
    sc_rev30 = [4619.8, 5298.0, 5729.1]
    sc_fcf2628 = [1915.3, 2530.7, 3023.1]
    sc_px = [52.77, 82.63, 112.80]
    sc_cols = [RED, NAVY, GREEN]
    b1 = ax1.bar(sc_names, sc_fcf2628, width=0.52, color=sc_cols, alpha=0.88)
    ax1.axhline(2200, color="#333333", ls="--", lw=1.2, label="Mgmt >$2.2B Objective")
    for i, b in enumerate(b1):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 55, f"${sc_fcf2628[i]:,.0f}M", ha="center", fontweight="bold", fontsize=8.8)
    ax1.set_ylabel("Cumulative FY26E–FY28E FCF ($M)", fontweight="bold")
    ax1.set_ylim(0, 3450); ax1.set_title("Cumulative 3-Year FCF ($M)", fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.2)

    b2 = ax2.bar(sc_names, sc_px, width=0.52, color=sc_cols, alpha=0.88)
    ax2.axhline(62.28, color="#333333", ls="--", lw=1.3, label="Current Price: $62.28")
    for i, b in enumerate(b2):
        ret = (sc_px[i] / 62.28 - 1) * 100
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 2.2, f"${sc_px[i]:.2f}\n({ret:+.1f}%)", ha="center", fontweight="bold", fontsize=8.5)
    ax2.set_ylabel("Implied Share Price ($)", fontweight="bold")
    ax2.set_ylim(0, 132); ax2.set_title("Blended Implied Share Price ($)", fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.2)
    fig.suptitle("Figure 13 - Bear / Base / Bull Scenario Outcomes (Prob.-Weighted EV: $81.20 / +30.4%)", fontsize=11.8, fontweight="bold", y=1.02)
    fn = "chart_14_scenario_revenue_fcf.png"
    finalize(fig, [ax1, ax2], fn, "COO integrated financial model Scenarios & Valuation Summary tabs [ASSUMPTION].")
    log_chart(fn, "Figure 13 - Bear / Base / Bull Scenario Outcomes", "Scenarios & Valuation", "Scenarios & Val Summary Tabs")

    # ── CHART 15: TAM / SAM / SOM Addressable Market ─────────────────────────
    cats = ["Core Soft\nContact Lenses", "OB/GYN Office,\nSurg. & LARC", "Global Fertility\n/ IVF ART", "Pediatric Myopia\nManagement"]
    tams = [11.2, 5.5, 2.8, 1.5]
    sams = [10.5, 3.0, 2.2, 0.8]
    soms = [2.68, 0.84, 0.55, 0.16]
    xt = np.arange(len(cats))
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.bar(xt - 0.25, tams, 0.24, color=LTGREY, edgecolor="#888888", label="Global TAM ($B)")
    ax.bar(xt, sams, 0.24, color=LTBLUE, label="Serviceable Market — SAM ($B)")
    ax.bar(xt + 0.25, soms, 0.24, color=NAVY, label="COO LTM Sales — SOM ($B)")
    for i in range(len(cats)):
        ax.text(xt[i] + 0.25, soms[i] + 0.2, f"${soms[i]:.2f}B", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.set_xticks(xt); ax.set_xticklabels(cats)
    ax.set_ylabel("Market Size ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 13.0)
    ax.set_title("Figure 14 - Addressable Market Sizing: $21B+ Global TAM Across Recurring Vision & Fertility", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=8.8)
    fn = "chart_15_tam_addressable_market.png"
    finalize(fig, ax, fn, "Internal TAM estimates triangulated from COO FY25 10-K, WHO data & peer filings [ASSUMPTION].")
    log_chart(fn, "Figure 14 - Addressable Market Sizing (TAM / SAM / SOM)", "Market Opportunity", "Task 1 Research [ASSUMPTION]")

    # ── CHART 16: Competitive Positioning Scatter (EBITDA Margin vs EV/EBITDA) ─
    p_tickers, p_em, p_eve = [], [], []
    for r in range(6, 15):
        p_tickers.append(ws_comp.cell(r, 2).value)
        p_em.append(float(ws_comp.cell(r, 11).value) * 100)
        p_eve.append(float(ws_comp.cell(r, 13).value))
    coo_em_27 = float(ws_comp.cell(23, 11).value) * 100
    coo_eve_27 = float(ws_comp.cell(23, 13).value)

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    ax.scatter(p_em, p_eve, s=110, color=LTBLUE, edgecolor=NAVY, lw=1.2, label="MedTech & Ophthalmic Peers (LTM)")
    ax.scatter([coo_em_27], [coo_eve_27], s=180, color=RED, marker="*", zorder=5, label="COO (FY27E Norm.: 30.7% Margin, 10.4x)")
    for t, xm, ym in zip(p_tickers, p_em, p_eve):
        ax.annotate(t, (xm, ym), xytext=(5, 5), textcoords="offset points", fontsize=8.5, fontweight="bold", color="#333333")
    ax.annotate("COO (FY27E)\nDeep Discount", (coo_em_27, coo_eve_27), xytext=(-68, -22), textcoords="offset points",
                fontsize=8.8, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED))
    # Regression trendline
    z = np.polyfit(p_em, p_eve, 1)
    xs_line = np.linspace(14, 32, 50)
    ax.plot(xs_line, np.poly1d(z)(xs_line), color="#777777", ls="--", lw=1.1, label="Peer Regression Line")
    ax.set_xlabel("EBITDA Margin (%)", fontweight="bold")
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontweight="bold")
    ax.set_xlim(14, 33); ax.set_ylim(9, 21)
    ax.set_title("Figure 15 - Peer Positioning: COO Trades at Deep Discount Despite Top-Quartile Margin Profile", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    fn = "chart_16_competitive_positioning_matrix.png"
    finalize(fig, ax, fn, "Yahoo Finance market data (2026-11-27), Comparable Companies tab & draft model.")
    log_chart(fn, "Figure 15 - Competitive Positioning Matrix (EBITDA Margin vs. EV/EBITDA)", "Competitive & Comps", "Comparable Companies Tab")

    # ── CHART 17: Global Soft Contact Lens 4-Player Oligopoly Share ──────────
    fig, ax = plt.subplots(figsize=(7.8, 4.6))
    olig_lbls = ["Johnson & Johnson\nVision Care (~37%)", "CooperVision\n(COO ~25%)", "Alcon Vision Care\n(ALC ~25%)", "Bausch + Lomb\n(BLCO ~9%)", "Regional / Other\n(~4%)"]
    olig_vals = [37, 25, 25, 9, 4]
    olig_cols = [LTBLUE, NAVY, ORANGE, GREEN, LTGREY]
    explode = (0, 0.07, 0, 0, 0)
    wedges, texts = ax.pie(olig_vals, labels=olig_lbls, colors=olig_cols, explode=explode, startangle=140,
                           wedgeprops=dict(width=0.52, edgecolor="white", lw=1.5), textprops=dict(fontsize=9.0, fontweight="bold"))
    ax.text(0, 0, "~95% Share\n4-Player\nOligopoly", ha="center", va="center", fontsize=10.0, fontweight="bold", color=NAVY)
    ax.set_title("Figure 16 - Global Soft Contact Lens Market Share (~$11.2B TAM, Est. 2026)", fontsize=12.0, fontweight="bold", pad=12)
    fn = "chart_17_contact_lens_oligopoly_share.png"
    finalize(fig, [], fn, "Internal estimates triangulated from JNJ, COO ($2.85B LTM), ALC & BLCO filings [ASSUMPTION].")
    log_chart(fn, "Figure 16 - Global Soft Contact Lens 4-Player Oligopoly Market Share", "Industry Overview", "Task 1 & Peer Filings [ASSUMPTION]")

    # ── CHART 25: Working Capital Efficiency (DSO / DIO / DPO) ───────────────
    dso_s = [float(ws_bs.cell(7, c).value) / float(ws_is.cell(5, c).value) * 365 for c in ANN_COLS]
    dio_s = [float(ws_bs.cell(8, c).value) / float(ws_is.cell(7, c).value) * 365 for c in ANN_COLS]
    dpo_s = [float(ws_bs.cell(21, c).value) / float(ws_is.cell(7, c).value) * 365 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(x, dio_s, color=NAVY, marker="o", lw=2.3, label="DIO (Inventory Days)")
    ax.plot(x, dso_s, color=LTBLUE, marker="s", lw=2.2, label="DSO (Receivables Days)")
    ax.plot(x, dpo_s, color=GREEN, marker="^", lw=2.2, label="DPO (Payables Days)")
    ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.1)
    for i in [0, 3, 8]:
        ax.text(x[i], dio_s[i] + 5, f"{dio_s[i]:.0f}d", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
        ax.text(x[i], dso_s[i] + 5, f"{dso_s[i]:.0f}d", ha="center", fontsize=8.0, color=LTBLUE)
    ax.set_xticks(x); ax.set_xticklabels(YRS, rotation=25, ha="right")
    ax.set_ylabel("Days", fontweight="bold")
    ax.set_ylim(40, 265)
    ax.set_title("Figure 17 - Working Capital Cycle Efficiency: Inventory Normalization Post-Capacity Buildout", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.8)
    fn = "chart_25_working_capital_cycle.png"
    finalize(fig, ax, fn, "COO Balance Sheet & Income Statement tabs (FY22A–FY30E) [ASSUMPTION].")
    log_chart(fn, "Figure 17 - Working Capital Cycle Efficiency (DSO / DIO / DPO)", "Financial Analysis", "Balance Sheet Tab")

    # ── CHART 26: Organic Deleveraging & Share Count Reduction ────────────────
    net_lev = [float(ws_bs.cell(47, c).value) for c in ANN_COLS]
    sh_out = [float(ws_bs.cell(50, c).value) for c in ANN_COLS]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    bars = ax1.bar(x, net_lev, width=0.52, color=[NAVY if i <= LAST_ACT_IDX else LTBLUE for i in range(len(YRS))], alpha=0.88, label="Net Debt / Non-GAAP EBITDA (x)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, max(0, b.get_height()) + 0.06, f"{net_lev[i]:.2f}x", ha="center", fontsize=8.2, fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(x, sh_out, color=ORANGE, marker="o", lw=2.4, label="Ending Basic Shares (M, RHS)")
    for i in [2, 3, 4, 8]:
        ax2.text(x[i], sh_out[i] + 1.4, f"{sh_out[i]:.1f}M", ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.axhline(0, color="#333333", lw=0.8)
    ax1.set_xticks(x); ax1.set_xticklabels(YRS, rotation=25, ha="right")
    ax1.set_ylabel("Net Debt / Non-GAAP EBITDA (x)", fontweight="bold")
    ax2.set_ylabel("Ending Basic Shares (Millions)", fontweight="bold", color=ORANGE)
    ax1.set_ylim(-0.3, 3.2); ax2.set_ylim(155, 210)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 18 - Dual Balance Sheet Catalyst: Rapid Deleveraging Alongside $2.4B+ Buybacks", fontsize=12.0, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    fn = "chart_26_deleveraging_share_buybacks.png"
    finalize(fig, [ax1], fn, "COO FY24/FY25 Form 10-K, Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")
    log_chart(fn, "Figure 18 - Deleveraging & Share Count Reduction Trajectory", "Capital Allocation", "Balance Sheet Tab")

    # ── CHART 28 ⭐: DCF Sensitivity 5x5 Heatmap (WACC x Terminal g) ─────────
    w_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(60, 65)]
    g_vals = [float(ws_dcf.cell(59, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(60, 65)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=62.28,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
                annot_kws={"size": 10, "weight": "bold"})
    # Highlight center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#000000", lw=2.5))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=11, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=11, fontweight="bold")
    ax.set_title("Figure 19 - DCF Sensitivity Heatmap: WACC vs. Terminal Growth (USD/share, Base = $79.95)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    fn = "chart_28_dcf_sensitivity_heatmap.png"
    finalize(fig, [], fn, "COO Financial Model DCF tab (Live SUMPRODUCT grid; centered on WACC 8.30%, g 2.75%; Current Price $62.28).")
    log_chart(fn, "Figure 19 - DCF 5x5 Sensitivity Heatmap (WACC vs. g)", "Valuation (Priority ⭐)", "DCF Tab")

    # ── CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ──────────────
    pv_ufcf = float(ws_dcf["C41"].value)
    pv_tv = float(ws_dcf["C45"].value)
    ev = float(ws_dcf["C46"].value)
    debt = -float(ws_dcf["C13"].value)
    cash = float(ws_dcf["C16"].value)
    eq = float(ws_dcf["C51"].value)

    wf_labels = ["PV of 5Y\nUFCFs", "PV of\nTerm. Value", "Implied\nEV", "Less: Gross\nDebt & NCI", "Plus:\nCash", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev, debt - 0.2, cash, eq]
    wf_bots = [0, pv_ufcf, 0, ev + debt - 0.2, ev + debt - 0.2, 0]
    wf_heights = [pv_ufcf, pv_tv, ev, abs(debt) + 0.2, cash, eq]
    wf_cols = [LTBLUE, BLUE, NAVY, RED, GREEN, "#104E8B"]

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    xw = np.arange(len(wf_labels))
    for i in range(len(wf_labels)):
        ax.bar(xw[i], wf_heights[i], bottom=wf_bots[i], width=0.55, color=wf_cols[i], edgecolor="white", lw=0.8)
        top_y = wf_bots[i] + wf_heights[i]
        lbl_v = f"${wf_vals[i]:,.0f}M" if wf_vals[i] >= 0 else f"-${abs(wf_vals[i]):,.0f}M"
        ax.text(xw[i], top_y + 320, lbl_v, ha="center", fontsize=8.8, fontweight="bold")
    ax.text(5, eq * 0.50, "$79.95 / sh\n(+28.4%)", ha="center", va="center", color="white", fontsize=9.5, fontweight="bold")
    ax.set_xticks(xw); ax.set_xticklabels(wf_labels, fontsize=9.0)
    ax.set_ylabel("Value ($ Millions)", fontweight="bold")
    ax.set_ylim(0, ev * 1.16)
    ax.set_title("Figure 20 - DCF Perpetuity Enterprise-to-Equity Value Bridge ($M, EOY Discounting)", fontsize=12.0, fontweight="bold", pad=12)
    fn = "chart_29_dcf_value_bridge_waterfall.png"
    finalize(fig, ax, fn, "COO Financial Model DCF tab (Q3 FY26 BS cash/debt, 191.68M TSM diluted shares).")
    log_chart(fn, "Figure 20 - DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation", "DCF Tab")

    # ── CHART 31: Peer Multiples Comparison (EV/EBITDA & Forward P/E) ────────
    all_tks = p_tickers + ["COO (FY27E)"]
    all_eve = p_eve + [coo_eve_27]
    p_fpe = [float(ws_comp.cell(r, 14).value) for r in range(6, 15)]
    all_fpe = p_fpe + [float(ws_comp.cell(23, 14).value)]
    med_eve = float(ws_comp["M18"].value)
    med_fpe = float(ws_comp["N18"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.8))
    ord1 = np.argsort(all_eve)[::-1]
    t1 = [all_tks[i] for i in ord1]; v1 = [all_eve[i] for i in ord1]
    c1 = [RED if "COO" in t else (NAVY if t in ("ALC", "BLCO") else LTBLUE) for t in t1]
    ax1.barh(t1[::-1], v1[::-1], color=c1[::-1], height=0.62)
    ax1.axvline(med_eve, color="#333333", ls="--", lw=1.3, label=f"Peer Median: {med_eve:.1f}x")
    for idx_i, val_i in enumerate(v1[::-1]):
        ax1.text(val_i + 0.3, idx_i, f"{val_i:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax1.set_xlim(0, 22.5); ax1.set_xlabel("EV / EBITDA (x)", fontweight="bold")
    ax1.set_title("EV / EBITDA (Peers LTM vs. COO FY27E)", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)

    ord2 = np.argsort(all_fpe)[::-1]
    t2 = [all_tks[i] for i in ord2]; v2 = [all_fpe[i] for i in ord2]
    c2 = [RED if "COO" in t else (NAVY if t in ("ALC", "BLCO") else LTBLUE) for t in t2]
    ax2.barh(t2[::-1], v2[::-1], color=c2[::-1], height=0.62)
    ax2.axvline(med_fpe, color="#333333", ls="--", lw=1.3, label=f"Peer Median: {med_fpe:.1f}x")
    for idx_i, val_i in enumerate(v2[::-1]):
        ax2.text(val_i + 0.3, idx_i, f"{val_i:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax2.set_xlim(0, 24.5); ax2.set_xlabel("Forward P/E (x)", fontweight="bold")
    ax2.set_title("Forward P/E (Peers NTM vs. COO FY27E)", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    fig.suptitle("Figure 21 - Ophthalmic & MedTech Peer Multiples: COO Trades at Bottom of Peer Range", fontsize=11.8, fontweight="bold", y=1.02)
    fn = "chart_31_peer_multiples_comparison.png"
    finalize(fig, [ax1, ax2], fn, "Yahoo Finance market data (2026-11-27), Comparable Companies tab (HOLX excluded — delisted).")
    log_chart(fn, "Figure 21 - Peer Trading Multiples Comparison (EV/EBITDA & Forward P/E)", "Valuation", "Comparable Companies Tab")

    # ── CHART 32 ⭐: Valuation Football Field ────────────────────────────────
    methods = [
        "DCF Perpetuity (50% Wt.)\n[WACC 7.8–8.8%, g 2.5–3.0%]",
        "DCF Exit Multiple (25% Wt.)\n[12.0x–14.0x FY30E EBITDA]",
        "MedTech Comps (25% Wt.)\n[25th–75th Pct FY27E EBITDA]",
        "SOTP: CVI + CSI (0% Cross-Chk)\n[CVI 14–17x, CSI 9.5–11.5x]",
        "Forward P/E Comps (0% Cross-Chk)\n[25th–75th Pct FY27E NG EPS]",
        "52-Week Trading Range\n[Nov 2025 – Nov 2026]",
    ]
    lows  = [float(ws_val["B6"].value), float(ws_val["B7"].value), float(ws_val["B8"].value),
             float(ws_val["B9"].value), float(ws_val["B10"].value), 51.01]
    bases = [float(ws_val["C6"].value), float(ws_val["C7"].value), float(ws_val["C8"].value),
             float(ws_val["C9"].value), float(ws_val["C10"].value), 62.28]
    highs = [float(ws_val["D6"].value), float(ws_val["D7"].value), float(ws_val["D8"].value),
             float(ws_val["D9"].value), float(ws_val["D10"].value), 89.83]

    fig, ax = plt.subplots(figsize=(9.2, 5.6))
    yf_pos = np.arange(len(methods))[::-1]
    ff_cols = [NAVY, BLUE, GREEN, ORANGE, LTBLUE, GREY]
    for idx_m, yp in enumerate(yf_pos):
        lo, ba, hi = lows[idx_m], bases[idx_m], highs[idx_m]
        ax.barh(yp, hi - lo, left=lo, height=0.52, color=ff_cols[idx_m], alpha=0.84)
        ax.plot(ba, yp, marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=4)
        ax.text(lo - 1.2, yp, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 1.2, yp, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(62.28, color=RED, ls="--", lw=1.9, label="Current Price (11/27/26): $62.28")
    ax.axvline(83.00, color="#000000", ls="-", lw=2.0, label="12M Blended Target: $83.00 (+33.3%)")
    ax.set_xlim(40, 118)
    ax.set_yticks(yf_pos); ax.set_yticklabels(methods, fontsize=9.0, fontweight="bold")
    ax.set_xlabel("Implied Share Price (USD/share)", fontweight="bold")
    ax.set_title("Figure 22 - Valuation Football Field: Multi-Methodology Convergence Around $83 Target", fontsize=12.0, fontweight="bold", pad=28)
    ax.grid(axis="x", alpha=0.35, ls="--")
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.005), ncol=2, frameon=True, facecolor="white", fontsize=8.8)
    fn = "chart_32_valuation_football_field.png"
    finalize(fig, ax, fn, "COO Financial Model Valuation Summary tab; Yahoo Finance 52-week range as of 2026-11-27.")
    log_chart(fn, "Figure 22 - Valuation Football Field", "Valuation (Priority ⭐)", "Valuation Summary Tab")

    # ── Write chart_index.txt ────────────────────────────────────────────────
    lines = [
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Generated Charts: {len(index_entries)}",
        "=" * 95,
        "",
        "GENERATED CHARTS:",
    ]
    for i, (fn, title, sec, src) in enumerate(index_entries, 1):
        sz_kb = (OUT_DIR / fn).stat().st_size / 1024.0
        lines.append(f"{i:02d}. {fn:46s} | {sz_kb:6.1f} KB | {sec:24s} | {title} [Src: {src}]")

    lines += [
        "",
        "=" * 95,
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- chart_09 (Customer Concentration / Top 10 Customers): Not disaggregated in FY25 10-K (no single customer >10% of revenue).",
        "- chart_19 / chart_20 (SaaS Cohort Retention / Unit Economics ARR): Not applicable to medical device consumables business model.",
        "- chart_27 (Detailed Debt Maturity Waterfall by Year): Debt consists primarily of 2024 Revolver ($966.7M due May 2029) & Term Loans ($550M due Dec 2026, $950M due Feb 2031); covered in narrative & Balance Sheet credit chart (chart_26).",
        "- chart_34 / chart_35 (Historical Consensus Multiple Bands / Street Target Distribution): Paid consensus history feed unavailable; disclosed rather than estimated.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(index_entries)} 300-DPI PNG charts and chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
