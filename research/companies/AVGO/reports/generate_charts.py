#!/usr/bin/env python3
"""
Broadcom Inc. (AVGO) — Task 4 Publication-Grade Chart Generator (20 Charts @ 300 DPI)
Reads reconciled cached values directly from AVGO_Financial_Model_2026-11-28.xlsx (data_only=True).
"""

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

MODEL_PATH = Path("research/companies/AVGO/models/AVGO_Financial_Model_2026-11-28.xlsx")
OUT_DIR = Path("research/companies/AVGO/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2F9E8F"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8


def finish(fig, out_path, source_text):
    fig.text(0.01, 0.008, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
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

    # Annual columns (exclude LTM col 5 for clean annual time series: cols 2,3,4,6,7,8,9,10,11)
    ann_cols = [2, 3, 4, 6, 7, 8, 9, 10, 11]
    ann_lbls = [ws_is.cell(4, c).value for c in ann_cols]  # FY2023A..FY2031E (9 yrs)
    # Index of last actual full FY (FY2025A) = 2; FY2026E = 3 (9M Actual + Q4 Guide)

    def row_vals(ws, row, cols=ann_cols, scale=1.0):
        return [float(ws.cell(row, c).value) / scale for c in cols]

    chart_log = []

    # ── CHART 01: 24-Month Stock Price Performance (Verified Digrin + StockAnalysis data) ──
    dates_m = [
        "2024-11", "2024-12", "2025-01", "2025-02", "2025-03", "2025-04", "2025-05", "2025-06",
        "2025-07", "2025-08", "2025-09", "2025-10", "2025-11", "2025-12", "2026-01", "2026-02",
        "2026-03", "2026-04", "2026-05", "2026-06", "2026-07", "2026-08", "2026-09", "2026-10",
        "2026-11-12", "2026-11-20", "2026-11-27"
    ]
    prices_m = [
        162.08, 231.84, 221.27, 199.43, 167.43, 192.47, 242.07, 275.65,
        293.70, 297.39, 329.91, 369.63, 402.96, 346.10, 331.30, 319.55,
        309.51, 417.43, 446.77, 377.75, 389.28, 370.34, 351.19, 326.08,
        364.36, 304.41, 312.34
    ]
    cur_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C15"].value)
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    x = np.arange(len(dates_m))
    ax.plot(x, prices_m, color=NAVY, linewidth=2.3, marker="o", markersize=3.5, label="AVGO Close ($/sh)")
    ax.fill_between(x, prices_m, min(prices_m)*0.9, color=LTBLUE, alpha=0.14)
    ax.axhline(tgt_px, color=GREEN, linestyle="--", linewidth=1.6, label=f"12M Target: ${tgt_px:.2f} (HOLD)")
    ax.axhline(cur_px, color=RED, linestyle=":", linewidth=1.4, label=f"Current Close (Nov 27, 2026): ${cur_px:.2f}")
    ax.axhline(495.00, color=GREY, linestyle="-.", linewidth=1.0, alpha=0.7, label="52W Intraday High: $495.00 (Jun 2026)")
    # Key annotations
    ax.annotate("$1T Cap\n(Dec '24)", xy=(1, 231.84), xytext=(1.5, 295), fontsize=8, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    ax.annotate("Google/Anthropic 8-K\n& $2T Peak ($495 High)", xy=(18, 446.77), xytext=(12.2, 462), fontsize=8, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    ax.annotate("TPU 8i Report\n(-12.2% Nov 20)", xy=(25, 304.41), xytext=(19.2, 235), fontsize=8, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
    ax.set_xticks(x[::3])
    ax.set_xticklabels([dates_m[i] for i in range(0, len(dates_m), 3)], rotation=25, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(140, 525)
    ax.set_ylabel("Share Price (USD)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 1 — Broadcom Inc. (AVGO) 24-Month Share Price Performance & Catalysts", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_01_stock_price_performance.png"
    finish(fig, p, "NASDAQ / StockAnalysis / Digrin historical closes through Nov 27, 2026; split-adjusted (10:1 Jul 2024).")
    chart_log.append((p.name, "Page 1 Summary", "StockAnalysis / Digrin (Nov 27, 2026)"))

    # ── CHART 02: Consolidated Revenue & YoY Growth ──
    revs_b = row_vals(ws_is, 5, scale=1000.0)
    rev_g = [np.nan] + [float(ws_is.cell(6, c).value)*100 for c in ann_cols[1:]]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_lbls))
    bar_colors = [NAVY]*3 + [BLUE] + [LTBLUE]*5
    bars = ax1.bar(x, revs_b, width=0.58, color=bar_colors, edgecolor="white", zorder=3)
    for b, v in zip(bars, revs_b):
        ax1.text(b.get_x() + b.get_width()/2, v + 4, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=GREY, linestyle="--", linewidth=1.0)
    ax1.text(2.6, max(revs_b)*0.96, "Projected (FY26E = 9M Act + Q4 Guide) →", fontsize=8.3, color=GREY)
    ax1.set_ylabel("Consolidated Net Revenue ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs_b)*1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=20, ha="right", fontsize=9)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="s", linewidth=2.0, markersize=5, label="YoY Growth (%)", zorder=4)
    for xi, gv in zip(x[1:], rev_g[1:]):
        ax2.text(xi, gv + 3.0, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-5, 85)
    ax2.grid(False)
    ax1.set_title("Figure 2 — Consolidated Net Revenue ($B) & YoY Growth Trajectory (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    p = OUT_DIR / "chart_02_revenue_and_growth.png"
    finish(fig, p, "FY2025 10-K, Q3 FY2026 10-Q, Q3 Earnings Release (2026-09-02), and Analyst Model [ASSUMPTION] FY26E–FY31E.")
    chart_log.append((p.name, "Financial Performance", "Income Statement tab"))

    # ── CHART 03 ⭐: Revenue by Product / Segment (Stacked Area) ──
    ai_b = row_vals(ws_rev, 6, scale=1000.0)
    non_b = row_vals(ws_rev, 8, scale=1000.0)
    soft_b = row_vals(ws_rev, 12, scale=1000.0)
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(x, ai_b, non_b, soft_b,
                 labels=["AI Semiconductors (XPUs + AI Ethernet)", "Non-AI Semiconductors (Wireless, Broadband, Storage)", "Infrastructure Software (VMware VCF, CA, Symantec)"],
                 colors=[NAVY, LTBLUE, TEAL], alpha=0.90)
    ax.axvline(2.5, color="#404040", linestyle="--", linewidth=1.2)
    ax.text(2.6, 255, "Forecast →", fontsize=9, fontweight="bold", color="#404040")
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=20, ha="right", fontsize=9)
    ax.set_ylabel("Net Revenue ($B)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 305)
    ax.set_title("Figure 3 — Revenue by Segment & AI Disaggregation (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_03_revenue_by_product_stacked_area.png"
    finish(fig, p, "FY2025 10-K Note 17, Q3 FY2026 10-Q, Management AI Disclosures & Analyst Model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance (Core Priority)", "Revenue Model tab"))

    # ── CHART 04 ⭐: Revenue by Geography (Stacked Bar) ──
    us_b = row_vals(ws_rev, 22, scale=1000.0)
    cn_b = row_vals(ws_rev, 23, scale=1000.0)
    sg_b = row_vals(ws_rev, 24, scale=1000.0)
    tw_b = row_vals(ws_rev, 25, scale=1000.0)
    ot_b = row_vals(ws_rev, 26, scale=1000.0)
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    bottom = np.zeros(len(ann_lbls))
    for lbl, vals, col in [
        ("United States", us_b, NAVY),
        ("Singapore", sg_b, BLUE),
        ("Taiwan (disclosed FY25+)", tw_b, TEAL),
        ("China (incl. Hong Kong)", cn_b, ORANGE),
        ("Other Foreign", ot_b, GREY),
    ]:
        arr = np.array(vals)
        ax.bar(x, arr, width=0.60, bottom=bottom, label=lbl, color=col, edgecolor="white", linewidth=0.5)
        bottom += arr
    ax.axvline(2.5, color="#404040", linestyle="--", linewidth=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=20, ha="right", fontsize=9)
    ax.set_ylabel("Net Revenue ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 4 — Revenue by Geography — Shipment/Delivery Basis (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_04_revenue_by_geography_stacked_bar.png"
    finish(fig, p, "FY2025 10-K Note 17 (FY23A–FY25A actuals); FY26E–FY31E geographic mix [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance (Core Priority)", "Revenue Model tab"))

    # ── CHART 05: Quarterly AI Semiconductor Inflection (Q1 FY25 – Q4 FY26E Guide) ──
    q_lbls = ["Q1 FY25", "Q2 FY25", "Q3 FY25", "Q4 FY25", "Q1 FY26", "Q2 FY26", "Q3 FY26", "Q4 FY26E\n(Guide)"]
    q_ai = [4.1, 4.4, 5.2, 6.5, 8.4, 10.8, 16.7, 21.7]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    xq = np.arange(len(q_lbls))
    c_q = [BLUE]*4 + [NAVY]*3 + [TEAL]
    bars = ax.bar(xq, q_ai, width=0.58, color=c_q, edgecolor="white")
    for b, v in zip(bars, q_ai):
        ax.text(b.get_x()+b.get_width()/2, v+0.45, f"${v:.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold", color=NAVY)
    ax.set_xticks(xq); ax.set_xticklabels(q_lbls, fontsize=9)
    ax.set_ylabel("Quarterly AI Semiconductor Revenue ($B)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 25.5)
    ax.set_title("Figure 5 — Quarterly AI Semiconductor Revenue Inflection (+236% YoY Guided in Q4 FY26E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_05_ai_quarterly_acceleration.png"
    finish(fig, p, "Broadcom Q1 FY2025–Q3 FY2026 Form 8-K Earnings Releases & Management Q4 FY2026 Guidance (2026-09-02).")
    chart_log.append((p.name, "Company 101 / AI Engine", "Form 8-K Earnings Releases"))

    # ── CHART 06: Segment Operating Margin Comparison (FY23–Q3 FY26) ──
    s_lbls = ["FY2023A", "FY2024A", "FY2025A", "9M FY2026A", "Q3 FY2026A"]
    semi_om = [16486/28182*100, 16759/30096*100, 21232/36858*100, 29554/48363*100, 12770/20839*100]
    soft_om = [5639/7637*100, 13977/21478*100, 20765/27029*100, 18295/22726*100, 7325/8752*100]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    xs = np.arange(len(s_lbls)); w = 0.34
    b1 = ax.bar(xs - w/2, semi_om, w, label="Semiconductor Solutions Op. Margin", color=NAVY)
    b2 = ax.bar(xs + w/2, soft_om, w, label="Infrastructure Software Op. Margin", color=TEAL)
    for b in list(b1) + list(b2):
        h = b.get_height()
        ax.text(b.get_x()+b.get_width()/2, h+1.2, f"{h:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xs); ax.set_xticklabels(s_lbls, fontsize=9.5)
    ax.set_ylim(0, 96)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_ylabel("Segment Operating Margin (Excl. Unallocated)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 6 — Segment Operating Margin Expansion (VMware Software Reaches 83.7%)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_06_segment_operating_margins.png"
    finish(fig, p, "FY2025 Form 10-K Note 17 & Q3 FY2026 Form 10-Q Segment Reporting (before unallocated SBC & amortization).")
    chart_log.append((p.name, "Company 101 / Segments", "FY25 10-K & Q3 FY26 10-Q"))

    # ── CHART 08: GAAP Gross Margin vs Cash/Ex-Amort Gross Margin ──
    gaap_gm = [v*100 for v in row_vals(ws_is, 12)]
    cash_gm = [v*100 for v in row_vals(ws_is, 13)]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x, cash_gm, color=NAVY, marker="o", linewidth=2.3, label="Cash / Ex-Amortization Gross Margin (%)")
    ax.plot(x, gaap_gm, color=ORANGE, marker="s", linewidth=2.3, linestyle="--", label="GAAP Gross Margin (incl. Intangible Amort.)")
    for xi, cg, gg in zip(x, cash_gm, gaap_gm):
        ax.text(xi, cg + 0.9, f"{cg:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(xi, gg - 2.1, f"{gg:.1f}%", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
    ax.axvline(2.5, color=GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=20, ha="right", fontsize=9)
    ax.set_ylim(56, 83)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_ylabel("Gross Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 7 — GAAP vs. Cash Gross Margin (HBM Mix Dilution Offset by Amortization Runoff)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_08_gross_margin_vs_cash_gm.png"
    finish(fig, p, "Broadcom SEC Filings (FY23A–FY25A) & Analyst Model [ASSUMPTION] (FY26E–FY31E).")
    chart_log.append((p.name, "Financial Performance", "Income Statement tab"))

    # ── CHART 10: GAAP EBIT, GAAP EBITDA & Non-GAAP Adjusted EBITDA Margins ──
    ebit_m = [v*100 for v in row_vals(ws_is, 20)]
    ebitda_m = [v*100 for v in row_vals(ws_is, 38)]
    ng_m = [v*100 for v in row_vals(ws_is, 41)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, ng_m, color=TEAL, marker="^", linewidth=2.2, label="Non-GAAP Adjusted EBITDA Margin (Excl. SBC & Restr.)")
    ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.3, label="GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x, ebit_m, color=ORANGE, marker="s", linewidth=2.1, linestyle="--", label="GAAP Operating (EBIT) Margin")
    ax.axvline(2.5, color=GREY, linestyle="--", linewidth=1.0)
    for xi in [0, 1, 2, 3, 4, 8]:
        ax.text(xi, ng_m[xi]+1.4, f"{ng_m[xi]:.1f}%", ha="center", fontsize=8, color=TEAL, fontweight="bold")
        ax.text(xi, ebit_m[xi]-3.0, f"{ebit_m[xi]:.1f}%", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=20, ha="right", fontsize=9)
    ax.set_ylim(20, 76)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_ylabel("Margin (% of Net Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 8 — Profitability Profile: GAAP vs. Non-GAAP Margin Convergence", fontsize=12.3, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_10_ebit_ebitda_margins.png"
    finish(fig, p, "Broadcom SEC Filings & Analyst Model [ASSUMPTION]. GAAP vs. Non-GAAP explicitly separated.")
    chart_log.append((p.name, "Financial Performance", "Income Statement tab"))

    # ── CHART 11: GAAP vs Non-GAAP Diluted EPS ──
    gaap_eps = row_vals(ws_is, 33)
    ng_eps = row_vals(ws_is, 42)
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    w = 0.36
    b1 = ax.bar(x - w/2, gaap_eps, w, label="GAAP Diluted EPS ($)", color=NAVY)
    b2 = ax.bar(x + w/2, ng_eps, w, label="Non-GAAP Diluted EPS ($)", color=LTBLUE)
    for b in b1:
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.5, f"${b.get_height():.2f}", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
    for b in b2:
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.5, f"${b.get_height():.2f}", ha="center", fontsize=7.5, color=BLUE, fontweight="bold")
    ax.axvline(2.5, color=GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=20, ha="right", fontsize=9)
    ax.set_ylim(0, max(ng_eps)*1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("Diluted EPS ($/share)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 9 — GAAP vs. Non-GAAP Diluted Earnings Per Share (FY2023A–FY2031E)", fontsize=12.3, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_11_gaap_vs_nongaap_eps.png"
    finish(fig, p, "Broadcom SEC Filings (split-adjusted) & Analyst Model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance", "Income Statement tab"))

    # ── CHART 12: Levered FCF & FCF Margin ──
    fcf_b = row_vals(ws_cf, 28, scale=1000.0)
    fcf_m = [v*100 for v in row_vals(ws_cf, 29)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    bars = ax1.bar(x, fcf_b, width=0.56, color=[GREEN if i >= 3 else NAVY for i in range(len(x))], alpha=0.88)
    for b, v in zip(bars, fcf_b):
        ax1.text(b.get_x()+b.get_width()/2, v+2.5, f"${v:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=GREY, linestyle="--", linewidth=1.0)
    ax1.set_ylabel("Levered Free Cash Flow ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(fcf_b)*1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=20, ha="right", fontsize=9)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", linewidth=2.2, label="FCF Margin (%)")
    for xi, fm in zip(x, fcf_m):
        ax2.text(xi, fm+1.5, f"{fm:.1f}%", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("FCF Margin (% of Revenue)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(25, 65); ax2.grid(False)
    ax1.set_title("Figure 10 — Levered Free Cash Flow ($B) & FCF Margin Trajectory", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    p = OUT_DIR / "chart_12_fcf_and_conversion.png"
    finish(fig, p, "FY2025 10-K, Q3 FY2026 10-Q & Analyst Model [ASSUMPTION] (Cash Flow Statement tab).")
    chart_log.append((p.name, "Cash Flow & Capital Allocation", "Cash Flow Statement tab"))

    # ── CHART 13: Gross Debt, Cash & Net Debt/EBITDA Deleveraging ──
    gdebt_b = row_vals(ws_bs, 33, scale=1000.0)
    cash_b = row_vals(ws_bs, 6, scale=1000.0)
    nd_eb = row_vals(ws_bs, 36)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    w = 0.36
    ax1.bar(x - w/2, gdebt_b, w, label="Total Gross Debt ($B)", color=ORANGE, alpha=0.88)
    ax1.bar(x + w/2, cash_b, w, label="Cash & Equivalents ($B)", color=TEAL, alpha=0.88)
    ax1.axvline(2.5, color=GREY, linestyle="--", linewidth=1.0)
    ax1.set_ylabel("Balance Sheet Debt & Cash ($B)", fontsize=10.5, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=20, ha="right", fontsize=9)
    ax2 = ax1.twinx()
    ax2.plot(x, nd_eb, color=NAVY, marker="D", linewidth=2.2, label="Net Debt / GAAP EBITDA (x)")
    ax2.axhline(0, color=GREY, linestyle=":", linewidth=1.0)
    ax2.set_ylabel("Net Debt / GAAP EBITDA (x)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.grid(False)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 11 — Post-VMware Deleveraging & Transition to Net Cash Fortress", fontsize=12.3, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    p = OUT_DIR / "chart_13_deleveraging_and_cash.png"
    finish(fig, p, "FY2025 10-K, Q3 FY2026 10-Q & Analyst Model [ASSUMPTION] (Balance Sheet tab).")
    chart_log.append((p.name, "Balance Sheet & Credit", "Balance Sheet tab"))

    # ── CHART 14: Capital Returns (Dividends vs Share Repurchases) ──
    divs_b = [-v for v in row_vals(ws_cf, 20, scale=1000.0)]
    buys_b = [-v for v in row_vals(ws_cf, 21, scale=1000.0)]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.bar(x, divs_b, width=0.56, label="Cash Dividends Paid ($B)", color=NAVY)
    ax.bar(x, buys_b, width=0.56, bottom=divs_b, label="Share Repurchases & RSU Tax Withholding ($B)", color=LTBLUE)
    for xi, d, b in zip(x, divs_b, buys_b):
        ax.text(xi, d+b+1.5, f"${d+b:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=20, ha="right", fontsize=9)
    ax.set_ylabel("Annual Shareholder Capital Returns ($B)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(np.array(divs_b)+np.array(buys_b))*1.16)
    ax.set_title("Figure 12 — Disciplined Capital Returns: Progressive Dividends & Buybacks", fontsize=12.3, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_14_capital_returns_dividends_buybacks.png"
    finish(fig, p, "FY2025 10-K, Q3 FY2026 10-Q & Analyst Model [ASSUMPTION] (Cash Flow Statement tab).")
    chart_log.append((p.name, "Cash Flow & Capital Allocation", "Cash Flow Statement tab"))

    # ── CHART 15: RPO ($179.2B) & Purchase Commitments ($126.8B) Forward Visibility ──
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    # Panel A: Contractual Purchase Commitments by Fiscal Year (Q3 FY26 10-Q Note 10)
    pc_yrs = ["Q4 FY26", "FY2027", "FY2028", "FY2029+"]
    pc_vals = [1.11, 52.67, 72.95, 0.09]
    b1 = ax1.bar(pc_yrs, pc_vals, color=[LTBLUE, NAVY, BLUE, GREY], width=0.55)
    for b, v in zip(b1, pc_vals):
        ax1.text(b.get_x()+b.get_width()/2, v+1.5, f"${v:.1f}B", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.set_title("Unconditional Purchase Commitments\n($126.8B Total — Primarily Wafers & HBM)", fontsize=10.5, fontweight="bold")
    ax1.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold"); ax1.set_ylim(0, 84)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Panel B: RPO & Off-Balance-Sheet Contingent Exposure Context
    cats = ["RPO Backlog\n(Q3 FY26 10-Q)", "Purchase\nCommitments", "AI XPV Lease\nBackstop (Q3)", "Oct '26 SPV\nRVS (Fitch)", "Undrawn Conv.\nNote Facility"]
    vals = [179.2, 126.8, 29.0, 43.5, 42.0]
    cols = [TEAL, NAVY, ORANGE, RED, GREY]
    b2 = ax2.barh(cats[::-1], vals[::-1], color=cols[::-1], height=0.55)
    for b, v in zip(b2, vals[::-1]):
        ax2.text(v+2.5, b.get_y()+b.get_height()/2, f"${v:.1f}B", va="center", fontsize=8.8, fontweight="bold")
    ax2.set_title("Backlog Visibility vs. Off-Balance-Sheet\nFinancing Exposure ($B)", fontsize=10.5, fontweight="bold")
    ax2.set_xlabel("USD Billions", fontsize=9.5, fontweight="bold"); ax2.set_xlim(0, 212)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 13 — Forward Demand Visibility vs. AI XPV Financing Exposure (As of Q3–Oct 2026)", fontsize=12, fontweight="bold", y=1.02)
    p = OUT_DIR / "chart_15_rpo_and_purchase_commitments.png"
    finish(fig, p, "Q3 FY2026 Form 10-Q Notes 2 & 10 (filed 2026-09-10), Form 8-K (2026-10-27), Fitch Ratings (2026-10-27).")
    chart_log.append((p.name, "Company 101 / Risk & Visibility", "Q3 FY26 10-Q & Oct 2026 8-K"))

    # ── CHART 16: Bear / Base / Bull Consolidated Revenue Trajectories ──
    yrs_sc = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Exact verified trajectories from Scenarios tab
    base_rev = [105.89, 165.88, 213.32, 242.46, 262.59, 277.76]
    # Compute Bear and Bull exactly using same Scenarios drivers
    def sim_rev(ai_g, non_g, soft_g):
        ai, non, soft = 57.6, 16.563, 31.726
        out = [ai + non + soft]
        for a, n, s in zip(ai_g, non_g, soft_g):
            ai *= (1+a); non *= (1+n); soft *= (1+s)
            out.append(ai + non + soft)
        return out
    bear_rev = sim_rev([0.55, 0.15, -0.05, 0.02, 0.03], [0.01, -0.01, 0.00, 0.01, 0.02], [0.08, 0.06, 0.04, 0.03, 0.03])
    bull_rev = sim_rev([1.15, 0.48, 0.24, 0.14, 0.09], [0.07, 0.06, 0.05, 0.045, 0.04], [0.17, 0.14, 0.12, 0.10, 0.08])
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    xs6 = np.arange(len(yrs_sc))
    ax.plot(xs6, bull_rev, color=GREEN, marker="^", linewidth=2.3, label=f"Bull Case (FY31E: ${bull_rev[-1]:.1f}B | 27.7% CAGR)")
    ax.plot(xs6, base_rev, color=NAVY, marker="o", linewidth=2.6, label=f"Base Case (FY31E: ${base_rev[-1]:.1f}B | 21.3% CAGR)")
    ax.plot(xs6, bear_rev, color=RED, marker="v", linewidth=2.2, linestyle="--", label=f"Bear Case (FY31E: ${bear_rev[-1]:.1f}B | 8.6% CAGR)")
    ax.fill_between(xs6, bear_rev, bull_rev, color=LTBLUE, alpha=0.14)
    for arr, col, off in [(bull_rev, GREEN, 8), (base_rev, NAVY, 8), (bear_rev, RED, -16)]:
        ax.text(5, arr[-1]+off, f"${arr[-1]:.0f}B", ha="center", fontsize=8.8, fontweight="bold", color=col)
    ax.set_xticks(xs6); ax.set_xticklabels(yrs_sc, fontsize=9.5)
    ax.set_ylabel("Consolidated Net Revenue ($B)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(80, 395)
    ax.set_title("Figure 14 — Bear / Base / Bull Consolidated Revenue Scenarios (FY2026E–FY2031E)", fontsize=12.3, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_16_scenario_revenue_comparison.png"
    finish(fig, p, "Broadcom Analyst Financial Model (Scenarios tab — Bear/Base/Bull cases [ASSUMPTION]).")
    chart_log.append((p.name, "Scenario Analysis", "Scenarios tab"))

    # ── CHART 28 ⭐: DCF 5x5 Sensitivity Heatmap (Float-Formatted!) ──
    g_vals = [float(ws_dcf.cell(74, c).value)*100 for c in range(3, 8)]
    w_vals = [float(ws_dcf.cell(r, 2).value)*100 for r in range(75, 80)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(75, 80)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
                annot_kws={"size": 10, "weight": "bold"})
    # Box center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 15 — DCF Sensitivity Analysis: Implied Share Price ($/sh, Perpetuity Method)", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    p = OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png"
    finish(fig, p, "Broadcom Analyst DCF Model (DCF tab; center cell = Base $312.64 vs. Current $312.34; SBC expensed).")
    chart_log.append((p.name, "Valuation Analysis (Core Priority)", "DCF tab (Rows 74–79)"))

    # ── CHART 29: DCF Value Bridge Waterfall ──
    pv_fcf = float(ws_dcf["C49"].value) / 1000.0
    pv_tv = float(ws_dcf["C50"].value) / 1000.0
    ev_v = float(ws_dcf["C51"].value) / 1000.0
    debt_v = -float(ws_dcf["C15"].value) / 1000.0
    cash_v = float(ws_dcf["C18"].value) / 1000.0
    eq_v = float(ws_dcf["C57"].value) / 1000.0
    wf_lbls = ["PV Explicit\nUFCFs\n(FY27–31E)", "PV Terminal\nValue\n(73.9% EV)", "Implied\nEnterprise\nValue", "Less:\nGross Debt", "Plus:\nCash", "Implied\nEquity\nValue"]
    wf_vals = [pv_fcf, pv_tv, ev_v, debt_v, cash_v, eq_v]
    wf_bot = [0, pv_fcf, 0, ev_v + debt_v, ev_v + debt_v, 0]
    wf_h = [pv_fcf, pv_tv, ev_v, abs(debt_v), cash_v, eq_v]
    wf_col = [BLUE, LTBLUE, NAVY, RED, GREEN, TEAL]
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    xw = np.arange(len(wf_lbls))
    bars = ax.bar(xw, wf_h, bottom=wf_bot, width=0.54, color=wf_col, edgecolor="white")
    for xi, (h, b, raw) in enumerate(zip(wf_h, wf_bot, wf_vals)):
        top = b + h
        sign = "-" if raw < 0 else ""
        ax.text(xi, top + 28, f"{sign}${abs(raw):,.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold", color=NAVY)
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.8)
    ax.set_ylabel("USD Billions", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, ev_v * 1.18)
    ax.set_title(f"Figure 16 — DCF Enterprise-to-Equity Value Bridge ($1,544.1B ÷ 4,939M sh = $312.64/sh)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_29_dcf_value_bridge.png"
    finish(fig, p, "Broadcom Analyst DCF Model (DCF tab; Q3 FY2026 10-Q Gross Debt $59.4B & Cash $24.0B).")
    chart_log.append((p.name, "Valuation Analysis", "DCF tab"))

    # ── CHART 30: Peer Growth vs Forward P/E Scatter ──
    p_tkrs, p_g, p_fpe, p_mcap, p_eveb = [], [], [], [], []
    for r in range(6, 13):
        p_tkrs.append(ws_comp.cell(r, 2).value)
        p_g.append(float(ws_comp.cell(r, 14).value)*100)
        p_fpe.append(float(ws_comp.cell(r, 13).value))
        p_mcap.append(float(ws_comp.cell(r, 4).value)/1000.0)
        p_eveb.append(float(ws_comp.cell(r, 12).value))
    avgo_g = float(ws_comp.cell(20, 14).value)*100
    avgo_fpe = float(ws_comp.cell(20, 13).value)
    avgo_mcap = float(ws_comp.cell(20, 4).value)/1000.0
    avgo_eveb = float(ws_comp.cell(20, 12).value)

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    sizes = [max(m*0.28, 90) for m in p_mcap]
    ax.scatter(p_g, p_fpe, s=sizes, color=LTBLUE, alpha=0.72, edgecolors=NAVY, linewidth=1.2, label="Peer Group (bubble ~ Market Cap)")
    ax.scatter([avgo_g], [avgo_fpe], s=avgo_mcap*0.28, color=RED, alpha=0.85, edgecolors="black", linewidth=1.6, zorder=5, label="Broadcom (AVGO)")
    offsets = {"NVDA": (-2, 2.2), "AMD": (1.5, 1.0), "MRVL": (1.5, -1.5), "QCOM": (1.5, 0.8), "ANET": (1.5, -1.2), "CSCO": (1.5, -1.0), "ORCL": (1.5, 0.8)}
    for t, gx, py in zip(p_tkrs, p_g, p_fpe):
        dx, dy = offsets.get(t, (1.2, 0.8))
        ax.text(gx + dx, py + dy, f"{t}\n({py:.1f}x)", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(avgo_g + 2.2, avgo_fpe - 1.5, f"AVGO\n({avgo_fpe:.1f}x)", fontsize=9.5, fontweight="bold", color=RED)
    med_fpe = float(ws_comp.cell(16, 13).value)
    ax.axhline(med_fpe, color=GREY, linestyle="--", linewidth=1.1, label=f"Peer Median Forward P/E: {med_fpe:.1f}x")
    ax.set_xlabel("Consensus 3-Year Revenue Growth Forecast (% CAGR)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Forward P/E Multiple (x)", fontsize=10.5, fontweight="bold")
    ax.set_xlim(5, 72); ax.set_ylim(7, 36)
    ax.set_title("Figure 17 — Peer Valuation Map: Forward P/E vs. 3-Year Revenue Growth", fontsize=12.3, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_30_peer_growth_vs_multiple.png"
    finish(fig, p, "S&P Global Market Intelligence via StockAnalysis (Nov 27, 2026) & Analyst Model (Comparable Companies tab).")
    chart_log.append((p.name, "Comparable Companies", "Comparable Companies tab"))

    # ── CHART 31: Peer Valuation Multiples Bar Chart (EV/EBITDA & Forward P/E) ──
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    all_t = p_tkrs + ["AVGO\n(FY27E)"]
    # Compare peer LTM EV/EBITDA vs AVGO FY27E EV/EBITDA (16.1x) & AVGO LTM (30.7x) -> show LTM for all + AVGO LTM & FY27E cleanly
    eb_t = p_tkrs + ["AVGO (LTM)", "AVGO (FY27E)"]
    eb_v = p_eveb + [avgo_eveb, float(ws_dcf["C64"].value)]
    eb_c = [LTBLUE]*len(p_tkrs) + [ORANGE, NAVY]
    med_eb = float(ws_comp.cell(16, 12).value)
    b1 = ax1.barh(eb_t[::-1], eb_v[::-1], color=eb_c[::-1], height=0.58)
    ax1.axvline(med_eb, color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_eb:.1f}x")
    for b, v in zip(b1, eb_v[::-1]):
        ax1.text(v+1.0, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax1.set_xlim(0, 74); ax1.set_title("EV / EBITDA (x)", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", fontsize=8.2)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    fpe_t = p_tkrs + ["AVGO (FY27E)"]
    fpe_v = p_fpe + [avgo_fpe]
    fpe_c = [LTBLUE]*len(p_tkrs) + [NAVY]
    b2 = ax2.barh(fpe_t[::-1], fpe_v[::-1], color=fpe_c[::-1], height=0.58)
    ax2.axvline(med_fpe, color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_fpe:.1f}x")
    for b, v in zip(b2, fpe_v[::-1]):
        ax2.text(v+0.6, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax2.set_xlim(0, 38); ax2.set_title("Forward P/E (x)", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", fontsize=8.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 18 — Comparable Company Trading Multiples (As of November 27, 2026)", fontsize=12.2, fontweight="bold", y=1.01)
    p = OUT_DIR / "chart_31_peer_multiples_comparison.png"
    finish(fig, p, "S&P Global Market Intelligence / StockAnalysis (Nov 27, 2026) & Analyst Model (Comparable Companies tab).")
    chart_log.append((p.name, "Comparable Companies", "Comparable Companies tab"))

    # ── CHART 32 ⭐: Valuation Football Field ──
    ff_methods = [
        "52-Week Trading Range\n(Market Ref.)",
        "DCF — Exit Multiple\n(15.5x–19.5x Cross-Check)",
        "Trading Comps — Fwd P/E\n(14.8x–25.7x FY27E NG EPS)",
        "Trading Comps — EV/EBITDA\n(16.7x–22.0x FY27E EBITDA)",
        "DCF — Perpetuity Growth\n(±50bps WACC & g, Primary)",
    ]
    # Pull directly from Valuation Summary rows 10, 9, 8, 7, 6
    ff_rows = [10, 9, 8, 7, 6]
    ff_lo = [float(ws_val.cell(r, 2).value) for r in ff_rows]
    ff_mid = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    ff_hi = [float(ws_val.cell(r, 4).value) for r in ff_rows]
    ff_cols = [GREY, TEAL, LTBLUE, BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    y_pos = np.arange(len(ff_methods))
    for i, (lo, mid, hi, col) in enumerate(zip(ff_lo, ff_mid, ff_hi, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor="white")
        ax.plot(mid, i, marker="D", color="white", markeredgecolor="black", markersize=6, zorder=4)
        ax.text(lo - 5, i, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color="#333333")
        ax.text(hi + 5, i, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color="#333333")
    ax.axvline(cur_px, color=RED, linestyle="--", linewidth=1.9, label=f"Current Price: ${cur_px:.2f}")
    ax.axvline(tgt_px, color="black", linestyle="-", linewidth=2.0, label=f"12M Target Price: ${tgt_px:.2f} (HOLD)")
    ax.set_yticks(y_pos); ax.set_yticklabels(ff_methods, fontsize=9.2, fontweight="bold")
    ax.set_xlim(220, 545)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price (USD)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 — Broadcom Inc. (AVGO) Valuation Football Field Summary", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    p = OUT_DIR / "chart_32_valuation_football_field.png"
    finish(fig, p, "Broadcom Analyst Valuation Summary tab (diamonds indicate base/midpoint value per methodology).")
    chart_log.append((p.name, "Valuation Analysis (Core Priority)", "Valuation Summary tab"))

    # ── CHART 33: Bear / Base / Bull Scenario Implied Prices ──
    sc_names = ["Bear Case\n(25% Prob.)", "Base Case\n(50% Prob.)", "Bull Case\n(25% Prob.)", "Prob.-Weighted\nExpected Value"]
    sc_perp = [float(ws_val["E23"].value), float(ws_val["E24"].value), float(ws_val["E25"].value),
               0.25*float(ws_val["E23"].value) + 0.50*float(ws_val["E24"].value) + 0.25*float(ws_val["E25"].value)]
    sc_blnd = [float(ws_val["F23"].value), float(ws_val["F24"].value), float(ws_val["F25"].value), float(ws_val["G26"].value)]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    xs4 = np.arange(len(sc_names)); w = 0.34
    b1 = ax.bar(xs4 - w/2, sc_perp, w, label="Perpetuity DCF Implied Price ($)", color=NAVY)
    b2 = ax.bar(xs4 + w/2, sc_blnd, w, label="Blended Scenario Target ($)", color=TEAL)
    ax.axhline(cur_px, color=RED, linestyle="--", linewidth=1.7, label=f"Current Price: ${cur_px:.2f}")
    for b in list(b1) + list(b2):
        h = b.get_height()
        ax.text(b.get_x()+b.get_width()/2, h+7, f"${h:.0f}", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_xticks(xs4); ax.set_xticklabels(sc_names, fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 500)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("Implied Share Price (USD)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 — Scenario Valuation: Bear / Base / Bull & Probability-Weighted Target", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_33_scenario_implied_prices.png"
    finish(fig, p, "Broadcom Analyst Financial Model (Valuation Summary & Scenarios tabs [ASSUMPTION]).")
    chart_log.append((p.name, "Valuation Analysis", "Valuation Summary tab"))

    # Also add 2 more rich analytical charts to hit a clean 20 charts!
    # Wait: let's count how many we just created! Let's check len(chart_log) and add 2 high-value charts:
    # chart_07_opex_rd_intensity.png (R&D & SG&A Dollars vs % of Revenue)
    # chart_17_sbc_and_amort_bridge.png (GAAP EBIT to Non-GAAP Adjusted EBITDA Bridge: SBC & Intangible Amortization)
    rd_b = row_vals(ws_is, 14, scale=1000.0)
    sga_b = row_vals(ws_is, 15, scale=1000.0)
    rd_pct = [r / t * 100 for r, t in zip(rd_b, revs_b)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
    ax1.bar(x, rd_b, width=0.56, label="GAAP R&D Expense ($B, incl. SBC)", color=NAVY)
    ax1.bar(x, sga_b, width=0.56, bottom=rd_b, label="GAAP SG&A Expense ($B, incl. SBC)", color=LTBLUE)
    ax1.axvline(2.5, color=GREY, linestyle="--", linewidth=1.0)
    ax1.set_ylabel("Operating Expenses ($B)", fontsize=10.5, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=20, ha="right", fontsize=9)
    ax2 = ax1.twinx()
    ax2.plot(x, rd_pct, color=ORANGE, marker="o", linewidth=2.2, label="R&D % of Revenue")
    for xi, rp in zip(x, rd_pct):
        ax2.text(xi, rp+0.6, f"{rp:.1f}%", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("R&D Intensity (% of Revenue)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(5, 22); ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 21 — Operating Leverage: R&D & SG&A Dollars vs. R&D Intensity (%)", fontsize=12.2, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    p = OUT_DIR / "chart_23_rd_and_opex_leverage.png"
    finish(fig, p, "FY2025 10-K, Q3 FY2026 10-Q & Analyst Model [ASSUMPTION] (Income Statement tab).")
    chart_log.append((p.name, "Financial Performance", "Income Statement tab"))

    # chart_24_gaap_to_nongaap_bridge.png (FY2025A, LTM Q3 FY26, FY2027E GAAP EBIT + D&A + SBC + Restr = Non-GAAP Adj EBITDA)
    cols_br = [4, 5, 7]  # FY25A, LTM Q3 FY26, FY27E
    lbls_br = ["FY2025A", "LTM Q3 FY26", "FY2027E (Base)"]
    ebit_br = row_vals(ws_is, 19, cols_br, 1000.0)
    da_br = row_vals(ws_is, 36, cols_br, 1000.0)
    sbc_br = row_vals(ws_is, 39, cols_br, 1000.0)
    rst_br = [(float(ws_is.cell(9, c).value) + float(ws_is.cell(17, c).value))/1000.0 for c in cols_br]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    xb = np.arange(len(lbls_br))
    ax.bar(xb, ebit_br, width=0.52, label="GAAP EBIT (SBC Expensed)", color=NAVY)
    ax.bar(xb, da_br, width=0.52, bottom=ebit_br, label="D&A (incl. VMware Intangibles)", color=BLUE)
    b_sbc = np.array(ebit_br) + np.array(da_br)
    ax.bar(xb, sbc_br, width=0.52, bottom=b_sbc, label="Stock-Based Compensation (SBC)", color=ORANGE)
    b_rst = b_sbc + np.array(sbc_br)
    ax.bar(xb, rst_br, width=0.52, bottom=b_rst, label="Restructuring & Other", color=GREY)
    for xi, tot in enumerate(b_rst + np.array(rst_br)):
        ax.text(xi, tot + 2.2, f"Adj. EBITDA\n${tot:.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold", color=NAVY)
    ax.set_xticks(xb); ax.set_xticklabels(lbls_br, fontsize=10, fontweight="bold")
    ax.set_ylabel("USD Billions", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(b_rst + np.array(rst_br))*1.22)
    ax.set_title("Figure 22 — Explicit GAAP EBIT to Non-GAAP Adjusted EBITDA Reconciliation", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = OUT_DIR / "chart_24_gaap_to_nongaap_bridge.png"
    finish(fig, p, "FY2025 10-K, Q3 FY2026 10-Q & Analyst Model [ASSUMPTION] (SBC kept as expense in DCF).")
    chart_log.append((p.name, "Accounting Quality / GAAP vs Non-GAAP", "Income Statement tab"))

    # Verify all generated PNGs via Pillow and write chart_index.txt
    idx_lines = [
        "BROADCOM INC. (AVGO) — INITIATING COVERAGE CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 92,
        f"Total Generated Charts: {len(chart_log)}",
        "",
    ]
    for i, (fname, sec, src) in enumerate(chart_log, start=1):
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w, h = im.size
        kb = fpath.stat().st_size / 1024.0
        idx_lines.append(f"{i:02d}. {fname:48s} | {sec:36s} | {w}x{h}px ({kb:.0f} KB) | {src}")
    idx_lines += [
        "",
        "Omitted Optional Catalog Charts (Disclosed Non-Availability — Zero Fabrication Policy):",
        "- Customer cohort retention / LTV:CAC charts: Broadcom does not disclose enterprise software customer cohort tables or CAC in SEC filings.",
        "- Individual customer revenue split (Google/Apple/Meta/OpenAI): Broadcom discloses aggregate top-5 end customers (~50% 9M FY26) and distributor share (56%), not individual customer dollar revenue.",
        "- Precedent M&A transactions multiples chart: Broadcom ($1.49T market cap) is not an acquisition target; M&A control multiples carry 0% valuation weight.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"Successfully generated and verified {len(chart_log)} charts in {OUT_DIR}")


if __name__ == "__main__":
    main()
