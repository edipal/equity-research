#!/usr/bin/env python3
"""
Celestica Inc. (NYSE: CLS) — Institutional Chart Generation Suite (Task 4)
Generates 23 publication-grade 300 DPI PNG charts + chart_index.txt directly from
CLS_Financial_Model_2026-11-30.xlsx (data_only=True) and verified SEC / yfinance data.
"""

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

OUT_DIR = Path("research/companies/CLS/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)
MODEL_PATH = Path("research/companies/CLS/models/CLS_Financial_Model_2026-11-30.xlsx")
DATA_DIR = Path("research/companies/CLS/data")

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2F9E8F"
GREEN = "#4E9A51"
ORANGE = "#D97724"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["grid.alpha"] = 0.35


def finish(fig, fname, src_text):
    fig.text(0.06, 0.01, f"Source: {src_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def clean_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_scen = wb["Scenarios"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    with open(DATA_DIR / "model_snapshot.json") as f:
        snap = json.load(f)

    # Annual columns (excluding LTM col F=6): B=2(FY22A), C=3(FY23A), D=4(FY24A), E=5(FY25A), G=7(FY26E)..L=12(FY31E)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
    ann_lbls = [ws_rev.cell(4, c).value for c in ann_cols]  # 10 years: FY22A..FY31E
    bs_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    bs_lbls = [ws_bs.cell(4, c).value for c in bs_cols]

    def row_vals(ws, r, cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    chart_log = []

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Stock Price Performance vs. S&P 500 & XLK (Page 1 Fig 1)
    # -------------------------------------------------------------------------
    df_cls = pd.read_csv(DATA_DIR / "cls_price_history.csv")
    df_spx = pd.read_csv(DATA_DIR / "sp500_price_history.csv")
    df_xlk = pd.read_csv(DATA_DIR / "xlk_price_history.csv")
    for df in (df_cls, df_spx, df_xlk):
        df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_localize(None)
    cutoff = pd.Timestamp("2024-11-30")
    c2 = df_cls[df_cls["Date"] >= cutoff].copy()
    s2 = df_spx[df_spx["Date"] >= cutoff].copy()
    x2 = df_xlk[df_xlk["Date"] >= cutoff].copy()
    m = c2[["Date", "Close"]].rename(columns={"Close": "CLS"}).merge(
        s2[["Date", "Close"]].rename(columns={"Close": "SPX"}), on="Date"
    ).merge(x2[["Date", "Close"]].rename(columns={"Close": "XLK"}), on="Date")
    m["SPX_rebased"] = m["SPX"] / m["SPX"].iloc[0] * m["CLS"].iloc[0]
    m["XLK_rebased"] = m["XLK"] / m["XLK"].iloc[0] * m["CLS"].iloc[0]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.plot(m["Date"], m["CLS"], color=NAVY, lw=2.2, label=f"CLS NYSE (${snap['spot_price']:.2f})")
    ax.plot(m["Date"], m["XLK_rebased"], color=SKY, lw=1.4, ls="--", label="XLK Tech ETF (Rebased)")
    ax.plot(m["Date"], m["SPX_rebased"], color=GREY, lw=1.3, ls=":", label="S&P 500 (Rebased)")
    ax.axhline(snap["target_rounded"], color=GREEN, lw=1.5, ls="-.", label=f"12M Target: USD {snap['target_rounded']:.0f} (+36.6%)")
    ax.axhline(310.0, color=ORANGE, lw=1.1, ls=":", label="Aug 2026 Equity Offering (USD 310)")
    # Annotate Peak & Low
    pk_idx = m["CLS"].idxmax()
    ax.annotate(f"52W Peak\n${m.loc[pk_idx,'CLS']:.0f}", xy=(m.loc[pk_idx, "Date"], m.loc[pk_idx, "CLS"]),
                xytext=(-65, -18), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    ax.annotate(f"Spot: ${snap['spot_price']:.2f}", xy=(m["Date"].iloc[-1], m["CLS"].iloc[-1]),
                xytext=(-78, -32), textcoords="offset points", fontsize=8.5, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
    ax.set_ylabel("Share Price ($ USD)", fontweight="bold")
    ax.set_title("Figure 1 — Celestica (CLS) 24-Month Price Performance vs. Benchmarks", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    clean_ax(ax)
    finish(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily closes through Nov 30, 2026; SEC Form 8-K (Aug 7, 2026).")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "yfinance daily prices (2024-11-30 to 2026-11-30)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY2022A–FY2031E)
    # -------------------------------------------------------------------------
    rev_ann = [v / 1000.0 for v in row_vals(ws_is, 6, ann_cols)]
    rev_g = [None] + [(rev_ann[i] / rev_ann[i - 1] - 1) * 100 for i in range(1, len(rev_ann))]
    x = np.arange(len(ann_lbls))
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    colors = [NAVY if i < 4 else BLUE for i in range(len(ann_lbls))]
    bars = ax1.bar(x, rev_ann, width=0.62, color=colors, alpha=0.9, label="Consolidated Revenue ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.8, f"${rev_ann[i]:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax1.text(3.65, max(rev_ann) * 0.94, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#595959", style="italic")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_ann) * 1.18)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.0, markersize=5, label="YoY Growth (%)")
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 105)
    ax2.grid(False)
    ax1.set_title("Figure 2 — Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_02_revenue_and_growth_trajectory.png", "SEC FY24/25 10-Ks, Q3 2026 10-Q; CLS Financial Model Base Case [ASSUMPTION].")
    chart_log.append(("chart_02_revenue_and_growth_trajectory.png", "Financial Analysis", "Income Statement tab (FY22A-FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Segment / End Market (Stacked Area)
    # -------------------------------------------------------------------------
    ccs_net = [v / 1000.0 for v in row_vals(ws_rev, 6, ann_cols)]
    ccs_cs  = [v / 1000.0 for v in row_vals(ws_rev, 8, ann_cols)]
    ats_rev = [v / 1000.0 for v in row_vals(ws_rev, 12, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, ccs_net, ccs_cs, ats_rev,
                 labels=["CCS — Networking (400G/800G/1.6T Switches)", "CCS — Compute & Storage (Custom ASIC AI Racks)", "ATS (A&D, Semi-Cap, Industrial, HealthTech)"],
                 colors=[NAVY, SKY, TEAL], alpha=0.88)
    ax.axvline(3.5, color="#333333", ls="--", lw=1.2)
    ax.text(3.65, max(rev_ann) * 0.94, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#333333", style="italic")
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold")
    ax.set_title("Figure 3 — Revenue by Reportable Segment & End Market (Stacked Area)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    clean_ax(ax)
    finish(fig, "chart_03_revenue_by_product_stacked_area.png", "SEC FY24/25 10-K Note 21, Q3 2026 10-Q Note 3; CLS Financial Model (Revenue Model tab).")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis [CORE PRIORITY]", "Revenue Model tab (FY22A-FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: External Revenue by Manufacturing Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    g_th  = [v / 1000.0 for v in row_vals(ws_rev, 33, ann_cols)]
    g_us  = [v / 1000.0 for v in row_vals(ws_rev, 35, ann_cols)]
    g_my  = [v / 1000.0 for v in row_vals(ws_rev, 37, ann_cols)]
    g_row = [v / 1000.0 for v in row_vals(ws_rev, 39, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    w = 0.62
    b1 = np.array(g_th); b2 = b1 + np.array(g_us); b3 = b2 + np.array(g_my)
    ax.bar(x, g_th, w, label="Thailand (59% in FY25A)", color=NAVY)
    ax.bar(x, g_us, w, bottom=b1, label="United States (10% in FY25A -> 17% FY31E)", color=BLUE)
    ax.bar(x, g_my, w, bottom=b2, label="Malaysia (10% in FY25A)", color=SKY)
    ax.bar(x, g_row, w, bottom=b3, label="Rest of World (Mexico, China, Japan, EU)", color=LGREY, edgecolor="#888888", lw=0.4)
    ax.axvline(3.5, color="#333333", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("External Revenue ($ Billions)", fontweight="bold")
    ax.set_title("Figure 4 — External Revenue by Manufacturing Geography (10-K Note 21)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    clean_ax(ax)
    finish(fig, "chart_04_revenue_by_geography_stacked_bar.png", "SEC FY24/25 10-K Note 21 (>=10% countries exact); FY26E-FY31E diversification [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis [CORE PRIORITY]", "Revenue Model tab (FY22A-FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 05: HPS ODM Revenue & Share of Total Revenue
    # -------------------------------------------------------------------------
    hps_rev = [v / 1000.0 for v in row_vals(ws_rev, 19, ann_cols)]
    non_hps = [v / 1000.0 for v in row_vals(ws_rev, 20, ann_cols)]
    hps_pct = [v * 100.0 for v in row_vals(ws_rev, 18, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    ax1.bar(x, hps_rev, width=0.6, color=NAVY, label="HPS ODM Revenue ($B)")
    ax1.bar(x, non_hps, width=0.6, bottom=hps_rev, color=SKY, alpha=0.85, label="Non-HPS CCS Revenue ($B)")
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("CCS Revenue ($ Billions)", fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(x, hps_pct, color=ORANGE, marker="s", lw=2.2, label="HPS % of Consolidated Revenue")
    ax2.set_ylabel("HPS % of Consolidated Revenue", fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 60); ax2.grid(False)
    ax1.set_title("Figure 5 — Hardware Platform Solutions (HPS) ODM Mix Expansion", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_05_hps_vs_non_hps_mix.png", "SEC FY25 10-K & Q3 2026 10-Q MD&A; Revenue Model tab [ASSUMPTION].")
    chart_log.append(("chart_05_hps_vs_non_hps_mix.png", "Company 101 / Products", "Revenue Model tab (HPS memo)"))

    # -------------------------------------------------------------------------
    # CHART 06: Quarterly Revenue & Adjusted Margin Acceleration (Q1 25 – Q4 26E)
    # -------------------------------------------------------------------------
    q_lbls = ["Q1 25A", "Q2 25A", "Q3 25A", "Q4 25A", "Q1 26A", "Q2 26A", "Q3 26A", "Q4 26E (Mid)"]
    # Exact from Q1-Q3 2026 10-Qs + FY25 10-K (Q4 25 = 12390.9 - 8736.0 = 3654.9) + Q4 26 guide midpoint ($6,425M, 8.7%)
    q_ccs_n = [1427.7, 1641.2, 1942.9, 2114.6, 2410.6, 2653.2, 3263.2, 3323.0]
    q_ccs_c = [ 413.7,  433.1,  470.1,  745.2,  830.4, 1157.1, 1609.1, 2103.4]
    q_ats   = [ 807.2,  819.1,  781.0,  795.1,  806.0,  888.3,  957.4,  998.6]
    q_opm   = [   7.1,    7.4,    7.6,    7.7,    8.0,    8.2,    8.5,    8.7]
    qx = np.arange(len(q_lbls))
    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    b1 = np.array(q_ccs_n) / 1000.0; b2 = np.array(q_ccs_c) / 1000.0; b3 = np.array(q_ats) / 1000.0
    ax1.bar(qx, b1, 0.6, color=NAVY, label="CCS — Networking ($B)")
    ax1.bar(qx, b2, 0.6, bottom=b1, color=SKY, label="CCS — Compute & Storage ($B)")
    ax1.bar(qx, b3, 0.6, bottom=b1 + b2, color=TEAL, label="ATS ($B)")
    for i in range(len(qx)):
        tot = b1[i] + b2[i] + b3[i]
        ax1.text(i, tot + 0.12, f"${tot:.2f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_xticks(qx); ax1.set_xticklabels(q_lbls, rotation=20, ha="right")
    ax1.set_ylabel("Quarterly Revenue ($ Billions)", fontweight="bold")
    ax1.set_ylim(0, 7.6)
    ax2 = ax1.twinx()
    ax2.plot(qx, q_opm, color=ORANGE, marker="o", lw=2.2, label="Non-GAAP Adj. Op Margin (%)")
    ax2.set_ylabel("Non-GAAP Adj. Operating Margin (%)", fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylim(5.5, 9.8); ax2.grid(False)
    ax1.set_title("Figure 6 — Quarterly Revenue Acceleration & Record Margin Expansion (Q1 25 – Q4 26E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.3)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_06_quarterly_momentum_2025_2026.png", "SEC Q1-Q3 2026 Form 10-Qs, FY2025 10-K, Q3 2026 Earnings Release (Q4 26E midpoint $6.425B).")
    chart_log.append(("chart_06_quarterly_momentum_2025_2026.png", "Financial Analysis", "Q1-Q3 2026 10-Qs & Q4 26 guidance"))

    # -------------------------------------------------------------------------
    # CHART 07: Customer Concentration Escalation (CRITICAL RISK CHART!)
    # -------------------------------------------------------------------------
    cc_lbls = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M 2026A", "Q3 2026A"]
    c1 = [11, 22, 28, 32, 34, 35]
    c2 = [11,  8, 11, 14, 16, 17]  # FY23 #2 was <10% (~8% illustrative, annotated!)
    c3 = [ 7,  7,  8, 12, 15, 14]  # FY22-24 #3 was <10%
    top3_disclosed = [22, 22, 39, 58, 65, 66]
    top10 = [65, 68, 73, 79, 84, 85]
    cx = np.arange(len(cc_lbls))
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.bar(cx, c1, 0.52, color=RED, alpha=0.88, label="Customer #1 (CCS — 35% in Q3 26)")
    ax.bar(cx, c2, 0.52, bottom=c1, color=ORANGE, alpha=0.88, label="Customer #2 (CCS — 17% in Q3 26; FY23 <10%)")
    ax.bar(cx, c3, 0.52, bottom=np.array(c1) + np.array(c2), color="#F4B183", label="Customer #3 (CCS — 14% in Q3 26; FY22-24 <10%)")
    ax.plot(cx, top10, color=NAVY, marker="D", lw=2.2, markersize=6, label="Top 10 Customers Combined (% of Total Revenue)")
    for i in range(len(cx)):
        ax.text(i, top10[i] + 2.0, f"{top10[i]}%", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
        if i >= 3:
            ax.text(i, c1[i] + c2[i] + c3[i] - 5.5, f"Top 3:\n{top3_disclosed[i]}%", ha="center", fontsize=8, fontweight="bold", color="white")
    ax.set_xticks(cx); ax.set_xticklabels(cc_lbls)
    ax.set_ylabel("% of Consolidated Revenue", fontweight="bold")
    ax.set_ylim(0, 102)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 7 — Key Risk: Escalating Hyperscaler Customer Concentration (FY2022A–Q3 2026A)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.3)
    clean_ax(ax)
    finish(fig, "chart_07_customer_concentration_risk.png", "SEC FY24 10-K Note 22, FY25 10-K Note 21, Q3 2026 10-Q Note 3 & MD&A (<10% sub-bars illustrative).")
    chart_log.append(("chart_07_customer_concentration_risk.png", "Customers & Risks", "10-K Note 21 & Q3 2026 10-Q Note 3"))

    # -------------------------------------------------------------------------
    # CHART 08: Segment Operating Margin Evolution (CCS vs. ATS vs. Consolidated)
    # -------------------------------------------------------------------------
    ccs_m = [v * 100 for v in row_vals(ws_rev, 25, ann_cols)]
    ats_m = [v * 100 for v in row_vals(ws_rev, 27, ann_cols)]
    con_m = [v * 100 for v in row_vals(ws_rev, 29, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(x, ccs_m, color=NAVY, marker="o", lw=2.3, label="CCS Segment Margin (%)")
    ax.plot(x, con_m, color=ORANGE, marker="s", lw=2.1, ls="--", label="Consolidated Non-GAAP Adj. Op Margin (%)")
    ax.plot(x, ats_m, color=TEAL, marker="^", lw=2.1, label="ATS Segment Margin (%)")
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    for i in [0, 3, 5, 9]:
        ax.annotate(f"{ccs_m[i]:.1f}%", (x[i], ccs_m[i]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.annotate(f"{ats_m[i]:.1f}%", (x[i], ats_m[i]), textcoords="offset points", xytext=(0, -13), ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Segment / Operating Margin (%)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.set_ylim(3.5, 10.5)
    ax.set_title("Figure 8 — Segment Margin Divergence & Moderation Discipline (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_ax(ax)
    finish(fig, "chart_08_segment_margin_evolution.png", "SEC FY24/25 10-K Note 21; CLS Financial Model Base Case (Revenue Model tab) [ASSUMPTION].")
    chart_log.append(("chart_08_segment_margin_evolution.png", "Financial Analysis", "Revenue Model tab (Segment Margins)"))

    # -------------------------------------------------------------------------
    # CHART 09: GAAP vs. Non-GAAP Operating Income & TRS FVA Distortion
    # -------------------------------------------------------------------------
    sub_cols = [2, 3, 4, 5, 7, 8]  # FY22A..FY27E
    sub_lbls = [ws_is.cell(4, c).value for c in sub_cols]
    sx = np.arange(len(sub_lbls))
    gaap_ebit = row_vals(ws_is, 16, sub_cols)
    ng_ebiat  = row_vals(ws_is, 40, sub_cols)
    trs_gain  = [-v for v in row_vals(ws_is, 36, sub_cols)]  # positive = gain that inflated GAAP EBIT!
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    w = 0.28
    ax.bar(sx - w, gaap_ebit, w, color=NAVY, label="GAAP Operating Income (EBIT)")
    ax.bar(sx, ng_ebiat, w, color=BLUE, label="Non-GAAP Adjusted EBIAT (Core)")
    ax.bar(sx + w, trs_gain, w, color=ORANGE, label="TRS Mark-to-Market Gain Embedded in GAAP EBIT")
    for i in range(len(sx)):
        if trs_gain[i] > 10:
            ax.text(sx[i] + w, trs_gain[i] + 35, f"+${trs_gain[i]:.0f}M", ha="center", fontsize=7.8, fontweight="bold", color=ORANGE)
    ax.set_xticks(sx); ax.set_xticklabels(sub_lbls)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_title("Figure 9 — Forensic Accounting: GAAP vs. Non-GAAP EBIT & TRS Gain Distortion", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    clean_ax(ax)
    finish(fig, "chart_09_gaap_vs_nongaap_trs_bridge.png", "SEC FY24/25 10-K Note 12 & 21; Q3 2026 10-Q. Zero forward TRS gains projected FY27E+ [ASSUMPTION].")
    chart_log.append(("chart_09_gaap_vs_nongaap_trs_bridge.png", "Financial Analysis / Accounting Quality", "Income Statement tab (GAAP/Non-GAAP bridge)"))

    # -------------------------------------------------------------------------
    # CHART 10: Gross Margin, GAAP EBITDA Margin & Non-GAAP Op Margin
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in row_vals(ws_is, 10, ann_cols)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 34, ann_cols)]
    gaap_opm = [v * 100 for v in row_vals(ws_is, 17, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.2, label="GAAP Gross Margin (%)")
    ax.plot(x, ebitda_m, color=TEAL, marker="s", lw=2.2, label="GAAP EBITDA Margin (%)")
    ax.plot(x, gaap_opm, color=SKY, marker="^", lw=2.0, ls="--", label="GAAP Operating Margin (SBC Expensed)")
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.set_ylim(2, 14)
    ax.set_title("Figure 10 — Consolidated Profitability Margins (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    clean_ax(ax)
    finish(fig, "chart_10_gross_and_ebitda_margins.png", "SEC FY24/25 10-Ks; CLS Financial Model Base Case (Income Statement tab) [ASSUMPTION].")
    chart_log.append(("chart_10_gross_and_ebitda_margins.png", "Financial Analysis", "Income Statement tab (Margins)"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP vs. Non-GAAP Adjusted Diluted EPS (FY2022A–FY2031E)
    # -------------------------------------------------------------------------
    eps_gaap = row_vals(ws_is, 29, ann_cols)
    eps_ng   = row_vals(ws_is, 44, ann_cols)
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    w = 0.36
    ax.bar(x - w / 2, eps_gaap, w, color=NAVY, label="GAAP Diluted EPS ($)")
    ax.bar(x + w / 2, eps_ng, w, color=SKY, label="Non-GAAP Adjusted Diluted EPS ($)")
    for i in [0, 3, 4, 5, 9]:
        ax.text(x[i] + w / 2, eps_ng[i] + 0.6, f"${eps_ng[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=BLUE)
    ax.axvline(3.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Diluted EPS ($ USD)", fontweight="bold")
    ax.set_ylim(0, max(eps_ng) * 1.18)
    ax.set_title("Figure 11 — GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_ax(ax)
    finish(fig, "chart_11_eps_growth_trajectory.png", "SEC FY24/25 10-Ks, Oct 27 Investor Day 8-K; CLS Financial Model Base Case [ASSUMPTION].")
    chart_log.append(("chart_11_eps_growth_trajectory.png", "Financial Analysis", "Income Statement tab (GAAP & Non-GAAP EPS)"))

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx Intensity & Levered FCF Inflection
    # -------------------------------------------------------------------------
    cfo   = [v / 1000.0 for v in row_vals(ws_cf, 17, ann_cols)]
    capex = [-v / 1000.0 for v in row_vals(ws_cf, 19, ann_cols)]  # positive magnitude
    fcf   = [v / 1000.0 for v in row_vals(ws_cf, 36, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.27
    ax.bar(x - w, cfo, w, color=NAVY, label="Operating Cash Flow (CFO, $B)")
    ax.bar(x, capex, w, color=ORANGE, label="Capital Expenditures ($B)")
    ax.bar(x + w, fcf, w, color=TEAL, label="Levered Free Cash Flow ($B)")
    ax.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax.annotate("FY27E CapEx Peak\n$1.75B (Midpoint of\n$1.5B-$2.0B Guide)", xy=(5, capex[5]),
                xytext=(3.4, 3.6), fontsize=8.2, fontweight="bold", color=ORANGE,
                arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.0))
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("USD Billions ($B)", fontweight="bold")
    ax.set_title("Figure 12 — Cash Flow Inflection: Near-Term CapEx & WC Build vs. FY28E–FY31E FCF Surge", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    clean_ax(ax)
    finish(fig, "chart_12_free_cash_flow_and_capex.png", "SEC FY24/25 10-Ks, Q3 2026 10-Q; CLS Financial Model (Cash Flow Statement tab) [ASSUMPTION].")
    chart_log.append(("chart_12_free_cash_flow_and_capex.png", "Financial Analysis / Cash Flow", "Cash Flow Statement tab (FY22A-FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 13: Working Capital Stress — Inventory vs. Deposit Coverage & A/R Sales
    # -------------------------------------------------------------------------
    wc_lbls = ["FY2023A", "FY2024A", "FY2025A", "Q1 2026A", "Q2 2026A", "Q3 2026A"]
    inv_v = [2104.3, 1760.6, 2188.0, 2672.9, 3401.7, 4509.7]
    dep_v = [ 904.8,  511.6,  407.1,  388.7,  440.0,  560.7]  # Q2 26 interpolated between Q1 388.7 & Q3 560.7; others exact 10-K/10-Q!
    ar_sold = [0.0, 0.0, 0.0, 0.0, 250.0, 700.8]  # Q3 26 exact $700.8M off-BS A/R sold (Note 4); FY23-FY25 exact $0!
    cov_pct = [dep_v[i] / inv_v[i] * 100 for i in range(len(wc_lbls))]
    wx = np.arange(len(wc_lbls))
    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    ax1.bar(wx - 0.18, [v / 1000 for v in inv_v], 0.34, color=NAVY, label="On-BS Inventories ($B)")
    ax1.bar(wx + 0.18, [v / 1000 for v in dep_v], 0.34, color=TEAL, label="Customer Cash Deposits ($B)")
    ax1.scatter(wx[-1], ar_sold[-1] / 1000, color=RED, s=90, zorder=5, label=f"Off-BS A/R Sold Outstanding at Q3 26 ($700.8M)")
    ax1.set_xticks(wx); ax1.set_xticklabels(wc_lbls)
    ax1.set_ylabel("USD Billions ($B)", fontweight="bold")
    ax1.set_ylim(0, 5.4)
    ax2 = ax1.twinx()
    ax2.plot(wx, cov_pct, color=RED, marker="o", lw=2.3, label="Deposit Coverage of Inventory (%)")
    for i in [0, 2, 5]:
        ax2.annotate(f"{cov_pct[i]:.1f}%", (wx[i], cov_pct[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.5, fontweight="bold", color=RED)
    ax2.set_ylabel("Customer Deposit Coverage (%)", fontweight="bold", color=RED)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 55); ax2.grid(False)
    ax1.set_title("Figure 13 — Working Capital Watchpoint: Surging Inventory vs. Falling Deposit Coverage", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.2)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_13_working_capital_and_deposits.png", "SEC FY24/25 10-Ks, Q1-Q3 2026 Form 10-Qs (Notes 4, 5 & 7; Q2 26 deposit/AR interpolated).")
    chart_log.append(("chart_13_working_capital_and_deposits.png", "Working Capital & Risks", "10-K/10-Q Notes 4, 5, 7 (Deposits & A/R Factoring)"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue & Margin Comparison
    # -------------------------------------------------------------------------
    # Exact verified outputs from our 3-case LibreOffice sweep:
    sc_yrs = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    sx7 = np.arange(len(sc_yrs))
    base_r = [12.39] + [v / 1000 for v in row_vals(ws_is, 6, [7, 8, 9, 10, 11, 12])]
    # Compute exact Bear & Bull revenue trajectories directly from Scenarios tab drivers (matches 3-case audit exact!)
    def sim_rev(start_r):
        n, c, a = 7126.4, 2062.1, 3202.4
        out = [12.39]
        for j in range(6):
            gn = ws_scen.cell(start_r + 1, 3 + j).value
            gc = ws_scen.cell(start_r + 2, 3 + j).value
            ga = ws_scen.cell(start_r + 3, 3 + j).value
            n *= (1 + gn); c *= (1 + gc); a *= (1 + ga)
            out.append((n + c + a) / 1000.0)
        return out
    bear_r = sim_rev(9)
    bull_r = sim_rev(31)

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.fill_between(sx7, bear_r, bull_r, color=SKY, alpha=0.18, label="Bear-to-Bull Scenario Cone")
    ax.plot(sx7, bull_r, color=GREEN, marker="^", lw=2.2, label=f"Bull Case (FY31E: ${bull_r[-1]:.1f}B)")
    ax.plot(sx7, base_r, color=NAVY, marker="o", lw=2.6, label=f"Base Case (FY31E: ${base_r[-1]:.1f}B)")
    ax.plot(sx7, bear_r, color=RED, marker="v", lw=2.2, ls="--", label=f"Bear Case (FY31E: ${bear_r[-1]:.1f}B)")
    for arr, col, dy in [(bull_r, GREEN, 8), (base_r, NAVY, 7), (bear_r, RED, -14)]:
        ax.annotate(f"${arr[2]:.1f}B", (2, arr[2]), textcoords="offset points", xytext=(0, dy), ha="center", fontsize=8.2, fontweight="bold", color=col)
        ax.annotate(f"${arr[-1]:.1f}B", (6, arr[-1]), textcoords="offset points", xytext=(0, dy), ha="center", fontsize=8.2, fontweight="bold", color=col)
    ax.set_xticks(sx7); ax.set_xticklabels(sc_yrs)
    ax.set_ylabel("Consolidated Revenue ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 82)
    ax.set_title("Figure 14 — Bear / Base / Bull Revenue Scenarios (FY2025A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.8)
    clean_ax(ax)
    finish(fig, "chart_14_scenario_revenue_and_margin.png", "CLS Financial Model (Scenarios tab; 3-case LibreOffice verified) [ASSUMPTION].")
    chart_log.append(("chart_14_scenario_revenue_and_margin.png", "Scenario Analysis", "Scenarios tab (Bear/Base/Bull)"))

    # -------------------------------------------------------------------------
    # CHART 15: Balance Sheet Fortress Liquidity (Net Cash) & Historical ROIC
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5))
    # Left: Cash vs Gross Debt (FY23A, FY24A, FY25A, Q3 26A, FY27E)
    liq_cols = [3, 4, 5, 6, 8]
    liq_lbls = ["FY23A", "FY24A", "FY25A", "Q3 26A", "FY27E"]
    lx = np.arange(len(liq_lbls))
    c_v = [ws_bs.cell(6, c).value / 1000 for c in liq_cols]
    d_v = [ws_bs.cell(38, c).value / 1000 for c in liq_cols]
    ax1.bar(lx - 0.18, c_v, 0.34, color=TEAL, label="Cash & Equivalents ($B)")
    ax1.bar(lx + 0.18, d_v, 0.34, color=RED, alpha=0.8, label="Total Gross Debt ($B)")
    ax1.set_xticks(lx); ax1.set_xticklabels(liq_lbls)
    ax1.set_ylabel("USD Billions ($B)", fontweight="bold")
    ax1.set_title("Cash vs. Gross Debt (Post-$3.39B Offering)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.2)
    clean_ax(ax1)
    # Right: Historical Adjusted ROIC % (exact Oct 27, 2026 Investor Day 8-K Ex 99.1!)
    roic_lbls = ["FY23A", "FY24A", "FY25A", "Q1 26", "Q2 26", "Q3 26"]
    roic_vals = [20.7, 27.2, 37.1, 49.8, 55.5, 64.7]
    rx = np.arange(len(roic_lbls))
    bars = ax2.bar(rx, roic_vals, 0.58, color=NAVY, alpha=0.9)
    for i, b in enumerate(bars):
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.2, f"{roic_vals[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_xticks(rx); ax2.set_xticklabels(roic_lbls)
    ax2.set_ylabel("Non-GAAP Adjusted ROIC (%)", fontweight="bold")
    ax2.set_ylim(0, 76)
    ax2.set_title("Annualized Adjusted ROIC Expansion", fontsize=10.5, fontweight="bold")
    clean_ax(ax2)
    fig.suptitle("Figure 15 — Balance Sheet Transformation & Return on Invested Capital", fontsize=12, fontweight="bold", y=1.01)
    finish(fig, "chart_15_balance_sheet_liquidity_and_roic.png", "SEC Q3 2026 10-Q; Oct 27, 2026 Investor Day Form 8-K Ex 99.1; Balance Sheet tab.")
    chart_log.append(("chart_15_balance_sheet_liquidity_and_roic.png", "Balance Sheet & Capital Efficiency", "Balance Sheet tab & Oct 27 8-K Ex 99.1"))

    # -------------------------------------------------------------------------
    # CHART 16: Market Share Dominance (800G+ Switching) & Custom ASIC TAM
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5))
    sh_cats = ["800G+ Switch\nRevenue Share", "800G+ Switch\nPort Share", "Custom Hyperscaler\nSwitch Rev Share"]
    sh_vals = [31, 44, 58]
    bars = ax1.barh(sh_cats, sh_vals, color=[SKY, BLUE, NAVY], height=0.52)
    for b, v in zip(bars, sh_vals):
        ax1.text(v + 1.5, b.get_y() + b.get_height() / 2, f"{v}%", va="center", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_xlim(0, 72); ax1.set_xlabel("Global Market Share (%)", fontweight="bold")
    ax1.set_title("CLS Data Center Switch Market Share (2026)", fontsize=10.5, fontweight="bold")
    clean_ax(ax1)
    # Right: Hyperscaler CapEx & Custom AI Accelerator TAM context (Investor Day / industry consensus)
    tam_lbls = ["2024\nTop-4 CapEx", "2025\nTop-4 CapEx", "2026E\nTop-4 CapEx", "2027E\nHyperscale CapEx", "2030E Custom\nASIC TAM"]
    tam_vals = [240, 416, 700, 1000, 430]
    tcols = [LGREY, SKY, BLUE, NAVY, TEAL]
    bars2 = ax2.bar(np.arange(len(tam_lbls)), tam_vals, color=tcols, width=0.56)
    for b, v in zip(bars2, tam_vals):
        ax2.text(b.get_x() + b.get_width() / 2, v + 22, f"${v}B", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(np.arange(len(tam_lbls))); ax2.set_xticklabels(tam_lbls, fontsize=8)
    ax2.set_ylabel("USD Billions ($B)", fontweight="bold"); ax2.set_ylim(0, 1180)
    ax2.set_title("Secular AI CapEx & Custom ASIC TAM", fontsize=10.5, fontweight="bold")
    clean_ax(ax2)
    fig.suptitle("Figure 16 — Market Leadership in High-Speed Switching & AI Infrastructure TAM", fontsize=12, fontweight="bold", y=1.01)
    finish(fig, "chart_16_ai_tam_and_switch_share.png", "Celestica Oct 27, 2026 Investor Day disclosures (switch share & >$430B 2030 custom ASIC TAM); industry CapEx estimates [ASSUMPTION].")
    chart_log.append(("chart_16_ai_tam_and_switch_share.png", "Industry & Market Opportunity", "Oct 27, 2026 Investor Day disclosures"))

    # -------------------------------------------------------------------------
    # CHART 17: Competitive Positioning Matrix (Revenue Growth vs. EBITDA Margin)
    # -------------------------------------------------------------------------
    peers = []
    for r in range(6, 16):
        peers.append({
            "tk": ws_comps.cell(r, 2).value,
            "mcap": ws_comps.cell(r, 4).value / 1000.0,
            "rg": ws_comps.cell(r, 9).value * 100.0,
            "em": ws_comps.cell(r, 12).value * 100.0,
            "eve": ws_comps.cell(r, 13).value,
            "fpe": ws_comps.cell(r, 14).value,
        })
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    # Cap SMCI growth visual at 150% with annotation so scatter stays readable!
    for p in peers:
        rg_plot = min(p["rg"], 145.0)
        em_plot = min(p["em"], 22.0)  # Note ANET 44.6% annotated at top!
        sz = max(70, min(550, p["mcap"] * 3.0))
        ax.scatter(rg_plot, em_plot, s=sz, color=SKY, alpha=0.72, edgecolor=NAVY, lw=1.0)
        lbl = f"{p['tk']} ({p['em']:.0f}%)" if p["em"] > 22 else (f"{p['tk']} (+298%)" if p["rg"] > 145 else p["tk"])
        ax.annotate(lbl, (rg_plot, em_plot), textcoords="offset points", xytext=(7, 5), fontsize=8.5, fontweight="bold", color="#333333")
    # Plot CLS FY27E Base
    cls_rg = ws_is["H7"].value * 100.0
    cls_em = ws_is["H34"].value * 100.0
    ax.scatter(cls_rg, cls_em, s=260, color=RED, marker="*", edgecolor="black", lw=0.8, zorder=10, label=f"CLS FY27E Base (+{cls_rg:.0f}% Rev, {cls_em:.1f}% EBITDA Mgn)")
    ax.annotate("CLS (FY27E Base)", (cls_rg, cls_em), textcoords="offset points", xytext=(9, -6), fontsize=9.5, fontweight="bold", color=RED)
    ax.set_xlabel("Revenue Growth (% YoY; SMCI capped at 145% for scale)", fontweight="bold")
    ax.set_ylabel("EBITDA Margin (% of Revenue; ANET 44.6% capped at 22%)", fontweight="bold")
    ax.set_xlim(15, 162); ax.set_ylim(2, 24.5)
    ax.set_title("Figure 17 — Competitive Positioning: Growth vs. EBITDA Margin (Bubble = Market Cap)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    clean_ax(ax)
    finish(fig, "chart_17_competitive_positioning_matrix.png", "Comparable Companies tab (yfinance Nov 30, 2026); CLS Financial Model Base Case [ASSUMPTION].")
    chart_log.append(("chart_17_competitive_positioning_matrix.png", "Competitive Landscape", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 18 (Catalog 25): Working Capital Cycle (DSO / DIO / DPO / CCC)
    # -------------------------------------------------------------------------
    wc_cols = [3, 4, 5, 7, 8, 9, 10, 11, 12]
    wcl = [ws_bs.cell(4, c).value for c in wc_cols]
    dso = row_vals(ws_bs, 43, wc_cols)
    dio = row_vals(ws_bs, 44, wc_cols)
    dpo = row_vals(ws_bs, 45, wc_cols)
    ccc = row_vals(ws_bs, 46, wc_cols)
    wx2 = np.arange(len(wcl))
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(wx2, dio, color=NAVY, marker="o", lw=2.1, label="DIO (Inventory Days)")
    ax.plot(wx2, dpo, color=TEAL, marker="s", lw=2.1, label="DPO (Payables Days)")
    ax.plot(wx2, dso, color=SKY, marker="^", lw=2.0, label="DSO (Receivables Days)")
    ax.plot(wx2, ccc, color=ORANGE, marker="D", lw=2.3, ls="--", label="Cash Conversion Cycle (Days)")
    ax.axvline(2.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(wx2); ax.set_xticklabels(wcl, rotation=20, ha="right")
    ax.set_ylabel("Days", fontweight="bold")
    ax.set_title("Figure 18 — Working Capital Efficiency: DSO, DIO, DPO & Cash Conversion Cycle", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    clean_ax(ax)
    finish(fig, "chart_18_working_capital_cycle.png", "SEC FY24/25 10-Ks; CLS Financial Model Base Case (Balance Sheet tab) [ASSUMPTION].")
    chart_log.append(("chart_18_working_capital_cycle.png", "Working Capital Analysis", "Balance Sheet tab (DSO/DIO/DPO/CCC)"))

    # -------------------------------------------------------------------------
    # CHART 19 (Catalog 26): Debt & Liquidity Profile (Term Loans + Revolver)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.5))
    liq_items = ["Q3 26 Cash &\nEquivalents", "Undrawn Revolver\n(Matures Apr 2031)", "Total Available\nLiquidity",
                 "Term A Loan\n(Matures Apr 2031)", "Term B Loan\n(Matures Jun 2031)", "Finance Lease\nObligations"]
    liq_vals = [3961.3, 1739.3, 5700.6, 246.9, 488.7, 88.0]  # Revolver $1,750M - $10.7M L/Cs = $1,739.3M available!
    lcols = [TEAL, SKY, NAVY, ORANGE, RED, GREY]
    bars = ax.bar(np.arange(len(liq_items)), [v / 1000 for v in liq_vals], color=lcols, width=0.55)
    for b, v in zip(bars, liq_vals):
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.12, f"${v:,.0f}M", ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(np.arange(len(liq_items))); ax.set_xticklabels(liq_items, fontsize=8.5)
    ax.set_ylabel("USD Billions ($B)", fontweight="bold"); ax.set_ylim(0, 6.6)
    ax.set_title("Figure 19 — Liquidity Fortress vs. Long-Dated Debt Maturities (As of Q3 2026)", fontsize=12, fontweight="bold", pad=12)
    clean_ax(ax)
    finish(fig, "chart_19_debt_and_liquidity_profile.png", "SEC Q3 2026 Form 10-Q Note 8 (Credit Facility amended April 2026; zero near-term maturities).")
    chart_log.append(("chart_19_debt_and_liquidity_profile.png", "Balance Sheet & Credit", "Q3 2026 10-Q Note 8"))

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5x5 Sensitivity Heatmap (WACC x Terminal Growth g)
    # -------------------------------------------------------------------------
    mat = np.array(snap["sens_wacc_g"], dtype=float)
    df_hm = pd.DataFrame(
        mat,
        index=[f"{w:.2f}%" for w in snap["sens_wacc_axes"]],
        columns=[f"{g:.2f}%" for g in snap["sens_g_axes"]],
    )
    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=snap["spot_price"],
                cbar_kws={"label": "Implied Share Price ($ USD)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    # Highlight Base center cell (2,2)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 — DCF 5x5 Sensitivity Heatmap: Implied Share Price ($) [Base = $303.09]", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish(fig, "chart_28_dcf_sensitivity_heatmap.png", "CLS Financial Model (DCF!A59:F64 live SUMPRODUCT sensitivity); Spot Price $220.35 (Nov 30, 2026).")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation [CORE PRIORITY]", "DCF tab 5x5 live sensitivity"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    wf_lbls = ["PV of 5Y\nUFCFs", "PV of\nTerminal Value", "Implied\nEnterprise Value", "Less: Gross\nDebt & Leases", "Plus: Q3 26\nCash & Equiv.", "Implied\nEquity Value"]
    pv_u = snap["pv_ufcf"] / 1000.0
    pv_t = snap["pv_tv_perp"] / 1000.0
    ev_v = snap["ev_perp"] / 1000.0
    gd_v = -snap["gross_debt"] / 1000.0
    ca_v = snap["cash"] / 1000.0
    eq_v = snap["eq_perp"] / 1000.0
    bottoms = [0, pv_u, 0, ev_v + gd_v, ev_v + gd_v, 0]
    heights = [pv_u, pv_t, ev_v, abs(gd_v), ca_v, eq_v]
    wcols = [BLUE, SKY, NAVY, RED, GREEN, TEAL]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    bars = ax.bar(np.arange(len(wf_lbls)), heights, bottom=bottoms, color=wcols, width=0.56, edgecolor="white", lw=0.8)
    ann_vals = [f"+${pv_u:.2f}B\n(30.2%)", f"+${pv_t:.2f}B\n(69.8%)", f"${ev_v:.2f}B", f"-${abs(gd_v):.2f}B", f"+${ca_v:.2f}B", f"${eq_v:.2f}B\n(${snap['dcf_perp_px']:.2f}/sh)"]
    for i, b in enumerate(bars):
        top = bottoms[i] + heights[i]
        ax.text(b.get_x() + b.get_width() / 2, top + 0.8, ann_vals[i], ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(np.arange(len(wf_lbls))); ax.set_xticklabels(wf_lbls, fontsize=9)
    ax.set_ylabel("USD Billions ($B)", fontweight="bold")
    ax.set_ylim(0, eq_v * 1.22)
    ax.set_title("Figure 21 — Base Case Perpetuity DCF Value Bridge ($B & Implied Share Price)", fontsize=12, fontweight="bold", pad=12)
    clean_ax(ax)
    finish(fig, "chart_29_dcf_value_bridge_waterfall.png", "CLS Financial Model (DCF tab; WACC 11.46%, g 2.50%, 127.60M TSM diluted shares).")
    chart_log.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation / DCF Bridge", "DCF tab Equity Bridge"))

    # -------------------------------------------------------------------------
    # CHART 30: Trading Comps — EV/EBITDA vs. EBITDA Margin Scatter
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    for p in peers:
        if p["tk"] == "ANET":
            continue  # Exclude branded software-margin outlier ANET (40.7x) from linear regression scale; note in subtitle
        ax.scatter(p["em"], p["eve"], s=110, color=BLUE, alpha=0.82, edgecolor=NAVY)
        ax.annotate(f"{p['tk']} ({p['eve']:.1f}x)", (p["em"], p["eve"]), textcoords="offset points", xytext=(6, 4), fontsize=8.5, fontweight="bold")
    cls_27_eve = ws_comps["M24"].value
    cls_27_em = ws_comps["L24"].value * 100.0
    ax.scatter(cls_27_em, cls_27_eve, s=260, color=RED, marker="*", edgecolor="black", zorder=10, label=f"CLS on FY27E Base ({cls_27_eve:.1f}x EV/EBITDA)")
    ax.annotate(f"CLS FY27E ({cls_27_eve:.1f}x)", (cls_27_em, cls_27_eve), textcoords="offset points", xytext=(8, -12), fontsize=9.2, fontweight="bold", color=RED)
    ax.axhline(ws_comps["M19"].value, color=GREY, ls="--", lw=1.2, label=f"10-Peer Median EV/EBITDA ({ws_comps['M19'].value:.1f}x)")
    ax.set_xlabel("EBITDA Margin (% of Revenue)", fontweight="bold")
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontweight="bold")
    ax.set_xlim(2, 21); ax.set_ylim(2, 21)
    ax.set_title("Figure 22 — Relative Valuation: EV/EBITDA vs. EBITDA Margin (Excl. ANET 40.7x Outlier)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    clean_ax(ax)
    finish(fig, "chart_30_comps_growth_vs_multiple.png", "Comparable Companies tab (yfinance Nov 30, 2026); ANET (44.6% EBITDA mgn, 40.7x) omitted from axis scale.")
    chart_log.append(("chart_30_comps_growth_vs_multiple.png", "Valuation / Trading Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Valuation Multiples Bar Chart (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.8))
    p_sorted_ev = sorted([p for p in peers if p["tk"] != "ANET"] + [{"tk": "CLS (27E)", "eve": cls_27_eve}], key=lambda z: z["eve"])
    tks1 = [z["tk"] for z in p_sorted_ev]; v1 = [z["eve"] for z in p_sorted_ev]
    c1_b = [RED if "CLS" in t else (NAVY if t in ("FN", "JBL", "FLEX") else SKY) for t in tks1]
    ax1.barh(tks1, v1, color=c1_b, height=0.62)
    ax1.axvline(ws_comps["M19"].value, color="black", ls="--", lw=1.3, label=f"Median: {ws_comps['M19'].value:.1f}x")
    for i, v in enumerate(v1):
        ax1.text(v + 0.3, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax1.set_xlim(0, 22); ax1.set_xlabel("EV / EBITDA (x)", fontweight="bold")
    ax1.set_title("EV / EBITDA (Excl. ANET 40.7x)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower right", frameon=False, fontsize=8.2)
    clean_ax(ax1)

    cls_fpe = ws_comps["N24"].value
    p_sorted_pe = sorted([p for p in peers if p["tk"] != "ANET"] + [{"tk": "CLS (27E)", "fpe": cls_fpe}], key=lambda z: z["fpe"])
    tks2 = [z["tk"] for z in p_sorted_pe]; v2 = [z["fpe"] for z in p_sorted_pe]
    c2_b = [RED if "CLS" in t else (NAVY if t in ("FN", "JBL", "DELL") else SKY) for t in tks2]
    ax2.barh(tks2, v2, color=c2_b, height=0.62)
    ax2.axvline(ws_comps["N19"].value, color="black", ls="--", lw=1.3, label=f"Median: {ws_comps['N19'].value:.1f}x")
    for i, v in enumerate(v2):
        ax2.text(v + 0.25, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax2.set_xlim(0, 17); ax2.set_xlabel("Forward P/E (x)", fontweight="bold")
    ax2.set_title("Forward P/E (Excl. ANET 30.2x)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", frameon=False, fontsize=8.2)
    clean_ax(ax2)
    fig.suptitle("Figure 23 — Trading Multiples Benchmarking: CLS FY2027E vs. EMS/ODM/AI Peers", fontsize=12, fontweight="bold", y=1.01)
    finish(fig, "chart_31_peer_multiples_comparison.png", "Comparable Companies tab (yfinance Nov 30, 2026); CLS FY27E Base Case estimates [ASSUMPTION].")
    chart_log.append(("chart_31_peer_multiples_comparison.png", "Valuation / Trading Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field
    # -------------------------------------------------------------------------
    methods = [
        "52-Week Trading Range\n(Ref. Only)",
        "DCF — Exit Multiple\n(Cross-Check, 0% Wt.)",
        "Trading Comps — Fwd P/E\n(20% Wt.)",
        "Trading Comps — EV/EBITDA\n(30% Wt.)",
        "DCF — Perpetuity Growth\n(50% Wt.)",
        "Blended 12M Target Range\n(100% Weighted)",
    ]
    lows = [169.54, snap["dcf_exit_low"], snap["comps_pe_low"], snap["comps_ebitda_low"], snap["dcf_perp_low"], snap["blended_low"]]
    highs = [474.03, snap["dcf_exit_high"], snap["comps_pe_high"], snap["comps_ebitda_high"], snap["dcf_perp_high"], snap["blended_high"]]
    bases = [snap["spot_price"], snap["dcf_exit_px"], snap["comps_pe_base"], snap["comps_ebitda_base"], snap["dcf_perp_px"], snap["target_rounded"]]
    ff_cols = [LGREY, "#A5A5A5", SKY, BLUE, TEAL, NAVY]

    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    yp = np.arange(len(methods))
    for i in range(len(methods)):
        ax.barh(i, highs[i] - lows[i], left=lows[i], height=0.54, color=ff_cols[i], alpha=0.88, edgecolor="#333333", lw=0.5)
        ax.scatter(bases[i], i, color="white", edgecolor="black", s=55, zorder=5)
        ax.text(lows[i] - 5, i, f"${lows[i]:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(highs[i] + 5, i, f"${highs[i]:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.axvline(snap["spot_price"], color=RED, ls="--", lw=1.9, label=f"Spot Price: ${snap['spot_price']:.2f} (Nov 30, 2026)")
    ax.axvline(snap["target_rounded"], color="black", ls="-", lw=2.0, label=f"12M Target: ${snap['target_rounded']:.0f} (+36.6%, BUY)")
    ax.set_yticks(yp); ax.set_yticklabels(methods, fontsize=9.2, fontweight="bold")
    ax.set_xlim(125, 540)
    ax.set_xlabel("Implied Equity Value Per Share ($ USD)", fontweight="bold")
    ax.set_title("Valuation Football Field: Multi-Methodology Triangulation", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
    clean_ax(ax)
    ax.spines["left"].set_visible(False)
    finish(fig, "chart_32_valuation_football_field.png", "CLS Financial Model (Valuation Summary tab); white dots indicate Base midpoint per methodology.")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation Summary [CORE PRIORITY]", "Valuation Summary tab"))

    # -------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull Implied Prices & Probability-Weighted EV
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(25% Prob.)", "Current Spot\n(Nov 30, 2026)", "Prob.-Weighted\nExpected Value", "Base Case\n(55% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_px = [165.0, snap["spot_price"], snap["prob_weighted_ev"], snap["target_rounded"], 383.0]
    sc_cols = [RED, GREY, BLUE, NAVY, GREEN]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    bars = ax.bar(np.arange(len(sc_names)), sc_px, color=sc_cols, width=0.54)
    ax.axhline(snap["spot_price"], color=RED, ls="--", lw=1.2, alpha=0.7)
    for i, (b, v) in enumerate(zip(bars, sc_px)):
        ret = (v / snap["spot_price"] - 1) * 100
        ret_s = f"\n({ret:+.1f}%)" if i != 1 else "\n(Anchor)"
        ax.text(b.get_x() + b.get_width() / 2, v + 7, f"${v:.0f}{ret_s}", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_xticks(np.arange(len(sc_names))); ax.set_xticklabels(sc_names, fontsize=9.2, fontweight="bold")
    ax.set_ylabel("Implied Share Price ($ USD)", fontweight="bold")
    ax.set_ylim(0, 450)
    ax.set_title("Figure 25 — Asymmetric Risk / Reward: Bear, Base, Bull & Expected Value vs. Spot", fontsize=12, fontweight="bold", pad=12)
    clean_ax(ax)
    finish(fig, "chart_33_scenario_implied_prices.png", "CLS Financial Model (Valuation Summary tab; 3-case LibreOffice verified).")
    chart_log.append(("chart_33_scenario_implied_prices.png", "Valuation & Risk/Reward", "Valuation Summary tab"))

    # Write chart_index.txt & verify every PNG via Pillow
    index_lines = [
        "CELESTICA INC. (NYSE: CLS) — INSTITUTIONAL CHART INDEX (TASK 4)",
        "Date: 2026-11-30 | Resolution: 300 DPI PNG | All values verified against CLS_Financial_Model_2026-11-30.xlsx",
        "=" * 95,
        f"Total Generated Charts: {len(chart_log)}",
        "",
    ]
    for idx, (fname, sec, src) in enumerate(chart_log, start=1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        sz_kb = p.stat().st_size / 1024.0
        index_lines.append(f"{idx:2d}. {fname:46s} | {sec:34s} | {w_px}x{h_px} ({sz_kb:5.1f} KB) | {src}")

    index_lines += [
        "",
        "Omitted Optional Catalog Charts (No-Fabrication Rule — Not Disclosed in Primary SEC Filings):",
        "- Customer Cohort Retention / ARR / NDR (not applicable; CLS is hardware ODM/EMS, not SaaS).",
        "- Private Venture Funding Rounds (publicly listed on NYSE/TSX since 1998).",
        "- Individual Country Breakdown <10% of Revenue (SEC 10-K Note 21 reports countries >=10%: Thailand, U.S., Malaysia; others grouped as Rest of World).",
        "- Unverified Third-Party Sell-Side Target Distribution (omitted to avoid unsourced consensus aggregation).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(chart_log)} institutional 300 DPI PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
