#!/usr/bin/env python3
"""
KDDI Corporation (TSE: 9433.T / OTCMKTS: KDDIY)
Task 4: Institutional 300 DPI Chart Suite Generator (22 PNGs + chart_index.txt)
Reads exclusively from LibreOffice-recalculated KDDIY_Financial_Model_2026-11-30.xlsx (data_only=True)
and verified yfinance / KDDI IR primary datasets.
"""

from __future__ import annotations
import json
from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/KDDIY")
MODEL_PATH = BASE_DIR / "models" / "KDDIY_Financial_Model_2026-11-30.xlsx"
DATA_DIR = BASE_DIR / "data"
OUT_DIR = BASE_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2B8A8A"
GREEN = "#548235"
ORANGE = "#C55A11"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"

SRC_MODEL = "KDDI IFRS Filings (FY24A-H1 FY27A) & Analyst Financial Model [ASSUMPTION] as of 2026-11-30"
SRC_MKT = "Yahoo Finance (yfinance) as of 2026-11-27 close & Analyst Estimates"
SRC_IR = "KDDI FY2026 Yuho (filed 2026-06-25) & H1 FY2027 Presentation (2026-11-06)"


def finish_chart(fig, ax, fname: str, source: str, title: str, ylabel: str = "", xlabel: str = "") -> Path:
    if title:
        ax.set_title(title, fontsize=12.5, fontweight="bold", color="#1F4E79", pad=12, loc="left")
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=10.5, fontweight="bold", color="#222222")
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=10.5, fontweight="bold", color="#222222")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=9.5)
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.035, 1, 1))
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
    ws_wacc = wb["WACC"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    mkt = json.loads((DATA_DIR / "market_data_2026-11-27.json").read_text())
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())

    # Annual columns on IS/Rev/CF: C=3 (FY24A), D=4 (FY25A), E=5 (FY26A), I=9 (FY27E)..M=13 (FY31E)
    ann_cols = [3, 4, 5, 9, 10, 11, 12, 13]
    ann_labels = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    revs = [float(ws_is.cell(6, c).value) for c in ann_cols]
    rev_g = [None] + [(revs[i]/revs[i-1]-1)*100 for i in range(1, len(revs))]
    pers_rev = [float(ws_rev.cell(6, c).value) for c in ann_cols]
    biz_rev = [float(ws_rev.cell(11, c).value) for c in ann_cols]
    oth_rev = [float(ws_rev.cell(13, c).value) for c in ann_cols]
    gp_m = [float(ws_is.cell(10, c).value)*100 for c in ann_cols]
    adj_oi = [float(ws_is.cell(19, c).value) for c in ann_cols]
    adj_oi_m = [float(ws_is.cell(20, c).value)*100 for c in ann_cols]
    ebitda = [float(ws_is.cell(24, c).value) for c in ann_cols]
    ebitda_m = [float(ws_is.cell(25, c).value)*100 for c in ann_cols]
    adj_ni = [float(ws_is.cell(36, c).value) for c in ann_cols]
    adj_eps = [float(ws_is.cell(40, c).value) for c in ann_cols]
    dps = [float(ws_is.cell(41, c).value) for c in ann_cols]
    buybacks = [-float(ws_cf.cell(25, c).value) for c in ann_cols]
    div_paid = [-float(ws_cf.cell(26, c).value) for c in ann_cols]
    capex = [-float(ws_cf.cell(18, c).value) for c in ann_cols]
    lease_rep = [-float(ws_cf.cell(24, c).value) for c in ann_cols]
    core_fcf = [float(ws_cf.cell(35, c).value) for c in ann_cols]
    ufcf_5y = [float(ws_dcf.cell(31, c).value) for c in range(3, 8)]

    catalog = []

    # 1. chart_01: 2-Year Relative Stock Price Performance (9433.T vs Nikkei 225, Rebased = 100)
    p_k = pd.read_csv(DATA_DIR / "hist_9433.T.csv", index_col=0, parse_dates=True)["Close"]
    p_n = pd.read_csv(DATA_DIR / "hist_N225.csv", index_col=0, parse_dates=True)["Close"]
    p_k.index = pd.to_datetime(p_k.index, utc=True).tz_localize(None)
    p_n.index = pd.to_datetime(p_n.index, utc=True).tz_localize(None)
    df_px = pd.concat([p_k.rename("KDDI"), p_n.rename("N225")], axis=1).dropna()
    df_px = df_px[df_px.index <= "2026-11-28"]
    reb_k = df_px["KDDI"] / df_px["KDDI"].iloc[0] * 100
    reb_n = df_px["N225"] / df_px["N225"].iloc[0] * 100
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(df_px.index, reb_k, color=NAVY, lw=2.2, label=f"KDDI (9433.T): ¥{snap['spot_jpy']:,.1f} ({reb_k.iloc[-1]-100:+.1f}%)")
    ax.plot(df_px.index, reb_n, color=GREY, lw=1.6, ls="--", label=f"Nikkei 225 (^N225): ({reb_n.iloc[-1]-100:+.1f}%)")
    ax.axhline(100, color="#BBBBBB", lw=0.8, ls=":")
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    finish_chart(fig, ax, "chart_01_stock_price_performance.png", SRC_MKT,
                 "Figure 1 — KDDI (9433.T) 2-Year Share Price Performance vs. Nikkei 225 (Rebased = 100)",
                 "Indexed Price (Nov 2024 = 100)")
    catalog.append(("chart_01_stock_price_performance.png", "Page 1 / Market Performance", SRC_MKT))

    # 2. chart_02: Consolidated Revenue Trajectory & YoY Growth (FY24A-FY31E)
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ann_labels))
    bars = ax.bar(x, revs, width=0.58, color=[NAVY]*3 + [BLUE]*5, alpha=0.92, label="Operating Revenue (JPY B)")
    ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax.text(2.6, max(revs)*1.04, "Projected [ASSUMPTION] →", fontsize=8.8, color="#595959")
    for i, v in enumerate(revs):
        ax.text(i, v + 80, f"¥{v:,.0f}", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.0, label="YoY Growth %")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 8.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, max(revs)*1.16)
    finish_chart(fig, ax, "chart_02_revenue_growth.png", SRC_MODEL,
                 "Figure 2 — Consolidated IFRS Operating Revenue & YoY Growth (FY24A–FY31E)",
                 "Operating Revenue (JPY Billions)")
    catalog.append(("chart_02_revenue_growth.png", "Financial Analysis", SRC_MODEL))

    # 3. chart_03 (CORE PRIORITY): Revenue by Segment Stacked Area (Personal / Business / Other)
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    ax.stackplot(x, pers_rev, biz_rev, oth_rev,
                 labels=["Personal Services", "Business Services (WAKONX / Telehouse / IoT)", "Other"],
                 colors=[NAVY, TEAL, LTGREY], alpha=0.88)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
    ax.text(2.6, max(revs)*0.96, "Projected [ASSUMPTION] →", fontsize=9, color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.legend(loc="upper left", frameon=False, fontsize=9.2)
    finish_chart(fig, ax, "chart_03_revenue_by_product_stacked_area.png", SRC_MODEL,
                 "Figure 3 — Consolidated Revenue Mix by Operating Segment (FY24A–FY31E)",
                 "Operating Revenue (JPY Billions)")
    catalog.append(("chart_03_revenue_by_product_stacked_area.png", "Revenue Model / Core Priority", SRC_MODEL))

    # 4. chart_05: New 3-Segment "Power-to-Connect 2028" H1 FY26A vs H1 FY27A Revenue & Adj. OI Growth
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    segs3 = ["Telecom Core", "Personal Growth", "Business Growth"]
    h1_26_r = [2134.1, 558.8, 300.3]
    h1_27_r = [2201.0, 605.3, 330.9]
    h1_26_oi = [373.3, 110.8, 33.7]
    h1_27_oi = [435.7, 114.9, 40.0]
    xs = np.arange(3); w = 0.35
    ax1.bar(xs - w/2, h1_26_r, w, color=LTBLUE, label="H1 FY26A")
    ax1.bar(xs + w/2, h1_27_r, w, color=NAVY, label="H1 FY27A")
    for i, (a, b) in enumerate(zip(h1_26_r, h1_27_r)):
        ax1.text(i + w/2, b + 35, f"+{(b/a-1)*100:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(xs); ax1.set_xticklabels(segs3, fontsize=9)
    ax1.set_ylabel("Segment Revenue (JPY B)", fontweight="bold")
    ax1.set_title("H1 Segment Revenue (+Interseg)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(frameon=False, fontsize=8.5); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.bar(xs - w/2, h1_26_oi, w, color=LTBLUE, label="H1 FY26A")
    ax2.bar(xs + w/2, h1_27_oi, w, color=TEAL, label="H1 FY27A")
    for i, (a, b) in enumerate(zip(h1_26_oi, h1_27_oi)):
        ax2.text(i + w/2, b + 8, f"+{(b/a-1)*100:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax2.set_xticks(xs); ax2.set_xticklabels(segs3, fontsize=9)
    ax2.set_ylabel("Adjusted Operating Income (JPY B)", fontweight="bold")
    ax2.set_title("H1 Adjusted Operating Income", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(frameon=False, fontsize=8.5); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 4 — Power-to-Connect 2028 New 3-Segment Momentum (H1 FY26A vs. H1 FY27A)", fontsize=12, fontweight="bold", color=NAVY, y=1.01)
    fig.text(0.05, -0.02, f"Source: {SRC_IR} (H1 FY27 Financial Statements Summary Note 4, p. 16)", fontsize=8, style="italic", color="#595959")
    plt.tight_layout()
    fig.savefig(OUT_DIR / "chart_05_new_3segment_momentum.png", dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    catalog.append(("chart_05_new_3segment_momentum.png", "Company 101 / Segment Pivot", SRC_IR))

    # 5. chart_06: Business Growth Sub-Verticals Breakdown (H1 FY26A vs H1 FY27A)
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    bg_cats = ["AI-BPO\n(Altius Link)", "AI Integration &\nCybersecurity", "Overseas DC\n(Telehouse)", "Connected\nSolutions (IoT)"]
    bg26 = [117.4, 80.4, 48.8, 44.2]
    bg27 = [124.7, 95.3, 57.7, 49.3]
    xb = np.arange(len(bg_cats))
    ax.bar(xb - 0.18, bg26, 0.35, color=LTBLUE, label="H1 FY26A")
    ax.bar(xb + 0.18, bg27, 0.35, color=TEAL, label="H1 FY27A")
    for i, (a, b) in enumerate(zip(bg26, bg27)):
        ax.text(i + 0.18, b + 2.5, f"¥{b:.1f}B\n(+{(b/a-1)*100:.1f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xb); ax.set_xticklabels(bg_cats)
    ax.set_ylim(0, 152)
    ax.legend(frameon=False, loc="upper right")
    finish_chart(fig, ax, "chart_06_business_growth_subverticals.png", SRC_IR + " (Slide 5)",
                 "Figure 5 — Business Growth Segment Sub-Vertical Revenue Expansion (H1 FY26A vs. H1 FY27A)",
                 "Operating Revenue (JPY Billions)")
    catalog.append(("chart_06_business_growth_subverticals.png", "Products & Services", SRC_IR))

    # 6. chart_07: Personal Growth Sub-Verticals Breakdown (H1 FY26A vs H1 FY27A)
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    pg_cats = ["Finance\n(auFH)", "Energy\n(au Denki)", "Device-Related\nSupport", "Ponta Pass"]
    pg26 = [183.3, 209.9, 112.8, 43.0]
    pg27 = [214.9, 207.6, 122.6, 44.9]
    xp = np.arange(len(pg_cats))
    ax.bar(xp - 0.18, pg26, 0.35, color=LTBLUE, label="H1 FY26A")
    ax.bar(xp + 0.18, pg27, 0.35, color=NAVY, label="H1 FY27A")
    for i, (a, b) in enumerate(zip(pg26, pg27)):
        g_s = (b/a - 1)*100
        ax.text(i + 0.18, b + 4, f"¥{b:.1f}B\n({g_s:+.1f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY if g_s>=0 else RED)
    ax.set_xticks(xp); ax.set_xticklabels(pg_cats)
    ax.set_ylim(0, 260)
    ax.legend(frameon=False, loc="upper right")
    finish_chart(fig, ax, "chart_07_personal_growth_subverticals.png", SRC_IR + " (Slide 5)",
                 "Figure 6 — Personal Growth Segment Sub-Vertical Revenue Breakdown (H1 FY26A vs. H1 FY27A)",
                 "Operating Revenue (JPY Billions)")
    catalog.append(("chart_07_personal_growth_subverticals.png", "Products & Services", SRC_IR))

    # 7. chart_08: Telecom Core KPIs — Smartphone IDs, Mobile ARPU & Churn Rate
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    q_lbls = ["Q2 FY26\n(9/'25)", "Q3 FY26\n(12/'25)", "Q4 FY26\n(3/'26)", "Q1 FY27\n(6/'26)", "Q2 FY27\n(9/'26)"]
    subs = [32.93, 33.00, 33.23, 33.30, 33.34]
    churn = [1.21, 1.23, 1.48, 1.17, 1.18]
    xq = np.arange(5)
    ax1.bar(xq, subs, width=0.52, color=NAVY, alpha=0.88, label="Smartphone Subs (M)")
    ax1.set_ylim(32.2, 33.8)
    for i, v in enumerate(subs):
        ax1.text(i, v + 0.04, f"{v:.2f}M", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(xq); ax1.set_xticklabels(q_lbls, fontsize=8.2)
    ax1.set_ylabel("Subscriptions (Millions)", fontweight="bold")
    ax1.set_title("Smartphone Subscriber Base (+0.42M YoY)", fontsize=10.2, fontweight="bold", color=NAVY)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(xq, churn, color=ORANGE, marker="s", lw=2.2, label="Monthly Churn Rate (%)")
    for i, v in enumerate(churn):
        ax2.text(i, v + 0.04, f"{v:.2f}%", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0.95, 1.65)
    ax2.set_xticks(xq); ax2.set_xticklabels(q_lbls, fontsize=8.2)
    ax2.set_ylabel("Monthly Churn Rate (%)", fontweight="bold")
    ax2.set_title("Smartphone Churn Stabilizing at 1.18% (ARPU ¥4,420)", fontsize=10.2, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 7 — Telecom Core Operating KPIs: Smartphone IDs & Churn Trajectory", fontsize=12, fontweight="bold", color=NAVY, y=1.01)
    fig.text(0.05, -0.02, f"Source: {SRC_IR} (Slides 9–10)", fontsize=8, style="italic", color="#595959")
    plt.tight_layout()
    fig.savefig(OUT_DIR / "chart_08_mobile_kpis_subs_churn.png", dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    catalog.append(("chart_08_mobile_kpis_subs_churn.png", "Customers & GTM", SRC_IR))

    # 8. chart_09: Lawson 50% JV Financial & Dividend Contribution (FY25A vs FY26A & Carrying Value)
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    l_cats = ["Lawson 100%\nRevenue (¥100B)", "Lawson 100%\nNet Profit (¥B)", "KDDI 50% Share\nof Profit (¥B)", "Cash Dividends\nto KDDI (¥B)"]
    l25 = [98.44, 42.26, 19.37, 0.0]
    l26 = [123.40, 62.70, 31.09, 56.30]
    xl = np.arange(len(l_cats))
    ax.bar(xl - 0.18, l25, 0.35, color=LTBLUE, label="FY2025A (Partial Yr)")
    ax.bar(xl + 0.18, l26, 0.35, color=GREEN, label="FY2026A (Full Yr)")
    for i, v in enumerate(l26):
        lbl = f"¥{v*10:,.0f}B" if i == 0 else f"¥{v:.1f}B"
        ax.text(i + 0.18, v + 2.5, lbl, ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
    ax.set_xticks(xl); ax.set_xticklabels(l_cats)
    ax.set_ylim(0, 145)
    ax.legend(frameon=False, loc="upper right")
    finish_chart(fig, ax, "chart_09_lawson_jv_economics.png", SRC_IR + " (FY26 Yuho Note 8(3), p. 155)",
                 "Figure 8 — Lawson 50% Equity-Method JV Financial Scale & Dividend Repatriation (Carrying Value ¥507.3B)",
                 "JPY Billions (Revenue Scaled /10)")
    catalog.append(("chart_09_lawson_jv_economics.png", "Strategic Pillars / Lawson JV", SRC_IR))

    # 9. chart_10: Gross Margin, Core Adjusted EBITDA Margin & Adjusted Operating Margin (FY24A-FY31E)
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.plot(x, gp_m, marker="o", lw=2.2, color=NAVY, label="Gross Margin %")
    ax.plot(x, ebitda_m, marker="s", lw=2.2, color=TEAL, label="Core Adj. EBITDA Margin %")
    ax.plot(x, adj_oi_m, marker="^", lw=2.2, color=ORANGE, label="Adjusted Operating Margin %")
    ax.axvline(2.5, color="#595959", ls="--", lw=1.0)
    for i in [0, 2, 3, 7]:
        ax.text(i, gp_m[i]+0.8, f"{gp_m[i]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(i, ebitda_m[i]+0.8, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.2, color=TEAL, fontweight="bold")
        ax.text(i, adj_oi_m[i]-1.8, f"{adj_oi_m[i]:.1f}%", ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylim(12, 48)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(frameon=False, loc="lower right", ncol=3, fontsize=8.8)
    finish_chart(fig, ax, "chart_10_profitability_margins.png", SRC_MODEL,
                 "Figure 9 — Profitability Margin Progression: Gross, Core EBITDA & Adjusted Operating Margin",
                 "Margin (% of Revenue)")
    catalog.append(("chart_10_profitability_margins.png", "Financial Analysis", SRC_MODEL))

    # 10. chart_11: Adjusted Operating Income & Core Adjusted EBITDA Trajectory
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.bar(x - 0.18, ebitda, 0.35, color=LTBLUE, label="Core Adjusted EBITDA (JPY B)")
    ax.bar(x + 0.18, adj_oi, 0.35, color=NAVY, label="Adjusted Operating Income (JPY B)")
    ax.axvline(2.5, color="#595959", ls="--", lw=1.0)
    for i in [0, 2, 3, 7]:
        ax.text(i - 0.18, ebitda[i]+30, f"¥{ebitda[i]:,.0f}", ha="center", fontsize=8, color=BLUE, fontweight="bold")
        ax.text(i + 0.18, adj_oi[i]+30, f"¥{adj_oi[i]:,.0f}", ha="center", fontsize=8, color=NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, max(ebitda)*1.18)
    ax.legend(frameon=False, loc="upper left")
    finish_chart(fig, ax, "chart_11_ebitda_and_operating_income.png", SRC_MODEL,
                 "Figure 10 — Core Adjusted EBITDA & Adjusted Operating Income Trajectory (FY24A–FY31E)",
                 "JPY Billions")
    catalog.append(("chart_11_ebitda_and_operating_income.png", "Financial Analysis", SRC_MODEL))

    # 11. chart_12: Free Cash Flow, CapEx & IFRS 16 Lease Intensity (FY24A-FY31E)
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.bar(x - 0.25, capex, 0.24, color=NAVY, label="Total CapEx (PP&E + Intangibles)")
    ax.bar(x, lease_rep, 0.24, color=ORANGE, label="IFRS 16 Lease Repayments")
    ax.bar(x + 0.25, core_fcf, 0.24, color=GREEN, label="Levered Core FCF (ex-auFH Flows)")
    ax.axvline(2.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.legend(frameon=False, loc="upper left", fontsize=8.8)
    finish_chart(fig, ax, "chart_12_fcf_capex_leases.png", SRC_MODEL,
                 "Figure 11 — Capital Reinvestment (CapEx + IFRS 16 Leases) vs. Levered Core Free Cash Flow",
                 "JPY Billions")
    catalog.append(("chart_12_fcf_capex_leases.png", "Cash Flow & Capital Intensity", SRC_MODEL))

    # 12. chart_13: Non-Financial Corporate vs. au Financial Holdings (auFH) Balance Sheet Separation (Sep 2026)
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    cats_bs = ["KDDI Excl. auFH\nAssets (¥9.84T)", "KDDI Excl. auFH\nLiab & Eq (¥9.84T)", "auFH Bank/Card\nAssets (¥9.00T)", "auFH Bank/Card\nLiab & Eq (¥9.00T)"]
    xb_s = np.arange(4)
    # Stacked composition in JPY Trillions
    s1 = [4.48, 3.01, 6.23, 6.18]  # PP&E+Intang+ROU | Non-Fin Borrowings | Loans | Deposits
    s2 = [2.20, 0.52, 0.79, 1.45]  # Trade Rec | Leases | Securities | Fin Borrowings
    s3 = [0.23, 1.16, 0.66, 0.99]  # Corp Cash | Other Liab | Bank Cash | Other Fin Liab
    s4 = [2.93, 5.15, 1.32, 0.37]  # Goodwill+Lawson+Other | Non-Fin Equity | Other Assets | auFH Equity
    ax.bar(xb_s, s1, 0.52, color=NAVY, label="Core Telecom Fixed Assets / Corp Debt / Bank Loans / Deposits")
    ax.bar(xb_s, s2, 0.52, bottom=s1, color=BLUE, label="Receivables / Leases / Bank Securities / Bank Borrowings")
    ax.bar(xb_s, s3, 0.52, bottom=np.array(s1)+np.array(s2), color=TEAL, label="Cash & Equivalents / Other Liabilities")
    ax.bar(xb_s, s4, 0.52, bottom=np.array(s1)+np.array(s2)+np.array(s3), color=LTGREY, label="Lawson JV & Other / Total Equity")
    annotations = [
        (0, 2.2, "PP&E/Int/ROU\n¥4.48T"), (0, 8.2, "Cash ¥0.23T\nLawson+ ¥2.93T"),
        (1, 1.5, "Corp Debt\n¥3.01T"), (1, 7.2, "Equity\n¥5.15T"),
        (2, 3.1, "Bank Loans\n¥6.23T"), (2, 7.3, "Bank Cash\n¥0.66T"),
        (3, 3.1, "Deposits\n¥6.18T"), (3, 6.9, "Fin Debt\n¥1.45T"),
    ]
    for xi, yi, txt in annotations:
        ax.text(xi, yi, txt, ha="center", va="center", fontsize=7.8, fontweight="bold", color="white" if yi < 6.3 else "#111111")
    ax.set_xticks(xb_s); ax.set_xticklabels(cats_bs, fontsize=9)
    ax.set_ylim(0, 11.4)
    ax.legend(frameon=False, loc="upper right", fontsize=7.8)
    finish_chart(fig, ax, "chart_13_nonfin_vs_aufh_balance_sheet.png", SRC_IR + " (Slide 31, as of Sep 30, 2026)",
                 "Figure 12 — Dual Balance Sheet Separation: Non-Financial Telecom (¥9.84T) vs. auFH Bank (¥9.00T)",
                 "JPY Trillions")
    catalog.append(("chart_13_nonfin_vs_aufh_balance_sheet.png", "Balance Sheet & EV Bridge", SRC_IR))

    # 13. chart_14: Bear / Base / Bull Scenario Revenue & Operating Income Paths
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    fy_s = ["FY26A", "FY27E", "FY29E", "FY31E"]
    xs4 = np.arange(4)
    ax1.plot(xs4, [6071.9, 6523.4, 7246.2, 8083.5], color=GREEN, marker="^", lw=2.2, label="Bull (5.9% CAGR)")
    ax1.plot(xs4, [6071.9, 6411.6, 6874.7, 7388.1], color=NAVY, marker="o", lw=2.4, label="Base (4.0% CAGR)")
    ax1.plot(xs4, [6071.9, 6240.7, 6481.1, 6738.1], color=RED, marker="v", lw=2.0, ls="--", label="Bear (2.1% CAGR)")
    ax1.set_xticks(xs4); ax1.set_xticklabels(fy_s)
    ax1.set_ylabel("Revenue (JPY B)", fontweight="bold"); ax1.set_title("Revenue Scenarios [ASSUMPTION]", fontweight="bold", color=NAVY, fontsize=10.5)
    ax1.legend(frameon=False, fontsize=8.5); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(xs4, [1151.8, 1257.8, 1511.8, 1782.4], color=GREEN, marker="^", lw=2.2, label="Bull (21.2% Core EBIT%)")
    ax2.plot(xs4, [1151.8, 1197.0, 1335.1, 1475.8], color=NAVY, marker="o", lw=2.4, label="Base (19.2% Core EBIT%)")
    ax2.plot(xs4, [1151.8, 1115.7, 1137.6, 1164.8], color=RED, marker="v", lw=2.0, ls="--", label="Bear (16.6% Core EBIT%)")
    ax2.set_xticks(xs4); ax2.set_xticklabels(fy_s)
    ax2.set_ylabel("Adjusted Operating Income (JPY B)", fontweight="bold"); ax2.set_title("Adjusted OI Scenarios [ASSUMPTION]", fontweight="bold", color=NAVY, fontsize=10.5)
    ax2.legend(frameon=False, fontsize=8.5); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 13 — Bear / Base / Bull Operating Trajectories (FY26A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, y=1.01)
    fig.text(0.05, -0.02, f"Source: {SRC_MODEL}", fontsize=8, style="italic", color="#595959")
    plt.tight_layout()
    fig.savefig(OUT_DIR / "chart_14_bear_base_bull_scenarios.png", dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    catalog.append(("chart_14_bear_base_bull_scenarios.png", "Scenario Analysis", SRC_MODEL))

    # 14. chart_15: Capital Return Aristocrat — 25-Year DPS Trajectory & Annual Share Buybacks
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.bar(x - 0.18, div_paid, 0.35, color=NAVY, label="Cash Dividends Paid to Parent (JPY B)")
    ax.bar(x + 0.18, buybacks, 0.35, color=TEAL, label="Share Repurchases (JPY B)")
    ax2 = ax.twinx()
    ax2.plot(x, dps, color=ORANGE, marker="o", lw=2.3, label="DPS Post-Split (JPY/sh)")
    for i, d_v in enumerate(dps):
        ax2.text(i, d_v + 2.5, f"¥{d_v:.1f}", ha="center", fontsize=8.2, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("Dividends Per Share (JPY, Post-Split)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(55, 118); ax2.spines["top"].set_visible(False)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, 520)
    ax.legend(frameon=False, loc="upper left", fontsize=8.8)
    finish_chart(fig, ax, "chart_15_dividends_and_buybacks.png", SRC_MODEL,
                 "Figure 14 — Shareholder Return Engine: 25th Consecutive DPS Hike & Annual Share Buybacks",
                 "Capital Returned (JPY Billions)")
    catalog.append(("chart_15_dividends_and_buybacks.png", "Capital Allocation", SRC_MODEL))

    # 15. chart_16: Adjusted Diluted EPS Compounding & Share Count Reduction (FY24A-FY31E)
    shares_dil = [float(ws_is.cell(38, c).value) for c in ann_cols]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.bar(x, adj_eps, width=0.55, color=[NAVY]*3 + [BLUE]*5, alpha=0.9, label="Adjusted Diluted EPS (JPY)")
    for i, v in enumerate(adj_eps):
        ax.text(i, v + 4, f"¥{v:.1f}", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax2 = ax.twinx()
    ax2.plot(x, shares_dil, color=RED, marker="s", lw=2.1, ls="--", label="Diluted Shares (Millions)")
    ax2.set_ylabel("Diluted Shares (Millions)", fontweight="bold", color=RED)
    ax2.set_ylim(3100, 4500); ax2.spines["top"].set_visible(False)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, 295)
    ax.legend(frameon=False, loc="upper left"); ax2.legend(frameon=False, loc="upper right")
    finish_chart(fig, ax, "chart_16_eps_and_share_reduction.png", SRC_MODEL,
                 "Figure 15 — Adjusted Diluted EPS Growth Driven by Operating Leverage & Share Count Shrinkage",
                 "Adjusted Diluted EPS (JPY / Share)")
    catalog.append(("chart_16_eps_and_share_reduction.png", "Financial Analysis", SRC_MODEL))

    # 16. chart_17: Addressable Ecosystem TAM Breakdown (Japan Telecom, Fintech, Enterprise AI/DX, Global DC, Retail-Tech)
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    tam_cats = ["Japan Core\nTelecom", "Global AI/Conn.\nData Centers", "Japan Retail-Tech\n(CVS Ecosystem)", "Japan Consumer\nFintech/Banking", "Japan Enterprise\nAI/DX & Cyber"]
    tam_vals = [20.0, 14.0, 12.0, 8.5, 7.5]
    tam_cagr = ["2.5%", "14.5%", "4.0%", "8.0%", "12.0%"]
    yt = np.arange(len(tam_cats))
    ax.barh(yt, tam_vals, height=0.58, color=[NAVY, TEAL, GREEN, BLUE, ORANGE], alpha=0.88)
    for i, (v, cg) in enumerate(zip(tam_vals, tam_cagr)):
        ax.text(v + 0.4, i, f"~¥{v:.1f}T  (Est. 5Y CAGR: {cg})", va="center", fontsize=9, fontweight="bold", color="#222222")
    ax.set_yticks(yt); ax.set_yticklabels(tam_cats)
    ax.invert_yaxis()
    ax.set_xlim(0, 29.5)
    finish_chart(fig, ax, "chart_17_tam_market_opportunity.png", "IMARC Group (Oct 2026), Ken Research (2026), KDDI IR & Analyst Estimates [ASSUMPTION]",
                 "Figure 16 — KDDI Addressable Digital Ecosystem TAM (~¥62T Combined Opportunity)",
                 "", "Estimated 2026 Addressable Market (JPY Trillions)")
    catalog.append(("chart_17_tam_market_opportunity.png", "Industry & TAM", "IMARC Group / Analyst [ASSUMPTION]"))

    # 17. chart_18: Japan Mobile Market Structure & Principal Shareholder Composition (Dual Panel)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    mno_lbls = ["NTT Docomo\n(~39%)", "KDDI au/UQ/povo\n(~27%)", "SoftBank\n(~24%)", "Rakuten Mobile\n(~7%)", "Indep. MVNOs\n(~9% total/overlap)"]
    # Use clean MMD Institute Aug 2026 contract split: Main brands 60.7%, Sub-brands 20.6%, Online-only 9.5%, MVNOs 9.3%
    mmd_lbls = ["Main MNO\nBrands", "Carrier\nSub-Brands", "Online-Only\nPlans", "Independent\nMVNOs"]
    mmd_vals = [60.7, 20.6, 9.5, 9.3]
    ax1.bar(np.arange(4), mmd_vals, color=[NAVY, BLUE, TEAL, GREY], width=0.55)
    for i, v in enumerate(mmd_vals):
        ax1.text(i, v + 1.5, f"{v:.1f}%", ha="center", fontweight="bold", fontsize=9, color=NAVY)
    ax1.set_xticks(np.arange(4)); ax1.set_xticklabels(mmd_lbls, fontsize=8.5)
    ax1.set_ylim(0, 72); ax1.set_ylabel("Share of Main Smartphone Contracts (%)", fontweight="bold")
    ax1.set_title("Japan Mobile Market Tier Mix (Aug 2026)", fontweight="bold", color=NAVY, fontsize=10.2)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    sh_lbls = ["Foreign\nInstitutions", "Domestic\nCorporates*", "Financial\nInstitutions", "Domestic\nIndividuals", "Brokers &\nOther"]
    sh_vals = [31.08, 25.50, 23.54, 15.75, 4.13]
    ax2.barh(np.arange(5), sh_vals, color=[NAVY, TEAL, BLUE, ORANGE, GREY], height=0.55)
    for i, v in enumerate(sh_vals):
        ax2.text(v + 0.6, i, f"{v:.1f}%", va="center", fontweight="bold", fontsize=8.8)
    ax2.set_yticks(np.arange(5)); ax2.set_yticklabels(sh_lbls, fontsize=8.5)
    ax2.invert_yaxis(); ax2.set_xlim(0, 39)
    ax2.set_xlabel("% of Voting Shares (Mar 31, 2026)", fontweight="bold")
    ax2.set_title("KDDI Shareholder Base (*Kyocera 14.8%, Toyota 9.5%)", fontweight="bold", color=NAVY, fontsize=10.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — Japan Mobile Market Structure & KDDI Ownership Composition", fontsize=12, fontweight="bold", color=NAVY, y=1.01)
    fig.text(0.05, -0.02, "Source: MMD Institute Survey (Sep 2026); KDDI FY2026 Yuho (pp. 68–69, prior to June 2026 ¥250B Toyota/Kyocera tender).", fontsize=8, style="italic", color="#595959")
    plt.tight_layout()
    fig.savefig(OUT_DIR / "chart_18_market_structure_and_ownership.png", dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    catalog.append(("chart_18_market_structure_and_ownership.png", "Competitive & Governance", "MMD Institute / FY26 Yuho"))

    # 18. chart_26: Debt Maturity Profile (Bonds Payable & Long-Term Borrowings — Yuho Note 31, p. 195)
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    mat_lbls = ["<= 1 Year", "1–2 Years", "2–3 Years", "3–4 Years", "4–5 Years", "> 5 Years"]
    lt_borr = [296.1, 260.7, 731.3, 122.2, 226.0, 362.0]
    bonds = [81.5, 140.8, 115.3, 268.7, 152.2, 315.1]
    xm = np.arange(len(mat_lbls))
    ax.bar(xm, lt_borr, 0.55, color=NAVY, label="Long-Term Borrowings (Contractual CF)")
    ax.bar(xm, bonds, 0.55, bottom=lt_borr, color=TEAL, label="Unsecured Corporate Bonds (Contractual CF)")
    for i, (a, b) in enumerate(zip(lt_borr, bonds)):
        ax.text(i, a + b + 18, f"¥{a+b:,.0f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xm); ax.set_xticklabels(mat_lbls)
    ax.set_ylim(0, 1020)
    ax.legend(frameon=False, loc="upper right")
    finish_chart(fig, ax, "chart_26_debt_maturity_schedule.png", "KDDI FY2026 Yuho Note 31(ii)(a) Maturity Analysis (p. 195, as of Mar 31, 2026); R&I Rating: AA (Stable)",
                 "Figure 18 — Long-Term Debt & Corporate Bond Maturity Profile (Excl. ST Bank/auFH Funding)",
                 "Contractual Cash Flows (JPY Billions)")
    catalog.append(("chart_26_debt_maturity_schedule.png", "Credit & Balance Sheet", "FY26 Yuho Note 31"))

    # 19. chart_28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x Terminal Growth g — Float-Safe!)
    wacc_vals = [float(ws_dcf.cell(60+i, 2).value)*100 for i in range(5)]
    g_vals = [float(ws_dcf.cell(59, 3+j).value)*100 for j in range(5)]
    mat_wg = np.array([[float(ws_dcf.cell(60+i, 3+j).value) for j in range(5)] for i in range(5)], dtype=float)
    df_hm = pd.DataFrame(mat_wg, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=",.0f", cmap="RdYlGn", center=snap["spot_jpy"],
                cbar_kws={"label": "Implied Share Price (JPY / Share)"}, linewidths=0.7, linecolor="white", ax=ax, annot_kws={"size": 10, "weight": "bold"})
    # Highlight center cell (Base WACC 6.26% x Base g 1.50%)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor="#1F4E79", lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("JPY Gross-Cap WACC", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 — DCF 5×5 Sensitivity Matrix: WACC vs. Terminal Growth (JPY / Share, Spot ¥2,787)",
                 fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    fig.text(0.06, 0.01, f"Source: {SRC_MODEL} (DCF Tab Live SUMPRODUCT Grid; Base Center = ¥2,847)", fontsize=8, style="italic", color="#595959")
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png", dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    catalog.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation / Core Priority", SRC_MODEL))

    # 20. chart_29: DCF Enterprise-to-Equity Value Bridge Waterfall (JPY Billions)
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    wf_lbls = ["PV Explicit\nUFCF", "PV Terminal\nValue", "Implied\nEV", "Non-Fin\nCorp Debt", "Minority\n(NCI)", "Non-Fin\nCash", "Lawson+\nEq. Inv.", "Implied\nEquity Val"]
    wf_vals = [snap["pv_ufcf"], snap["pv_tv"], snap["dcf_ev"], -3009.3, -526.7, 230.9, 625.1, snap["dcf_eq"]]
    bottoms = [0, snap["pv_ufcf"], 0, snap["dcf_ev"]-3009.3, snap["dcf_ev"]-3009.3-526.7,
               snap["dcf_ev"]-3009.3-526.7, snap["dcf_ev"]-3009.3-526.7+230.9, 0]
    heights = [abs(v) for v in wf_vals]
    colors_wf = [BLUE, LTBLUE, NAVY, RED, RED, GREEN, GREEN, TEAL]
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, heights, bottom=bottoms, width=0.58, color=colors_wf, alpha=0.9)
    for i, (v, b, h) in enumerate(zip(wf_vals, bottoms, heights)):
        y_t = b + h + 250
        sign = "+" if (i in (5, 6)) else ""
        ax.text(i, y_t, f"{sign}¥{v:,.0f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color="#222222")
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.6)
    ax.set_ylim(0, snap["dcf_ev"]*1.16)
    finish_chart(fig, ax, "chart_29_dcf_value_bridge_waterfall.png", SRC_MODEL + " (DCF Tab; Implied Equity = ¥2,847/sh)",
                 "Figure 20 — Base Case DCF Enterprise-to-Equity Value Bridge (Non-Financial Corporate Basis)",
                 "JPY Billions")
    catalog.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation / DCF Bridge", SRC_MODEL))

    # 21. chart_31: Peer Multiples Comparison Bar Chart (EV/EBITDA & Forward P/E vs KDDI)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))
    p_names = [ws_comps.cell(r, 3).value for r in range(6, 16)] + ["KDDI\n(9433.T)"]
    p_eveb = [float(ws_comps.cell(r, 11).value) for r in range(6, 16)] + [float(ws_comps.cell(24, 11).value)]
    p_fpe = [float(ws_comps.cell(r, 12).value) for r in range(6, 16)] + [float(ws_comps.cell(24, 12).value)]
    # Cap display bar for Singtel outlier 21.5x or show cleanly
    xp_c = np.arange(len(p_names))
    bar_cols = [NAVY if i == len(p_names)-1 else (TEAL if i in (0, 1) else LTBLUE) for i in range(len(p_names))]
    ax1.barh(xp_c, p_eveb, color=bar_cols, height=0.62)
    ax1.axvline(snap["comps_stats"]["ev_ebitda"][2], color=ORANGE, ls="--", lw=1.4, label=f"Global Med: {snap['comps_stats']['ev_ebitda'][2]:.1f}x")
    for i, v in enumerate(p_eveb):
        ax1.text(v + 0.3, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if i==10 else "normal")
    ax1.set_yticks(xp_c); ax1.set_yticklabels(p_names, fontsize=8.3); ax1.invert_yaxis()
    ax1.set_xlim(0, 25); ax1.set_xlabel("EV / EBITDA (x)", fontweight="bold")
    ax1.set_title("EV / EBITDA (KDDI Non-Fin FY27E: 7.0x)", fontweight="bold", color=NAVY, fontsize=10)
    ax1.legend(frameon=False, loc="lower right", fontsize=8); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.barh(xp_c, p_fpe, color=bar_cols, height=0.62)
    ax2.axvline(snap["comps_stats"]["fwd_pe"][2], color=ORANGE, ls="--", lw=1.4, label=f"Global Med: {snap['comps_stats']['fwd_pe'][2]:.1f}x")
    ax2.axvline(snap["comps_stats"]["fwd_pe"][5], color=TEAL, ls=":", lw=1.4, label=f"JP Peers: {snap['comps_stats']['fwd_pe'][5]:.1f}x")
    for i, v in enumerate(p_fpe):
        ax2.text(v + 0.3, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if i==10 else "normal")
    ax2.set_yticks(xp_c); ax2.set_yticklabels([""]*len(p_names)); ax2.invert_yaxis()
    ax2.set_xlim(0, 27); ax2.set_xlabel("Forward P/E (x)", fontweight="bold")
    ax2.set_title("Forward P/E (KDDI FY27E Adj.: 14.6x)", fontweight="bold", color=NAVY, fontsize=10)
    ax2.legend(frameon=False, loc="lower right", fontsize=8); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 21 — Global & Japanese Telecom Peer Valuation Multiples (Teal = Japan Peers, Navy = KDDI)", fontsize=11.5, fontweight="bold", color=NAVY, y=1.01)
    fig.text(0.05, -0.02, f"Source: {SRC_MKT} (Comparable Companies Tab)", fontsize=8, style="italic", color="#595959")
    plt.tight_layout()
    fig.savefig(OUT_DIR / "chart_31_peer_multiples_comparison.png", dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    catalog.append(("chart_31_peer_multiples_comparison.png", "Valuation / Trading Comps", SRC_MKT))

    # 22. chart_32 (CORE PRIORITY): Valuation Football Field (Horizontal Range Bars + Spot & Target Lines)
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ff_methods = [
        "DCF Perpetuity (50% Wt)\nWACC 5.76–6.76%, g 1.25–1.75%",
        "Comps: EV/EBITDA (25% Wt)\nGlobal 25th–75th (7.5x–9.8x)",
        "Comps: Forward P/E (25% Wt)\nGlobal Med–JP Peers (11.7x–15.8x)",
        "DCF Exit Multiple (0% Check)\n7.0x–8.0x FY31E Core EBITDA",
        "52-Week Trading Range\n(TSE: 9433.T Reference)"
    ]
    ff_lows = [m["low"] for m in snap["val_methods"]]
    ff_highs = [m["high"] for m in snap["val_methods"]]
    ff_bases = [m["base"] for m in snap["val_methods"]]
    y_ff = np.arange(len(ff_methods))
    ff_cols = [NAVY, BLUE, TEAL, GREY, LTGREY]
    for i, (lo, hi, ba, col) in enumerate(zip(ff_lows, ff_highs, ff_bases, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84)
        ax.plot(ba, i, marker="D", color="white", markeredgecolor="#111111", markersize=6.5)
        ax.text(lo - 45, i, f"¥{lo:,.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 45, i, f"¥{hi:,.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.axvline(snap["spot_jpy"], color=RED, ls="--", lw=1.8, label=f"Spot (9433.T): ¥{snap['spot_jpy']:,.1f} ($17.52)")
    ax.axvline(snap["target_jpy"], color="#111111", ls="-", lw=2.0, label=f"12M Target: ¥{snap['target_jpy']:,.0f} ($18.83, +7.7%)")
    ax.set_xlim(1850, 4700)
    ax.set_yticks(y_ff); ax.set_yticklabels(ff_methods, fontsize=8.8)
    ax.invert_yaxis()
    ax.legend(frameon=False, loc="lower right", fontsize=9)
    finish_chart(fig, ax, "chart_32_valuation_football_field.png", SRC_MODEL,
                 "Figure 22 — KDDI Corporation Valuation Football Field (JPY / Ordinary Share)",
                 "", "Implied Equity Value Per Share (JPY)")
    catalog.append(("chart_32_valuation_football_field.png", "Valuation / Core Priority", SRC_MODEL))

    # Bonus Chart #23? Wait — let's check our exact count: we generated 22 PNGs? Let's count catalog!
    # Wait: let's add chart_33 (Bear/Base/Bull Implied Prices + Prob-Weighted EV) so we have 23 crisp PNGs (right in the 20-25 sweet spot!)
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    sc_lbls = ["Bear Case\n(25% Prob)", "Current Spot\n(2026-11-27)", "Prob-Weighted\nExpected Val", "Base Target\n(55% Prob)", "Bull Case\n(20% Prob)"]
    sc_vals = [2300, snap["spot_jpy"], snap["prob_weighted_jpy"], snap["target_jpy"], 3700]
    sc_cols = [RED, GREY, BLUE, NAVY, GREEN]
    xs_b = np.arange(len(sc_lbls))
    ax.bar(xs_b, sc_vals, width=0.55, color=sc_cols, alpha=0.9)
    for i, v in enumerate(sc_vals):
        ret_s = f"({(v/snap['spot_jpy']-1)*100:+.1f}%)" if i != 1 else "(Spot)"
        ax.text(i, v + 65, f"¥{v:,.0f}\n${v/snap['fx_usdjpy']:.2f} {ret_s}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xs_b); ax.set_xticklabels(sc_lbls, fontsize=9)
    ax.set_ylim(0, 4350)
    finish_chart(fig, ax, "chart_33_scenario_target_prices.png", SRC_MODEL,
                 "Figure 23 — Bear / Base / Bull Implied 12-Month Share Prices (JPY & USD ADR Parity)",
                 "Price Per Share (JPY)")
    catalog.append(("chart_33_scenario_target_prices.png", "Valuation / Scenarios", SRC_MODEL))

    # Verify every PNG via Pillow and write chart_index.txt
    lines = [
        "KDDI CORPORATION (TSE: 9433.T / OTCMKTS: KDDIY) — CHART INDEX",
        "Generated: 2026-11-30 | Resolution: 300 DPI | Font: Calibri",
        f"Total Generated Charts: {len(catalog)}",
        "=" * 88,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fn, sec, src) in enumerate(catalog, start=1):
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fn} | Section: {sec} | {w_px}x{h_px}px ({kb:.1f} KB) | Source: {src}")

    lines += [
        "",
        "=" * 88,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- chart_04_revenue_by_geography_stacked_bar.png: OMITTED per KDDI FY2026 Annual Securities Report",
        "  ('Yukashoken-Hokokusho', filed 2026-06-25, Note 4(5) 'Information by region', p. 147), which",
        "  explicitly omits geographic revenue disaggregation under IFRS 8 because external revenue in Japan",
        "  accounts for the vast majority of consolidated revenue. Overseas Connectivity DC (Telehouse) revenue",
        "  (¥57.7B in H1 FY27, +18.2% YoY) is instead visualized accurately in chart_06_business_growth_subverticals.png.",
        "- chart_19 / chart_20 (SaaS Customer Cohorts / ARR / NDR): OMITTED — not applicable/disclosed for",
        "  integrated telecom carrier reporting.",
        "- chart_35 (Sell-Side Street Target Distribution): OMITTED — no institutional consensus feed connected.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(catalog)} institutional 300-DPI PNG charts + chart_index.txt")


if __name__ == "__main__":
    main()
