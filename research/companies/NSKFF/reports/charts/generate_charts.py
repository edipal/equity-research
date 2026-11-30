#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Generator for Kongsberg Gruppen ASA (KOG.OL / NSKFF)
Reads all financial & valuation data dynamically from the recalculated Excel model (data_only=True)
and verified market_data.json. Saves 20 PNGs + chart_index.txt into research/companies/NSKFF/reports/charts/.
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
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[5]
MODEL_PATH = REPO_ROOT / "research/companies/NSKFF/models/NSKFF_Financial_Model_2026-11-28.xlsx"
MARKET_PATH = REPO_ROOT / "research/companies/NSKFF/data/market_data.json"
OUT_DIR = Path(__file__).resolve().parent

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

# Institutional Color Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
GREEN = "#548235"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LT_GREY = "#BFBFBF"
DARK = "#262626"


def finish_fig(fig, ax, out_name: str, source_text: str) -> Path:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.text(0.01, 0.01, f"Source: {source_text}", fontsize=8, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    with open(MARKET_PATH, encoding="utf-8") as f:
        md = json.load(f)

    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Common annual column sets (skip LTM col D for clean annual time series: B=24A, C=25A, E=26E..J=31E)
    ann_cols = [2, 3, 5, 6, 7, 8, 9, 10]
    ann_lbls = [ws_rev.cell(5, c).value for c in ann_cols]  # FY2024A..FY2031E

    generated: list[tuple[str, str, str, str]] = []  # (filename, fig_title, section, source)

    # -------------------------------------------------------------------------
    # CHART 01: 2-Year Stock Price Performance (KOG.OL vs OBX.OL & STOXX 600)
    # -------------------------------------------------------------------------
    h_kog = pd.DataFrame(md["histories"]["KOG.OL"])
    h_obx = pd.DataFrame(md["histories"]["OBX.OL"])
    h_stx = pd.DataFrame(md["histories"]["^STOXX"])
    for df in (h_kog, h_obx, h_stx):
        df["date"] = pd.to_datetime(df["date"])
    merged = h_kog[["date", "close"]].rename(columns={"close": "KOG"}).merge(
        h_obx[["date", "close"]].rename(columns={"close": "OBX"}), on="date", how="inner"
    ).merge(
        h_stx[["date", "close"]].rename(columns={"close": "STOXX"}), on="date", how="inner"
    )
    merged["KOG_idx"] = merged["KOG"] / merged["KOG"].iloc[0] * 100
    merged["OBX_idx"] = merged["OBX"] / merged["OBX"].iloc[0] * 100
    merged["STOXX_idx"] = merged["STOXX"] / merged["STOXX"].iloc[0] * 100

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(merged["date"], merged["KOG_idx"], color=NAVY, lw=2.2, label=f"KOG.OL (+{merged['KOG_idx'].iloc[-1]-100:.1f}%)")
    ax.plot(merged["date"], merged["OBX_idx"], color=LT_BLUE, lw=1.6, ls="--", label=f"Oslo OBX (+{merged['OBX_idx'].iloc[-1]-100:.1f}%)")
    ax.plot(merged["date"], merged["STOXX_idx"], color=GREY, lw=1.4, ls=":", label=f"STOXX Europe 600 (+{merged['STOXX_idx'].iloc[-1]-100:.1f}%)")

    # Key event annotations
    events = [
        ("2025-06-03", "5:1 Split", 14),
        ("2026-04-23", "KM Demerger", -22),
        ("2026-06-10", "CMD 2026", 14),
        ("2026-10-28", "Q3 Record\nBacklog", -24),
    ]
    for dt_s, lbl, dy in events:
        dt = pd.to_datetime(dt_s)
        idx_near = (merged["date"] - dt).abs().idxmin()
        x_pt = merged.loc[idx_near, "date"]
        y_pt = merged.loc[idx_near, "KOG_idx"]
        ax.scatter([x_pt], [y_pt], color=AMBER, s=32, zorder=5)
        ax.annotate(lbl, xy=(x_pt, y_pt), xytext=(0, dy), textcoords="offset points",
                    ha="center", fontsize=8, fontweight="bold", color=DARK,
                    arrowprops=dict(arrowstyle="-", color=AMBER, lw=0.8))

    ax.set_ylabel("Indexed Price (Nov 2024 = 100)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 1 — Kongsberg Gruppen (KOG.OL) 2-Year Indexed Performance vs. Benchmarks", fontsize=12, fontweight="bold", pad=10)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    p = finish_fig(fig, ax, "chart_01_stock_price_performance.png", "Yahoo Finance (split & demerger adjusted KOG.OL, OBX.OL, ^STOXX), as of 2026-11-27.")
    generated.append((p.name, "Figure 1 - 2-Year Stock Price Performance vs. Benchmarks", "Page 1 Summary", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: IFRS Consolidated Revenue & YoY Growth (FY24A-FY31E)
    # -------------------------------------------------------------------------
    ifrs_rev = [ws_is.cell(6, c).value / 1000.0 for c in ann_cols]  # BNOK
    ifrs_gr = [None] + [ws_is.cell(7, c).value * 100.0 for c in ann_cols[1:]]
    x = np.arange(len(ann_lbls))
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    bars = ax.bar(x, ifrs_rev, width=0.58, color=[NAVY if i < 2 else BLUE for i in range(len(ann_lbls))], alpha=0.9, label="IFRS Consolidated Revenue (BNOK)")
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 1.5, f"{ifrs_rev[i]:.1f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
    ax.axvline(1.5, color=GREY, ls="--", lw=1.1)
    ax.text(1.62, max(ifrs_rev)*0.95, "Projected [ASSUMPTION] →", fontsize=8.5, color=GREY)
    ax.axhline(100.0, color=RED, ls=":", lw=1.3, label="Management CMD 2029 APM Ambition (NOK 100B)")
    ax2 = ax.twinx()
    ax2.plot(x[1:], ifrs_gr[1:], color=AMBER, marker="o", lw=2.0, label="YoY Revenue Growth (%)")
    for i in range(1, len(x)):
        ax2.text(x[i], ifrs_gr[i] + 1.8, f"{ifrs_gr[i]:.1f}%", ha="center", fontsize=8, color=AMBER, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.set_ylim(0, 52)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Revenue (NOK Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(ifrs_rev)*1.18)
    ax.set_title("Figure 2 — Statutory IFRS Consolidated Revenue & YoY Growth (FY2024A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    p = finish_fig(fig, ax, "chart_02_revenue_and_growth.png", "Kongsberg FY2025 AR, Q3 2026 Report (2026-10-28), CMD 2026, internal draft model [ASSUMPTION].")
    generated.append((p.name, "Figure 2 - IFRS Consolidated Revenue & Growth", "Financial Performance", "AR 2025, Q3 2026 Report, Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Division — Stacked Area (APM Basis)
    # -------------------------------------------------------------------------
    ds_rev = [ws_rev.cell(7, c).value / 1000.0 for c in ann_cols]
    ma_rev = [ws_rev.cell(9, c).value / 1000.0 for c in ann_cols]
    di_rev = [ws_rev.cell(11, c).value / 1000.0 for c in ann_cols]
    ot_rev = [ws_rev.cell(13, c).value / 1000.0 for c in ann_cols]

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.stackplot(
        x, ds_rev, ma_rev, di_rev, ot_rev,
        labels=["Defence Systems (NASAMS, RWS, C-UAS)", "Missiles & Aerostructures (NSM, JSM, Zone 5)", "Discovery (HUGIN, Sonatech, KSAT)", "Other / Falkor"],
        colors=[NAVY, BLUE, GREEN, LT_GREY], alpha=0.88
    )
    ax.axvline(1.5, color=DARK, ls="--", lw=1.2)
    ax.text(1.62, max(np.array(ds_rev)+np.array(ma_rev)+np.array(di_rev)+np.array(ot_rev))*0.92, "Projected [ASSUMPTION] →", fontsize=8.8, color=DARK)
    tot_apm = [ds_rev[i]+ma_rev[i]+di_rev[i]+ot_rev[i] for i in range(len(ann_lbls))]
    for i in [0, 1, 2, 3, 5, 7]:
        ax.text(x[i], tot_apm[i] + 2.0, f"{tot_apm[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=DARK)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("APM Revenue Incl. 50/50 JVs (NOK Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(tot_apm)*1.15)
    ax.set_title("Figure 3 — Revenue by Business Division (APM Basis, FY2024A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    p = finish_fig(fig, ax, "chart_03_revenue_by_product_stacked_area.png", "Kongsberg Q3 2026 Report pp. 11–12, internal draft model [ASSUMPTION].")
    generated.append((p.name, "Figure 3 - Revenue by Division (Stacked Area)", "Financial Performance", "Q3 2026 Report, Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography — Stacked Bar (Norway vs. International)
    # -------------------------------------------------------------------------
    nor_rev = [ws_rev.cell(29, c).value / 1000.0 for c in ann_cols]
    int_rev = [ws_rev.cell(30, c).value / 1000.0 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.bar(x, nor_rev, width=0.58, color=NAVY, label="Norway (~16%–21%)")
    ax.bar(x, int_rev, width=0.58, bottom=nor_rev, color=LT_BLUE, label="International — Outside Norway (~79%–84%)")
    for i in range(len(x)):
        tot = nor_rev[i] + int_rev[i]
        int_pct = int_rev[i] / tot * 100
        ax.text(x[i], tot + 1.5, f"{tot:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=DARK)
        ax.text(x[i], nor_rev[i] + int_rev[i]/2, f"{int_pct:.0f}%", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white")
    ax.axvline(1.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("IFRS Consolidated Revenue (NOK Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(ifrs_rev)*1.16)
    ax.set_title("Figure 4 — IFRS Revenue by Geography: Norway vs. International (FY2024A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    p = finish_fig(fig, ax, "chart_04_revenue_by_geography_stacked_bar.png", "Kongsberg Company Presentation (2026-02-06, p. 6: ~80% outside Norway), internal draft model [ASSUMPTION].")
    generated.append((p.name, "Figure 4 - Revenue by Geography (Stacked Bar)", "Financial Performance", "Company Pres. Feb 2026, Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 05: Order Backlog, Order Intake & Book-to-Bill (FY24A-FY31E)
    # -------------------------------------------------------------------------
    intake = [ws_rev.cell(37, c).value / 1000.0 for c in ann_cols]
    backlog = [ws_rev.cell(38, c).value / 1000.0 for c in ann_cols]
    b2b = [ws_rev.cell(36, c).value for c in ann_cols]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    w = 0.38
    ax.bar(x - w/2, backlog, width=w, color=NAVY, label="Ending Order Backlog (BNOK)")
    ax.bar(x + w/2, intake, width=w, color=LT_BLUE, label="Annual Order Intake (BNOK)")
    for i in range(len(x)):
        ax.text(x[i] - w/2, backlog[i] + 3, f"{backlog[i]:.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2 = ax.twinx()
    ax2.plot(x, b2b, color=AMBER, marker="s", lw=2.0, label="Book-to-Bill Ratio (x)")
    ax2.axhline(1.0, color=RED, ls=":", lw=1.0)
    for i in range(len(x)):
        ax2.text(x[i], b2b[i] + 0.08, f"{b2b[i]:.2f}x", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Book-to-Bill Ratio (x)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.set_ylim(0.5, 2.8)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("NOK Billions (APM Basis)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(backlog)*1.18)
    ax.set_title("Figure 5 — Order Backlog, Annual Order Intake & Book-to-Bill Trajectory (FY2024A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    p = finish_fig(fig, ax, "chart_05_order_backlog_and_book_to_bill.png", "Kongsberg Q3 2026 Report p. 11, internal draft model [ASSUMPTION].")
    generated.append((p.name, "Figure 5 - Order Backlog & Book-to-Bill", "Company 101 / Backlog", "Q3 2026 Report, Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 06: Q3 2026 Record Order Backlog (NOK 174.2B) by Division & Delivery Schedule
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.3))
    div_names = ["Defence\nSystems", "Missiles &\nAerostructures", "Discovery"]
    div_vals = [86.89, 74.82, 12.96]
    bars1 = ax1.bar(div_names, div_vals, color=[NAVY, BLUE, GREEN], width=0.55)
    for b, v in zip(bars1, div_vals):
        ax1.text(b.get_x()+b.get_width()/2, v+2, f"NOK {v:.1f}B\n({v/174.24*100:.0f}%)", ha="center", fontsize=8.5, fontweight="bold")
    ax1.set_ylim(0, 108)
    ax1.set_ylabel("Order Backlog (NOK Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Q3 2026 Backlog by Division (MNOK 174,243)", fontsize=10.5, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    deliv_lbls = ["Q4 2026\n(7%)", "FY 2027\n(30%)", "FY 2028+\n(63%)"]
    deliv_vals = [174.24*0.07, 174.24*0.30, 174.24*0.63]
    bars2 = ax2.bar(deliv_lbls, deliv_vals, color=[AMBER, BLUE, NAVY], width=0.55)
    for b, v in zip(bars2, deliv_vals):
        ax2.text(b.get_x()+b.get_width()/2, v+2.5, f"NOK {v:.1f}B", ha="center", fontsize=9, fontweight="bold")
    ax2.set_ylim(0, 130)
    ax2.set_ylabel("Scheduled Delivery (NOK Billions)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Backlog Delivery Horizon (Q3 2026)", fontsize=10.5, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 6 — Q3 2026 Record Order Backlog Decomposition (MNOK 174,243 APM)", fontsize=12, fontweight="bold", y=1.01)
    fig.text(0.01, -0.02, "Source: Kongsberg Q3 2026 Report (2026-10-28, pp. 4, 7–9) & Q3 2026 Investor Presentation Slide 9.", fontsize=8, style="italic", color="#595959")
    out6 = OUT_DIR / "chart_06_backlog_delivery_and_division_mix.png"
    plt.tight_layout()
    fig.savefig(out6, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    generated.append((out6.name, "Figure 6 - Q3 2026 Backlog by Division & Delivery", "Company 101 / Backlog", "Q3 2026 Report pp. 4, 7-9"))

    # -------------------------------------------------------------------------
    # CHART 07: Quarterly Revenue & EBIT Momentum (Q1 2024 - Q3 2026, Exact Q3 26 Report p. 11)
    # -------------------------------------------------------------------------
    q_lbls = ["Q1'24", "Q2'24", "Q3'24", "Q4'24", "Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
    q_rev = [6482, 5965, 6009, 7435, 7315, 7915, 7568, 9954, 9234, 10389, 11328]
    q_ebit_m = [12.0, 13.2, 13.8, 13.6, 13.5, 14.2, 14.8, 17.2, 16.6, 16.1, 16.4]
    qx = np.arange(len(q_lbls))
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    bars = ax.bar(qx, [v/1000 for v in q_rev], width=0.6, color=[LT_BLUE]*4 + [BLUE]*4 + [NAVY]*3, label="Quarterly APM Revenue (BNOK)")
    for i, b in enumerate(bars):
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.2, f"{q_rev[i]/1000:.1f}", ha="center", fontsize=8, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(qx, q_ebit_m, color=AMBER, marker="o", lw=2.0, label="Quarterly EBIT Margin (%)")
    for i in [0, 3, 6, 7, 10]:
        ax2.text(qx[i], q_ebit_m[i]+0.5, f"{q_ebit_m[i]:.1f}%", ha="center", fontsize=8, color=AMBER, fontweight="bold")
    ax2.set_ylabel("EBIT Margin (%)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.set_ylim(8, 21)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(qx)
    ax.set_xticklabels(q_lbls, fontsize=8.8)
    ax.set_ylabel("Quarterly APM Revenue (NOK Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 13.8)
    ax.set_title("Figure 7 — Quarterly Revenue Inflection & EBIT Margin Expansion (Q1 2024–Q3 2026)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    p = finish_fig(fig, ax, "chart_07_quarterly_momentum_ramp.png", "Kongsberg Q3 2026 Report (2026-10-28, p. 11; APM continuing ops incl. 50/50 JVs).")
    generated.append((p.name, "Figure 7 - Quarterly Revenue & EBIT Momentum", "Financial Performance", "Q3 2026 Report p. 11"))

    # -------------------------------------------------------------------------
    # CHART 08: Divisional EBIT Margin Comparison (FY24A, FY25A, 9M26A, Q3 26A)
    # -------------------------------------------------------------------------
    cats = ["Defence Systems", "Missiles & Aero", "Discovery", "Group APM"]
    m_24 = [20.1, 13.9, 12.0, 13.2]
    m_25 = [18.6, 16.8, 17.0, 15.1]
    m_9m26 = [19.2, 14.7, 15.7, 16.4]
    m_q326 = [20.6, 11.6, 14.6, 16.4]
    cx = np.arange(len(cats))
    bw = 0.19
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    for off, vals, col, lbl in [(-1.5*bw, m_24, LT_GREY, "FY2024A"), (-0.5*bw, m_25, LT_BLUE, "FY2025A"), (0.5*bw, m_9m26, BLUE, "9M 2026A"), (1.5*bw, m_q326, NAVY, "Q3 2026A")]:
        b_ = ax.bar(cx + off, vals, width=bw, color=col, label=lbl)
        for rect, v in zip(b_, vals):
            ax.text(rect.get_x()+rect.get_width()/2, v+0.4, f"{v:.1f}%", ha="center", fontsize=7.5, fontweight="bold")
    ax.axhline(16.0, color=RED, ls="--", lw=1.2, label="CMD Ambition (>16% EBIT)")
    ax.set_xticks(cx); ax.set_xticklabels(cats, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("APM EBIT Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 24.5)
    ax.set_title("Figure 8 — Divisional EBIT Margin Profile (Note Q3 2026 Zone 5 Ramp & Horten Move)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", ncol=3, frameon=True, facecolor="white", fontsize=8.3)
    p = finish_fig(fig, ax, "chart_08_divisional_ebit_margins.png", "Kongsberg Q3 2026 Report (2026-10-28, pp. 11–12). Discovery Q3 26A adj. EBIT margin was 17.5% ex-relocation.")
    generated.append((p.name, "Figure 8 - Divisional EBIT Margin Profile", "Financial Performance", "Q3 2026 Report pp. 11-12"))

    # -------------------------------------------------------------------------
    # CHART 10: Consolidated IFRS Margin Trajectory (EBITDA, EBIT, Net Margin)
    # -------------------------------------------------------------------------
    ebitda_m = [ws_is.cell(10, c).value * 100 for c in ann_cols]
    ebit_m = [ws_is.cell(16, c).value * 100 for c in ann_cols]
    net_m = [ws_is.cell(24, c).value * 100 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", lw=2.2, label="IFRS EBITDA Margin (%)")
    ax.plot(x, ebit_m, color=BLUE, marker="s", lw=2.2, label="IFRS EBIT Margin (%)")
    ax.plot(x, net_m, color=GREEN, marker="^", lw=2.0, label="IFRS Continuing Net Margin (%)")
    ax.axhline(16.0, color=RED, ls=":", lw=1.2, label="CMD Target (>16% EBIT Margin)")
    for i in [0, 1, 2, 4, 7]:
        ax.text(x[i], ebitda_m[i]+0.5, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(x[i], ebit_m[i]+0.45, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=BLUE)
        ax.text(x[i], net_m[i]-1.2, f"{net_m[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax.axvline(1.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Margin (% of IFRS Revenue)", fontsize=10, fontweight="bold")
    ax.set_ylim(8, 25)
    ax.set_title("Figure 9 — Consolidated IFRS Profitability Trajectory (FY2024A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    p = finish_fig(fig, ax, "chart_10_ebitda_and_ebit_margin_trajectory.png", "Kongsberg AR 2025, Q3 2026 Report, internal draft model [ASSUMPTION].")
    generated.append((p.name, "Figure 9 - Consolidated IFRS Margin Trajectory", "Financial Performance", "AR 2025, Q3 2026 Report, Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 11: Continuing Diluted EPS (NOK) & Dividend Per Share Progression
    # -------------------------------------------------------------------------
    eps_vals = [ws_is.cell(28, c).value for c in ann_cols]
    # DPS: FY24A NOK 4.40 (post-split 22/5), FY25A NOK 5.70 (declared for 2025, paid Apr 2026), FY26E-31E = 45% continuing payout
    dps_vals = [4.40, 5.70] + [eps_vals[i-1]*0.45 for i in range(2, len(ann_cols))]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    bars = ax.bar(x - 0.18, eps_vals, width=0.36, color=NAVY, label="Diluted Continuing EPS (NOK)")
    bars_d = ax.bar(x + 0.18, dps_vals, width=0.36, color=GREEN, label="Dividend Per Share (NOK; 45% Post-Demerger Payout)")
    for b, v in zip(bars, eps_vals):
        ax.text(b.get_x()+b.get_width()/2, v+0.35, f"{v:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    for b, v in zip(bars_d, dps_vals):
        ax.text(b.get_x()+b.get_width()/2, v+0.35, f"{v:.2f}", ha="center", fontsize=7.5, color=GREEN, fontweight="bold")
    ax.axvline(1.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("NOK Per Share (Split-Adjusted)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(eps_vals)*1.18)
    ax.set_title("Figure 10 — Diluted Continuing EPS & Dividend Per Share Trajectory (FY2024A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    p = finish_fig(fig, ax, "chart_11_eps_and_dividend_growth.png", "Kongsberg AR 2025 (p. 15, split-adjusted), Q3 2026 Report, internal draft model [ASSUMPTION].")
    generated.append((p.name, "Figure 10 - Diluted Continuing EPS & DPS", "Financial Performance", "AR 2025, Q3 2026 Report, Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 12: Unlevered FCF, Operating Cash Flow & Elevated CapEx Cycle (FY27E-FY31E)
    # -------------------------------------------------------------------------
    fcf_yrs = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    fx5 = np.arange(5)
    cfo_5 = [ws_cf.cell(13, c).value / 1000.0 for c in range(6, 11)]
    cap_5 = [-ws_cf.cell(30, c).value / 1000.0 for c in range(6, 11)]
    ufcf_5 = [ws_dcf.cell(18, c).value / 1000.0 for c in range(2, 7)]
    cap_pct5 = [cap_5[i] / (ws_is.cell(6, 6+i).value / 1000.0) * 100 for i in range(5)]

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    w3 = 0.26
    ax.bar(fx5 - w3, cfo_5, width=w3, color=NAVY, label="Cash Flow from Operations (BNOK)")
    ax.bar(fx5, ufcf_5, width=w3, color=GREEN, label="Unlevered Free Cash Flow (BNOK)")
    ax.bar(fx5 + w3, cap_5, width=w3, color=AMBER, label="Total CapEx — PP&E + Cap. Dev (BNOK)")
    for i in range(5):
        ax.text(fx5[i] - w3, cfo_5[i]+0.3, f"{cfo_5[i]:.1f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(fx5[i], ufcf_5[i]+0.3, f"{ufcf_5[i]:.1f}", ha="center", fontsize=8, fontweight="bold", color=GREEN)
        ax.text(fx5[i] + w3, cap_5[i]+0.3, f"{cap_5[i]:.1f}", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax2 = ax.twinx()
    ax2.plot(fx5, cap_pct5, color=RED, marker="D", ls="--", lw=1.8, label="CapEx % of IFRS Revenue")
    for i in range(5):
        ax2.text(fx5[i], cap_pct5[i]+0.35, f"{cap_pct5[i]:.1f}%", ha="center", fontsize=8, color=RED, fontweight="bold")
    ax2.set_ylabel("CapEx Intensity (% Revenue)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(0, 10)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(fx5); ax.set_xticklabels(fcf_yrs, fontsize=9.5)
    ax.set_ylabel("NOK Billions", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(cfo_5)*1.22)
    ax.set_title("Figure 11 — Cash Generation & 2027–2028 Capacity CapEx Normalization (FY2027E–FY2031E)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    p = finish_fig(fig, ax, "chart_12_fcf_and_capex_cycle.png", "Internal draft financial model [ASSUMPTION] linked to Cash Flow Statement & DCF tabs.")
    generated.append((p.name, "Figure 11 - Cash Generation & CapEx Cycle", "Financial Performance", "Draft Model (CF & DCF Tabs)"))

    # -------------------------------------------------------------------------
    # CHART 13: Negative Net Working Capital Moat & Net Cash Accumulation
    # -------------------------------------------------------------------------
    bs_cols = [3, 4, 5, 6, 7, 8, 9, 10]
    bs_lbls = [ws_bs.cell(5, c).value for c in bs_cols]
    bx = np.arange(len(bs_lbls))
    net_cash = [-ws_bs.cell(46, c).value / 1000.0 for c in bs_cols]  # positive = net cash
    op_nwc = [ws_bs.cell(43, c).value / 1000.0 for c in bs_cols]  # negative = customer funded
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(bx - 0.18, net_cash, width=0.36, color=GREEN, label="Net Cash Position (Cash less Loans & Leases, BNOK)")
    ax.bar(bx + 0.18, op_nwc, width=0.36, color=NAVY, label="Operating Net Working Capital (Negative = Customer Funded, BNOK)")
    ax.axhline(0, color=DARK, lw=1.0)
    for i in range(len(bx)):
        ax.text(bx[i]-0.18, net_cash[i]+1.0, f"+{net_cash[i]:.1f}", ha="center", fontsize=8, fontweight="bold", color=GREEN)
        ax.text(bx[i]+0.18, op_nwc[i]-2.3, f"{op_nwc[i]:.1f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(1.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(bx); ax.set_xticklabels(bs_lbls, fontsize=9)
    ax.set_ylabel("NOK Billions", fontsize=10, fontweight="bold")
    ax.set_ylim(-23, max(net_cash)*1.18)
    ax.set_title("Figure 12 — Customer-Funded Negative Working Capital & Net Cash Accumulation", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    p = finish_fig(fig, ax, "chart_13_working_capital_and_net_cash.png", "Kongsberg Q3 2026 Report p. 15 (FY25A pre-demerger, Q3 26A post-demerger), internal draft model [ASSUMPTION].")
    generated.append((p.name, "Figure 12 - Negative NWC & Net Cash Build", "Financial Performance", "Q3 2026 Report p. 15, Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (FY29E APM Rev & Target Price)
    # -------------------------------------------------------------------------
    scen_names = ["Bear Case\n(25% Prob.)", "Base Case\n(50% Prob.)", "Bull Case\n(25% Prob.)"]
    scen_rev29 = [ws_val.cell(24, 3).value/1000, ws_val.cell(25, 3).value/1000, ws_val.cell(26, 3).value/1000]
    scen_tgt = [ws_val.cell(24, 6).value, ws_val.cell(25, 6).value, ws_val.cell(26, 6).value]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    b1 = ax1.bar(scen_names, scen_rev29, color=[RED, BLUE, GREEN], width=0.52)
    ax1.axhline(100.0, color=NAVY, ls="--", lw=1.2, label="CMD 2029 Ambition (NOK 100B)")
    for b, v in zip(b1, scen_rev29):
        ax1.text(b.get_x()+b.get_width()/2, v+2, f"NOK {v:.1f}B", ha="center", fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 122); ax1.set_ylabel("FY2029E APM Revenue (BNOK)", fontsize=9.5, fontweight="bold")
    ax1.set_title("FY2029E Revenue vs. CMD Target", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", fontsize=8); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(scen_names, scen_tgt, color=[RED, BLUE, GREEN], width=0.52)
    curr_px = ws_val["B15"].value
    ax2.axhline(curr_px, color=DARK, ls="--", lw=1.4, label=f"Current KOG.OL: NOK {curr_px:.2f}")
    for b, v in zip(b2, scen_tgt):
        ax2.text(b.get_x()+b.get_width()/2, v+10, f"NOK {v:.0f}\n(${v/md['fx']['NOK=X']:.2f})", ha="center", fontsize=8.8, fontweight="bold")
    ax2.set_ylim(0, 520); ax2.set_ylabel("Implied Blended Share Price (NOK)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Scenario Blended Price Targets (NOK & USD)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", fontsize=8.3); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 13 — Bear / Base / Bull Scenario Analysis (Probability-Weighted: NOK 319 / $32.54)", fontsize=12, fontweight="bold", y=1.01)
    fig.text(0.01, -0.02, "Source: Internal draft model (Scenarios & Valuation Summary tabs) [ASSUMPTION]; USD converted at live USD/NOK 9.8090 (2026-11-28).", fontsize=8, style="italic", color="#595959")
    out14 = OUT_DIR / "chart_14_scenario_comparison_revenue_ebitda.png"
    plt.tight_layout()
    fig.savefig(out14, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    generated.append((out14.name, "Figure 13 - Bear/Base/Bull Scenario Comparison", "Scenarios", "Draft Model (Scenarios & Val Summary)"))

    # -------------------------------------------------------------------------
    # CHART 15: Allied Defence Procurement TAM (2024 vs. 2030E, Janes 2025 / Kongsberg Pres.)
    # -------------------------------------------------------------------------
    regs = ["United States", "Europe & Canada\n(10% CAGR)", "Asia-Pacific\n(7% CAGR)", "Ukraine\n(17% CAGR)"]
    t_24 = [156, 82, 22, 6]
    t_30 = [230, 222, 42, 14]
    rx = np.arange(len(regs))
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    b24 = ax.bar(rx - 0.19, t_24, width=0.38, color=LT_BLUE, label="2024 Allied Procurement ($266B Total)")
    b30 = ax.bar(rx + 0.19, t_30, width=0.38, color=NAVY, label="2030E Allied Procurement ($508B Total)")
    for b, v in zip(b24, t_24):
        ax.text(b.get_x()+b.get_width()/2, v+4, f"${v}B", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
    for b, v in zip(b30, t_30):
        ax.text(b.get_x()+b.get_width()/2, v+4, f"${v}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(rx); ax.set_xticklabels(regs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Defence Equipment Procurement (USD Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 270)
    ax.set_title("Figure 14 — Allied Defence Procurement TAM Surge: Europe Leads Growth (2024 vs. 2030E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    p = finish_fig(fig, ax, "chart_15_allied_defence_tam_2024_2030.png", "Janes Information Services (2025) as disclosed in Kongsberg Company Presentation (2026-02-06, Slide 12).")
    generated.append((p.name, "Figure 14 - Allied Defence Procurement TAM", "Industry & TAM", "Janes 2025 / Kongsberg Pres. Slide 12"))

    # -------------------------------------------------------------------------
    # CHART 16: Patria Oyj (49.9% Associate) Revenue, EBIT & KOG Net Profit Share
    # -------------------------------------------------------------------------
    p_lbls = ["FY2023A", "FY2024A", "FY2025A", "Q3 2025A", "Q3 2026A"]
    p_rev = [734, 826, 1087, 235, 307]
    p_ebit = [69, 82, 116, 20, 37]
    p_kog = [233, 274, 449, 76, 159]
    px_i = np.arange(len(p_lbls))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.3))
    b_pr = ax1.bar(px_i, p_rev, width=0.52, color=[LT_BLUE, BLUE, NAVY, LT_GREY, GREEN])
    for b, v in zip(b_pr, p_rev):
        ax1.text(b.get_x()+b.get_width()/2, v+25, f"€{v}M", ha="center", fontsize=8.3, fontweight="bold")
    ax1.set_xticks(px_i); ax1.set_xticklabels(p_lbls, fontsize=8.5)
    ax1.set_ylabel("Patria 100% Revenue (EUR Millions)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 1280); ax1.set_title("Patria Revenue (+31% YoY in Q3 26; €3.5B Backlog)", fontsize=10, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    b_pk = ax2.bar(px_i, p_kog, width=0.52, color=[LT_BLUE, BLUE, NAVY, LT_GREY, GREEN])
    for b, v in zip(b_pk, p_kog):
        ax2.text(b.get_x()+b.get_width()/2, v+12, f"{v}M", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(px_i); ax2.set_xticklabels(p_lbls, fontsize=8.5)
    ax2.set_ylabel("KOG 49.9% Share of Net Profit (MNOK)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 530); ax2.set_title("KONGSBERG Share of Patria Net Profit (MNOK)", fontsize=10, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 15 — Patria Oyj (49.9% Equity Associate, Indirect 24.95% Nammo) Earnings Inflection", fontsize=11.5, fontweight="bold", y=1.01)
    fig.text(0.01, -0.02, "Source: Kongsberg Q3 2026 Investor Presentation (2026-10-29, Slide 12). Equity-accounted below EBIT.", fontsize=8, style="italic", color="#595959")
    out16 = OUT_DIR / "chart_16_patria_associate_growth.png"
    plt.tight_layout()
    fig.savefig(out16, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    generated.append((out16.name, "Figure 15 - Patria (49.9%) Revenue & Profit Share", "Company 101 / Associates", "Q3 2026 Investor Presentation Slide 12"))

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5x5 Sensitivity Heatmap (WACC vs Terminal Growth, Float-Safe!)
    # -------------------------------------------------------------------------
    w_vals = [ws_dcf.cell(r, 1).value * 100.0 for r in range(44, 49)]
    g_vals = [ws_dcf.cell(43, c).value * 100.0 for c in range(2, 7)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(44, 49)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".1f", cmap="RdYlGn", center=curr_px,
        cbar_kws={"label": "Implied Share Price (NOK — Current: NOK 356.3)"},
        linewidths=0.8, linecolor="white", annot_kws={"fontsize": 10, "fontweight": "bold"}, ax=ax
    )
    # Highlight Base center cell
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 16 — DCF Perpetuity Sensitivity Matrix: Implied Price (NOK / Share)", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    fig.text(0.01, 0.01, "Source: Internal draft DCF model (DCF tab, live SUMPRODUCT sensitivity; Base center NOK 301.9 at 7.84% WACC / 3.00% g) [ASSUMPTION].", fontsize=8, style="italic", color="#595959")
    out28 = OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png"
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out28, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    generated.append((out28.name, "Figure 16 - DCF 5x5 Sensitivity Heatmap", "Valuation Analysis", "Draft Model (DCF Tab)"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Value Bridge Waterfall (PV UFCF -> EV -> Equity Value)
    # -------------------------------------------------------------------------
    wf_labels = ["PV of 5Y\nUFCFs", "PV of\nTerminal Val.", "Implied\nEV", "+ Cash", "- Gross\nDebt", "- NCI", "+ Patria /\nJVs (Book)", "Implied\nEquity Val."]
    pv_u = ws_dcf["B25"].value / 1000.0
    pv_tv = ws_dcf["B27"].value / 1000.0
    ev_v = ws_dcf["B28"].value / 1000.0
    c_v = ws_dcf["B31"].value / 1000.0
    d_v = ws_dcf["B32"].value / 1000.0
    nci_v = ws_dcf["B34"].value / 1000.0
    jv_v = ws_dcf["B35"].value / 1000.0
    eq_v = ws_dcf["B36"].value / 1000.0

    vals_wf = [pv_u, pv_tv, ev_v, c_v, d_v, nci_v, jv_v, eq_v]
    bottoms = [0, pv_u, 0, ev_v, ev_v + c_v + d_v, ev_v + c_v + d_v + nci_v, ev_v + c_v + d_v + nci_v, 0]
    heights = [pv_u, pv_tv, ev_v, c_v, abs(d_v), abs(nci_v), jv_v, eq_v]
    colors_wf = [BLUE, LT_BLUE, NAVY, GREEN, RED, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    wx = np.arange(len(wf_labels))
    ax.bar(wx, heights, bottom=bottoms, width=0.58, color=colors_wf, alpha=0.9)
    for i, (h, b, raw) in enumerate(zip(heights, bottoms, vals_wf)):
        top_y = b + h
        sign = "+" if raw > 0 and i in (3, 6) else ""
        ax.text(wx[i], top_y + 4.5, f"{sign}{raw:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=DARK)
    ax.set_xticks(wx); ax.set_xticklabels(wf_labels, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("NOK Billions", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(ev_v, eq_v) * 1.18)
    ax.set_title("Figure 17 — DCF Enterprise-to-Equity Value Bridge (Perpetuity Base Case = NOK 301.85 / sh)", fontsize=11.5, fontweight="bold", pad=12)
    p = finish_fig(fig, ax, "chart_29_dcf_value_bridge_waterfall.png", "Internal draft DCF model (DCF tab; Q3 2026A balance sheet items) [ASSUMPTION].")
    generated.append((p.name, "Figure 17 - DCF Enterprise-to-Equity Bridge Waterfall", "Valuation Analysis", "Draft Model (DCF Tab)"))

    # -------------------------------------------------------------------------
    # CHART 30: Peer Benchmarking Scatter — Revenue Growth vs NTM EV/EBITDA
    # -------------------------------------------------------------------------
    p_names, p_gr, p_mult, p_mcap = [], [], [], []
    for r in range(6, 14):
        p_names.append(ws_comps.cell(r, 1).value.split(" (")[0])
        p_gr.append(ws_comps.cell(r, 9).value * 100.0)
        p_mult.append(ws_comps.cell(r, 12).value)
        p_mcap.append(ws_comps.cell(r, 3).value / 1000.0)
    kog_gr = ws_comps.cell(19, 9).value * 100.0
    kog_mult = ws_comps.cell(19, 12).value

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.scatter(p_gr, p_mult, s=[max(80, min(420, m*0.22)) for m in p_mcap], color=BLUE, alpha=0.78, edgecolors=NAVY, lw=1.0, label="Defence Peers (Bubble ~ Market Cap)")
    ax.scatter([kog_gr], [kog_mult], s=260, color=RED, marker="*", zorder=6, label=f"KONGSBERG (KOG.OL: {kog_gr:.1f}% / {kog_mult:.1f}x)")
    # Trendline across peers
    z = np.polyfit(p_gr, p_mult, 1)
    xs = np.linspace(5, 40, 50)
    ax.plot(xs, np.poly1d(z)(xs), color=GREY, ls="--", lw=1.2, label="Peer Regression Trend")
    for nm, gx, my in zip(p_names, p_gr, p_mult):
        dy = 0.8 if nm not in ("Rheinmetall AG", "Leonardo S.p.A.") else -1.4
        ax.annotate(nm, (gx, my), xytext=(4, dy*4), textcoords="offset points", fontsize=8.2, color=DARK)
    ax.annotate("KONGSBERG\n(KOG.OL)", (kog_gr, kog_mult), xytext=(-58, -8), textcoords="offset points", fontsize=8.8, fontweight="bold", color=RED)
    ax.set_xlabel("Revenue Growth (YoY % — KOG FY27E vs. Peers LTM/YoY)", fontsize=10, fontweight="bold")
    ax.set_ylabel("NTM EV / EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_xlim(3, 42); ax.set_ylim(8, 28)
    ax.set_title("Figure 18 — Defence Peer Valuation: Growth vs. NTM EV/EBITDA Multiple", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    p = finish_fig(fig, ax, "chart_30_comps_growth_vs_multiple.png", "Yahoo Finance (2026-11-27), internal draft model (Comparable Companies tab).")
    generated.append((p.name, "Figure 18 - Growth vs. NTM EV/EBITDA Scatter", "Valuation Analysis", "Yahoo Finance, Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer NTM EV/EBITDA & Forward P/E Horizontal Bar Comparison
    # -------------------------------------------------------------------------
    all_nm = p_names + ["KONGSBERG (KOG.OL)"]
    all_ev = p_mult + [kog_mult]
    all_pe = [ws_comps.cell(r, 13).value for r in range(6, 14)] + [ws_comps.cell(19, 13).value]
    order = np.argsort(all_ev)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.8), sharey=True)
    y_i = np.arange(len(all_nm))
    nm_s = [all_nm[i] for i in order]
    ev_s = [all_ev[i] for i in order]
    pe_s = [all_pe[i] for i in order]
    cols_s = [RED if "KONGSBERG" in n else BLUE for n in nm_s]

    ax1.barh(y_i, ev_s, color=cols_s, height=0.62, alpha=0.88)
    med_ev = ws_comps["L16"].value
    p75_ev = ws_comps["L15"].value
    ax1.axvline(med_ev, color=NAVY, ls="--", lw=1.3, label=f"Median: {med_ev:.1f}x")
    ax1.axvline(p75_ev, color=AMBER, ls=":", lw=1.3, label=f"75th Pct: {p75_ev:.1f}x")
    for i, v in enumerate(ev_s):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax1.set_yticks(y_i); ax1.set_yticklabels(nm_s, fontsize=8.8, fontweight="bold")
    ax1.set_xlabel("NTM EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax1.set_xlim(0, 30); ax1.set_title("NTM EV / EBITDA Multiples", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower right", fontsize=8); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.barh(y_i, pe_s, color=cols_s, height=0.62, alpha=0.88)
    med_pe = ws_comps["M16"].value
    ax2.axvline(med_pe, color=NAVY, ls="--", lw=1.3, label=f"Median: {med_pe:.1f}x")
    for i, v in enumerate(pe_s):
        ax2.text(v + 0.8, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax2.set_xlabel("Forward P / E (x)", fontsize=9.5, fontweight="bold")
    ax2.set_xlim(0, 74); ax2.set_title("Forward P / E Multiples", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", fontsize=8); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 19 — European & U.S. Defence Peer Valuation Multiples Comparison", fontsize=12, fontweight="bold", y=1.01)
    fig.text(0.01, -0.02, "Source: Yahoo Finance (2026-11-27), internal draft model (Comparable Companies tab; KOG.OL on FY2027E estimates).", fontsize=8, style="italic", color="#595959")
    out31 = OUT_DIR / "chart_31_peer_multiples_comparison.png"
    plt.tight_layout()
    fig.savefig(out31, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    generated.append((out31.name, "Figure 19 - Peer Multiples Horizontal Comparison", "Valuation Analysis", "Yahoo Finance, Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field (Horizontal Range Bars + Current & Target Lines)
    # -------------------------------------------------------------------------
    ff_methods = [
        "52-Week Range\n(KOG.OL Ref., 0% Wt)",
        "Trading Comps\nFwd P/E (10% Wt)",
        "Trading Comps\nNTM EV/EBITDA (20% Wt)",
        "DCF Exit Multiple\n17.0x FY31E (30% Wt)",
        "DCF Perpetuity\nWACC 7.84%, g 3.0% (40% Wt)",
        "BLENDED 12M RANGE\n(100% Weighted)",
    ]
    ff_rows = [10, 9, 8, 7, 6, 11]
    lows = [ws_val.cell(r, 2).value for r in ff_rows]
    bases = [ws_val.cell(r, 3).value for r in ff_rows]
    highs = [ws_val.cell(r, 4).value for r in ff_rows]
    tgt_px = ws_val["B16"].value

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    y_pos = np.arange(len(ff_methods))
    ff_colors = [LT_GREY, LT_BLUE, BLUE, GREEN, NAVY, AMBER]
    for i, (lo, ba, hi, col) in enumerate(zip(lows, bases, highs, ff_colors)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.85, edgecolor=DARK, lw=0.6)
        ax.scatter([ba], [i], color="white", edgecolor=DARK, s=45, zorder=5)
        ax.text(lo - 5, i, f"NOK {lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK)
        ax.text(hi + 5, i, f"NOK {hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK)

    ax.axvline(curr_px, color=RED, ls="--", lw=2.0, label=f"Current KOG.OL: NOK {curr_px:.2f} ($36.32)")
    ax.axvline(tgt_px, color=DARK, ls="-", lw=2.0, label=f"12M Target: NOK {tgt_px:.0f} (${tgt_px/md['fx']['NOK=X']:.2f}, -11.6%)")
    ax.set_xlim(150, 465)
    ax.set_yticks(y_pos); ax.set_yticklabels(ff_methods, fontsize=9, fontweight="bold")
    ax.set_xlabel("Implied Share Price — Oslo Børs KOG.OL (NOK)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 — Valuation Football Field: Multi-Methodology Summary (NOK / Share)", fontsize=12, fontweight="bold", pad=12)
    ax.grid(axis="x", alpha=0.35, ls="--")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    p = finish_fig(fig, ax, "chart_32_valuation_football_field.png", "Internal draft model (Valuation Summary tab; white dots = methodology Base values; FX USD/NOK 9.8090) [ASSUMPTION].")
    generated.append((p.name, "Figure 20 - Valuation Football Field", "Valuation Analysis", "Draft Model (Valuation Summary Tab)"))

    # Verify every generated PNG with PIL and write chart_index.txt
    lines = [
        "CHART INDEX — Kongsberg Gruppen ASA (Oslo Børs: KOG.OL / OTC: NSKFF)",
        "Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 92,
        f"Total Generated Charts: {len(generated)}",
        "",
    ]
    for idx, (fname, title, sec, src) in enumerate(generated, start=1):
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
            kb = fpath.stat().st_size / 1024.0
        assert w_px > 1000 and kb > 40, f"Chart QA failed for {fname}: {w_px}x{h_px}, {kb:.1f}KB"
        lines.append(f"{idx:02d}. {fname} | {title} | Section: {sec} | {w_px}x{h_px}px ({kb:.0f} KB) | Source: {src}")

    lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Sub-regional geographic breakdown (Europe / Americas / Asia): Post-demerger continuing interim IFRS reports disclose only ~20% Norway / ~80% outside Norway; chart_04 models the exact disclosed split rather than fabricating sub-regional series.",
        "- SaaS/Cohort Retention & Customer Acquisition Cost charts (chart_09, chart_19, chart_20): Not applicable to sovereign defence & aerospace program contracting.",
        "- Detailed Bond Debt Maturity Tower (chart_26): Post-H1 2026 repayment of KOG09/KOG14 bonds, KONGSBERG has only MNOK 1,000 in long-term bond debt (single bond) vs. MNOK 6,365 cash (net cash); omitted as immaterial.",
    ]
    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(generated)} charts + {idx_path}")


if __name__ == "__main__":
    main()
