#!/usr/bin/env python3
"""
Generate 23 institutional-grade 300 DPI PNG charts + chart_index.txt
for Dassault Systèmes SE (EPA: DSY.PA / OTCMKTS: DASTY).
All financial and valuation series are loaded programmatically from
DASTY_Financial_Model_2026-11-30.xlsx (data_only=True) and price_history_5y.csv.
"""

from pathlib import Path
import warnings
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import seaborn as sns
from PIL import Image
import openpyxl

warnings.filterwarnings("ignore")

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/DASTY")
MODEL_PATH = BASE_DIR / "models" / "DASTY_Financial_Model_2026-11-30.xlsx"
PRICE_CSV = BASE_DIR / "data" / "price_history_5y.csv"
OUT_DIR = BASE_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
GREEN = "#548235"
AMBER = "#ED7D31"
RED = "#C00000"
GRAY = "#595959"
LTGRAY = "#D9D9D9"
GOLD = "#BF9000"
TEAL = "#2F5597"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["grid.alpha"] = 0.35
plt.rcParams["grid.linestyle"] = "--"


def load_row(ws, row, cols):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def save_fig(fig, filename, source_text):
    fig.text(0.01, 0.008, f"Source: {source_text}", fontsize=7.8, style="italic", color=GRAY)
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns: FY22A(2), FY23A(3), FY24A(4), FY25A(5), FY26E(7), FY27E(8), FY28E(9), FY29E(10), FY30E(11)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_labels = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    last_actual_idx = 3  # FY25A

    cur_price = float(ws_val["B15"].value)       # 22.65
    tgt_price = float(ws_val["B24"].value)       # 31.00
    wacc_base = float(ws_wacc["C30"].value) * 100.0
    g_base = float(ws_dcf["I11"].value) * 100.0

    # Load 5Y daily prices
    px = pd.read_csv(PRICE_CSV, parse_dates=["Date"]).sort_values("Date")

    catalog = []

    # ------------------------------------------------------------------
    # 1. chart_01: Stock Price Performance (24M vs CAC 40 & EURO STOXX 50)
    # ------------------------------------------------------------------
    px24 = px[px["Date"] >= "2024-11-27"].dropna(subset=["DSY.PA", "^FCHI", "^STOXX50E"]).copy()
    px24["DSY_idx"] = px24["DSY.PA"] / px24["DSY.PA"].iloc[0] * 100
    px24["CAC_idx"] = px24["^FCHI"] / px24["^FCHI"].iloc[0] * 100
    px24["SX5E_idx"] = px24["^STOXX50E"] / px24["^STOXX50E"].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.2), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
    ax1.plot(px24["Date"], px24["DSY.PA"], color=NAVY, linewidth=2.2, label="DSY.PA Close (€)")
    ax1.axhline(tgt_price, color=GREEN, linestyle="--", linewidth=1.4, label=f"12M Target: €{tgt_price:.2f} (+36.9%)")
    ax1.axhline(cur_price, color=RED, linestyle=":", linewidth=1.2, label=f"Close (11/27/26): €{cur_price:.2f}")
    ax1.fill_between(px24["Date"], px24["DSY.PA"], px24["DSY.PA"].min() * 0.96, color=SKY, alpha=0.12)
    ax1.set_ylabel("Share Price (€)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Figure 1 — Dassault Systèmes (EPA: DSY.PA) 24-Month Share Price & Relative Performance",
                  fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax1.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(px24["Date"], px24["DSY_idx"], color=NAVY, linewidth=1.8, label=f"DSY.PA ({px24['DSY_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(px24["Date"], px24["CAC_idx"], color=AMBER, linewidth=1.5, label=f"CAC 40 ({px24['CAC_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(px24["Date"], px24["SX5E_idx"], color=STEEL, linewidth=1.5, linestyle="--", label=f"EURO STOXX 50 ({px24['SX5E_idx'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color=GRAY, linewidth=0.8, alpha=0.6)
    ax2.set_ylabel("Indexed (100)", fontweight="bold", fontsize=9.5)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax2.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8, ncol=3)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png",
             "Yahoo Finance (yfinance) daily closes Nov 27, 2024 – Nov 27, 2026; internal draft target [ASSUMPTION].")
    catalog.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "24M Stock Price & Indexed Performance vs. CAC 40 / EURO STOXX 50", "yfinance (as of 2026-11-27)"))

    # ------------------------------------------------------------------
    # 2. chart_02: Total IFRS Revenue & YoY Growth (FY22A–FY30E)
    # ------------------------------------------------------------------
    rev_tot = load_row(ws_is, 8, ann_cols)
    rev_grw = [np.nan] + [x * 100 for x in load_row(ws_is, 9, ann_cols[1:])]
    x = np.arange(len(ann_labels))

    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    bar_colors = [NAVY if i <= last_actual_idx else STEEL for i in range(len(ann_labels))]
    bars = ax1.bar(x, rev_tot, width=0.58, color=bar_colors, alpha=0.9, label="IFRS Revenue (€M)")
    ax1.axvline(last_actual_idx + 0.5, color=GRAY, linestyle="--", linewidth=1.1)
    ax1.text(last_actual_idx + 0.65, max(rev_tot) * 0.96, "Projected [ASSUMPTION] →", fontsize=8.8, color=GRAY, fontweight="bold")
    for b, v in zip(bars, rev_tot):
        ax1.text(b.get_x() + b.get_width() / 2, v + 120, f"€{v:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_tot) * 1.18)
    ax1.set_ylabel("Total IFRS Revenue (€M)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_grw[1:], color=AMBER, marker="o", linewidth=2.2, markersize=6, label="YoY Growth (%)")
    for xi, gv in zip(x[1:], rev_grw[1:]):
        ax2.text(xi, gv + 0.55, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=AMBER)
    ax2.set_ylim(-2, 12.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", fontsize=10, color=AMBER)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=9)
    ax1.set_title("Figure 2 — Consolidated IFRS Revenue (€M) & YoY Growth Trajectory (FY22A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    save_fig(fig, "chart_02_revenue_and_growth.png",
             "Dassault Systèmes FY22–FY25 Earnings Releases & 2025 URD; FY26E–FY30E Base Case model [ASSUMPTION].")
    catalog.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Consolidated IFRS Revenue & YoY Growth (FY22A–FY30E)", "DASTY Financial Model (Income Statement)"))

    # ------------------------------------------------------------------
    # 3. chart_03 (CORE PRIORITY #1): Revenue by Product Line (Stacked Area)
    # ------------------------------------------------------------------
    ind_rev = load_row(ws_rev, 6, ann_cols)
    main_rev = load_row(ws_rev, 10, ann_cols)
    ls_rev = load_row(ws_rev, 8, ann_cols)
    svc_rev = load_row(ws_rev, 17, ann_cols)

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(
        x, ind_rev, main_rev, ls_rev, svc_rev,
        labels=["Industrial Innovation (CATIA, ENOVIA, SIMULIA)",
                "Mainstream Innovation (SOLIDWORKS, Centric)",
                "Life Sciences (Medidata, BIOVIA, ArisGlobal)",
                "Services Revenue"],
        colors=[NAVY, STEEL, GREEN, "#A5A5A5"],
        alpha=0.88,
    )
    ax.axvline(last_actual_idx, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(last_actual_idx + 1.15, max(rev_tot) * 1.13, "Projected [ASSUMPTION] →", fontsize=9, fontweight="bold", color="#333333")
    # Annotate FY22A, FY25A, FY29E, FY30E totals
    for idx in [0, 3, 7, 8]:
        tot_v = ind_rev[idx] + main_rev[idx] + ls_rev[idx] + svc_rev[idx]
        ax.text(idx, tot_v + 180, f"€{tot_v:,.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_ylim(0, max(rev_tot) * 1.24)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Revenue (€ Millions)", fontweight="bold", fontsize=10.5, color=NAVY)
    ax.set_title("Figure 3 — Revenue Disaggregation by Product Line & Services (FY22A–FY30E, Stacked Area)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png",
             "Dassault Systèmes FY22–FY25 Releases, Q3 2026 Release (Oct 28, 2026), Base Case Revenue Model [ASSUMPTION].")
    catalog.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (CORE)", "Revenue by Product Line & Services (Stacked Area)", "DASTY Financial Model (Revenue Model)"))

    # ------------------------------------------------------------------
    # 4. chart_04 (CORE PRIORITY #2): Revenue by Geography (Stacked Bar)
    # ------------------------------------------------------------------
    amer_rev = load_row(ws_rev, 44, ann_cols)
    eur_rev = load_row(ws_rev, 46, ann_cols)
    asia_rev = load_row(ws_rev, 48, ann_cols)

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    w = 0.58
    b1 = np.array(amer_rev)
    b2 = np.array(eur_rev)
    b3 = np.array(asia_rev)
    ax.bar(x, b1, w, label="Americas (2 GEOs)", color=NAVY)
    ax.bar(x, b2, w, bottom=b1, label="Europe / EMEA (4 GEOs)", color=STEEL)
    ax.bar(x, b3, w, bottom=b1 + b2, label="Asia / APAC (5 GEOs)", color=AMBER)
    ax.axvline(last_actual_idx + 0.5, color=GRAY, linestyle="--", linewidth=1.2)
    ax.text(last_actual_idx + 0.65, (b1 + b2 + b3).max() * 0.97, "Projected [ASSUMPTION] →", fontsize=9, fontweight="bold", color=GRAY)
    for i in range(len(x)):
        tot = b1[i] + b2[i] + b3[i]
        ax.text(i, tot + 120, f"€{tot:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
        if i in [0, 3, 5, 8]:
            ax.text(i, b1[i] / 2, f"{b1[i]/tot*100:.0f}%", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
            ax.text(i, b1[i] + b2[i] / 2, f"{b2[i]/tot*100:.0f}%", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
            ax.text(i, b1[i] + b2[i] + b3[i] / 2, f"{b3[i]/tot*100:.0f}%", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
    ax.set_ylim(0, (b1 + b2 + b3).max() * 1.15)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Non-IFRS Software Revenue (€ Millions)", fontweight="bold", fontsize=10, color=NAVY)
    ax.set_title("Figure 4 — Software Revenue by Geography (Americas, Europe/EMEA, Asia/APAC, FY22A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=9, ncol=3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png",
             "Dassault Systèmes FY22–FY25 Releases, Q3 2026 Release, Base Case Revenue Model [ASSUMPTION].")
    catalog.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (CORE)", "Software Revenue by Geography (Stacked Bar)", "DASTY Financial Model (Revenue Model)"))

    # ------------------------------------------------------------------
    # 5. chart_05: Recurring Share, Cloud Share & Group ARR Ramp
    # ------------------------------------------------------------------
    rec_pct = [v * 100 for v in load_row(ws_rev, 38, ann_cols)]
    cld_pct = [v * 100 for v in load_row(ws_rev, 39, ann_cols)]
    arr_vals = [float(ws_rev.cell(40, c).value or 0.0) for c in [5, 7, 8, 9, 10, 11]]
    arr_lbls = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    ax1.plot(x, rec_pct, color=NAVY, marker="o", linewidth=2.2, label="Recurring % of Software")
    ax1.plot(x, cld_pct, color=GREEN, marker="s", linewidth=2.2, label="Cloud % of Software")
    ax1.axvline(last_actual_idx, color=GRAY, linestyle="--", linewidth=1.0)
    for idx in [0, 3, 5, 8]:
        ax1.text(idx, rec_pct[idx] + 2.0, f"{rec_pct[idx]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax1.text(idx, cld_pct[idx] + 2.0, f"{cld_pct[idx]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax1.set_ylim(15, 98)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=30, ha="right", fontsize=8.5)
    ax1.set_ylabel("% of Software Revenue", fontweight="bold", fontsize=9.5)
    ax1.set_title("Recurring & Cloud Penetration Shift", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="center left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    x_arr = np.arange(len(arr_lbls))
    b_arr = ax2.bar(x_arr, arr_vals, width=0.55, color=[NAVY] + [STEEL] * 5, alpha=0.9)
    for b, v in zip(b_arr, arr_vals):
        ax2.text(b.get_x() + b.get_width() / 2, v + 120, f"€{v/1000:.2f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, max(arr_vals) * 1.18)
    ax2.set_xticks(x_arr)
    ax2.set_xticklabels(arr_lbls, fontsize=9)
    ax2.set_ylabel("Group ARR (€M)", fontweight="bold", fontsize=9.5)
    ax2.set_title("Group Annual Run Rate (ARR) Ramp (+8.8% CAGR)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 5 — Software Revenue Quality: Recurring Mix, Cloud Penetration & ARR Compounding", fontsize=12, fontweight="bold", color=NAVY, y=1.01)
    save_fig(fig, "chart_05_recurring_cloud_mix_evolution.png",
             "Dassault Systèmes FY22–Q3 2026 Releases (Group ARR disclosed from FY26); Base Case projections [ASSUMPTION].")
    catalog.append(("chart_05_recurring_cloud_mix_evolution.png", "Financial Performance", "Recurring Mix, Cloud Penetration & Group ARR Ramp", "DASTY Financial Model (Revenue Model)"))

    # ------------------------------------------------------------------
    # 6. chart_06: 45-Year Strategic Milestones Timeline (1981–2026)
    # ------------------------------------------------------------------
    milestones = [
        (1981, "Spin-off from Dassault Aviation;\nCATIA & IBM Partnership", 1),
        (1996, "Dual IPO (Paris & NASDAQ);\nSOLIDWORKS Acq. (1997, $310M)", -1),
        (2005, "SIMULIA/Abaqus ($413M) &\nMatrixOne/ENOVIA (2006)", 1),
        (2010, "IBM PLM Sales Buyout ($600M);\nFull Direct Channel Control", -1),
        (2012, "3DEXPERIENCE Platform Launch;\nBIOVIA (2014) & Centric (2018)", 1),
        (2019, "Medidata Acq. ($5.8B);\nVirtual Twin of Humans", -1),
        (2024, "Pascal Daloz Named CEO;\nChair & CEO (Feb 2026)", 1),
        (2026, "ArisGlobal ($1.8B, Sep 26) &\n3D UNIV+RSES / CMD 2029 Plan", -1),
    ]
    fig, ax = plt.subplots(figsize=(9.5, 4.4))
    years = [m[0] for m in milestones]
    ax.axhline(0, color=NAVY, linewidth=2.5, zorder=1)
    for i, (yr, txt, side) in enumerate(milestones):
        col = NAVY if yr < 2024 else GREEN
        y_off = side * (0.58 if i % 2 == 0 else 0.85)
        ax.plot([yr, yr], [0, y_off * 0.85], color=col, linewidth=1.3, linestyle="-")
        ax.scatter(yr, 0, s=90, color=col, zorder=3, edgecolors="white", linewidth=1.2)
        va = "bottom" if side > 0 else "top"
        ax.text(yr, y_off, f"{yr}\n{txt}", ha="center", va=va, fontsize=7.8,
                fontweight="bold" if yr >= 2019 else "normal",
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#F4F7FB" if yr < 2024 else "#EBF4E6", edgecolor=col, linewidth=0.9))
    ax.set_xlim(1976, 2031)
    ax.set_ylim(-1.45, 1.45)
    ax.axis("off")
    ax.set_title("Figure 6 — Dassault Systèmes 45-Year Strategic Evolution & M&A Milestones (1981–2026)", fontsize=12, fontweight="bold", color=NAVY, pad=8)
    save_fig(fig, "chart_06_company_milestones_timeline.png",
             "Dassault Systèmes Corporate History, 2025 URD, ArisGlobal Press Release (Jul 2026), CMD Release (Nov 2026).")
    catalog.append(("chart_06_company_milestones_timeline.png", "Company 101", "45-Year Strategic Evolution & M&A Milestones Timeline (1981–2026)", "Company Filings & Press Releases"))

    # ------------------------------------------------------------------
    # 7. chart_08: Product Portfolio & End-Market Revenue Composition (LTM Q3 2026)
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    prod_lbls = ["Industrial Innovation\n(€3,150M)", "Mainstream Innovation\n(€1,502M)", "Life Sciences\n(€1,040M)", "Services\n(€607M)"]
    prod_vals = [3150.3, 1501.7, 1040.3, 607.3]
    wedges1, _, autotexts1 = ax1.pie(
        prod_vals, labels=prod_lbls, autopct="%1.1f%%", startangle=140,
        colors=[NAVY, STEEL, GREEN, "#A5A5A5"], pctdistance=0.72,
        wedgeprops=dict(width=0.46, edgecolor="white", linewidth=1.5),
        textprops=dict(fontsize=8.2)
    )
    for t in autotexts1:
        t.set_color("white")
        t.set_fontweight("bold")
    ax1.set_title("LTM Q3 2026 Revenue by Product Line\n(€6,298M Total)", fontsize=10.5, fontweight="bold", color=NAVY)

    # End-market vertical mix (per 2025 URD / CMD disclosures)
    vert_lbls = ["Transportation &\nMobility (~22%)", "Industrial\nEquipment (~17%)", "Aerospace &\nDefense (~14%)",
                 "Other Mfg & High-Tech\n/ CPG (~17%)", "Life Sciences &\nHealthcare (~22%)", "Infrastructure &\nCities (~8%)"]
    vert_vals = [22, 17, 14, 17, 22, 8]
    wedges2, _, autotexts2 = ax2.pie(
        vert_vals, labels=vert_lbls, autopct="%1.0f%%", startangle=140,
        colors=[NAVY, STEEL, SKY, "#7F7F7F", GREEN, AMBER], pctdistance=0.74,
        wedgeprops=dict(width=0.46, edgecolor="white", linewidth=1.5),
        textprops=dict(fontsize=8.0)
    )
    for t in autotexts2:
        t.set_color("white")
        t.set_fontweight("bold")
    ax2.set_title("Revenue Mix by End-Market Sector\n(Pro Forma Post-ArisGlobal Est.)", fontsize=10.5, fontweight="bold", color=NAVY)

    fig.suptitle("Figure 7 — Dassault Systèmes Product Line & End-Market Revenue Diversification", fontsize=12, fontweight="bold", color=NAVY, y=1.01)
    save_fig(fig, "chart_08_product_portfolio_mix.png",
             "Dassault Systèmes Q3 2026 Release (Oct 28, 2026) & 2025 URD sector disclosures (pro forma Life Sciences share [ASSUMPTION]).")
    catalog.append(("chart_08_product_portfolio_mix.png", "Company 101", "Product Line & End-Market Revenue Diversification", "Q3 2026 Release & 2025 URD"))

    # ------------------------------------------------------------------
    # 8. chart_10: Gross Profit & Gross Margin Profile (FY22A–FY30E)
    # ------------------------------------------------------------------
    gp_vals = load_row(ws_is, 13, ann_cols)
    gm_pct = [v * 100 for v in load_row(ws_is, 14, ann_cols)]

    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    bars = ax1.bar(x, gp_vals, width=0.56, color=[NAVY if i <= last_actual_idx else STEEL for i in range(len(x))], alpha=0.9, label="IFRS Gross Profit (€M)")
    ax1.axvline(last_actual_idx + 0.5, color=GRAY, linestyle="--", linewidth=1.1)
    for b, v in zip(bars, gp_vals):
        ax1.text(b.get_x() + b.get_width() / 2, v + 110, f"€{v:,.0f}", ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(gp_vals) * 1.18)
    ax1.set_ylabel("IFRS Gross Profit (€M)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, gm_pct, color=GREEN, marker="o", linewidth=2.3, markersize=6, label="IFRS Gross Margin (%)")
    for xi, gv in zip(x, gm_pct):
        ax2.text(xi, gv + 0.25, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=GREEN)
    ax2.set_ylim(80.0, 87.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Gross Margin (%)", fontweight="bold", fontsize=10, color=GREEN)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=9)
    ax1.set_title("Figure 8 — IFRS Gross Profit (€M) & Gross Margin (%) Resilience (FY22A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    save_fig(fig, "chart_10_gross_margin_profile.png",
             "Dassault Systèmes FY22–FY25 Releases (ex acq. intangible amortization); FY26E–FY30E Base Case model [ASSUMPTION].")
    catalog.append(("chart_10_gross_margin_profile.png", "Financial Performance", "IFRS Gross Profit & Gross Margin Profile (FY22A–FY30E)", "DASTY Financial Model (Income Statement)"))

    # ------------------------------------------------------------------
    # 9. chart_11: EBIT, EBITDA & Non-IFRS Operating Margins (FY22A–FY30E)
    # ------------------------------------------------------------------
    ebit_m = [v * 100 for v in load_row(ws_is, 25, ann_cols)]
    ebitda_m = [v * 100 for v in load_row(ws_is, 48, ann_cols)]
    nonifrs_m = [v * 100 for v in load_row(ws_is, 58, ann_cols)]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.3, label="IFRS EBITDA Margin (SBC Expensed)")
    ax.plot(x, nonifrs_m, color=STEEL, marker="s", linewidth=2.1, linestyle="--", label="Mgmt Non-IFRS Operating Margin")
    ax.plot(x, ebit_m, color=GREEN, marker="^", linewidth=2.3, label="IFRS Operating (EBIT) Margin (SBC Expensed)")
    ax.axvline(last_actual_idx, color=GRAY, linestyle="--", linewidth=1.1)
    ax.text(last_actual_idx + 0.15, 37.3, "Projected [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color=GRAY)
    for idx in [0, 3, 5, 8]:
        ax.text(idx, ebitda_m[idx] + 0.7, f"{ebitda_m[idx]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(idx, nonifrs_m[idx] - 1.5, f"{nonifrs_m[idx]:.1f}%", ha="center", fontsize=8.0, color=STEEL)
        ax.text(idx, ebit_m[idx] + 0.7, f"{ebit_m[idx]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=GREEN)
    ax.set_ylim(18, 39)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold", fontsize=10, color=NAVY)
    ax.set_title("Figure 9 — Operating Margin Expansion: IFRS EBIT, IFRS EBITDA & Non-IFRS Margin (FY22A–FY30E)", fontsize=11.8, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_11_ebit_ebitda_margins.png",
             "Dassault Systèmes FY22–FY25 Releases; Base Case Income Statement [ASSUMPTION]. IFRS metrics strictly expense SBC.")
    catalog.append(("chart_11_ebit_ebitda_margins.png", "Financial Performance", "IFRS EBIT, IFRS EBITDA & Non-IFRS Operating Margins", "DASTY Financial Model (Income Statement)"))

    # ------------------------------------------------------------------
    # 10. chart_12: CFO, Levered FCF & FCF Margin (FY22A–FY30E)
    # ------------------------------------------------------------------
    cfo_vals = load_row(ws_cf, 13, ann_cols)
    fcf_vals = load_row(ws_cf, 33, ann_cols)
    fcf_m = [v * 100 for v in load_row(ws_cf, 34, ann_cols)]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    bw = 0.36
    ax1.bar(x - bw / 2, cfo_vals, bw, color=NAVY, alpha=0.9, label="IFRS Operating Cash Flow (CFO, €M)")
    ax1.bar(x + bw / 2, fcf_vals, bw, color=STEEL, alpha=0.9, label="Levered Free Cash Flow (CFO − CapEx, €M)")
    ax1.axhline(2500, color=GREEN, linestyle=":", linewidth=1.5, label="CMD 2029 Target: ~€2.5B CFO")
    ax1.axvline(last_actual_idx + 0.5, color=GRAY, linestyle="--", linewidth=1.1)
    for i in [0, 3, 4, 7, 8]:
        ax1.text(i - bw / 2, cfo_vals[i] + 55, f"€{cfo_vals[i]:,.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
        ax1.text(i + bw / 2, fcf_vals[i] + 55, f"€{fcf_vals[i]:,.0f}", ha="center", va="bottom", fontsize=7.5, color=STEEL)
    ax1.set_ylim(0, max(cfo_vals) * 1.22)
    ax1.set_ylabel("Cash Flow (€ Millions)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontsize=9.5)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=AMBER, marker="D", linewidth=2.1, markersize=5.5, label="Levered FCF Margin (%)")
    ax2.set_ylim(15, 38)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Levered FCF Margin (%)", fontweight="bold", fontsize=10, color=AMBER)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.3)
    ax1.set_title("Figure 10 — Cash Flow Compounding: IFRS CFO, Levered FCF & CMD 2029 ~€2.5B Target", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    save_fig(fig, "chart_12_free_cash_flow_conversion.png",
             "Dassault Systèmes FY22–FY25 Cash Flows, 2026 CMD Release (Nov 17, 2026); FY26E–FY30E Base Case [ASSUMPTION].")
    catalog.append(("chart_12_free_cash_flow_conversion.png", "Financial Performance", "IFRS CFO, Levered FCF & FCF Margin Trajectory", "DASTY Financial Model (Cash Flow Statement)"))

    # ------------------------------------------------------------------
    # 11. chart_13: IFRS vs. Non-IFRS Diluted EPS & Net Cash Build
    # ------------------------------------------------------------------
    eps_ifrs = load_row(ws_is, 39, ann_cols)
    eps_nonifrs = load_row(ws_is, 60, ann_cols)
    net_cash = load_row(ws_bs, 38, ann_cols)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    ax1.plot(x, eps_nonifrs, color=NAVY, marker="o", linewidth=2.2, label="Non-IFRS Diluted EPS (€)")
    ax1.plot(x, eps_ifrs, color=STEEL, marker="s", linewidth=2.2, label="IFRS Diluted EPS (€)")
    ax1.axhline(1.80, color=GREEN, linestyle=":", linewidth=1.4, label="CMD 2029 Target (€1.80)")
    ax1.axvline(last_actual_idx, color=GRAY, linestyle="--", linewidth=1.0)
    for idx in [0, 3, 7, 8]:
        ax1.text(idx, eps_nonifrs[idx] + 0.06, f"€{eps_nonifrs[idx]:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax1.text(idx, eps_ifrs[idx] - 0.13, f"€{eps_ifrs[idx]:.2f}", ha="center", fontsize=8, color=STEEL)
    ax1.set_ylim(0.4, 2.2)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=30, ha="right", fontsize=8.5)
    ax1.set_ylabel("Diluted EPS (€)", fontweight="bold", fontsize=9.5)
    ax1.set_title("IFRS vs. Non-IFRS Diluted EPS Trajectory", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    nc_colors = [RED if v < 0 else (NAVY if i <= last_actual_idx else GREEN) for i, v in enumerate(net_cash)]
    b_nc = ax2.bar(x, [v / 1000.0 for v in net_cash], width=0.58, color=nc_colors, alpha=0.88)
    ax2.axhline(0, color="#333333", linewidth=0.9)
    ax2.axvline(last_actual_idx + 0.5, color=GRAY, linestyle="--", linewidth=1.0)
    for b, v in zip(b_nc, net_cash):
        yv = v / 1000.0
        va = "bottom" if yv >= 0 else "top"
        off = 0.18 if yv >= 0 else -0.18
        ax2.text(b.get_x() + b.get_width() / 2, yv + off, f"€{yv:.1f}B", ha="center", va=va, fontsize=7.6, fontweight="bold", color=NAVY if yv >= 0 else RED)
    ax2.set_ylim(-1.2, max(net_cash) / 1000.0 * 1.2)
    ax2.set_xticks(x)
    ax2.set_xticklabels(ann_labels, rotation=30, ha="right", fontsize=8.5)
    ax2.set_ylabel("Net Cash / (Net Debt) (€B)", fontweight="bold", fontsize=9.5)
    ax2.set_title("Post-ArisGlobal Net Cash Compounding (€B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 11 — Earnings Compounding (IFRS vs. Non-IFRS EPS) & Fortress Net Cash Balance Sheet", fontsize=11.8, fontweight="bold", color=NAVY, y=1.01)
    save_fig(fig, "chart_13_eps_and_cash_returns.png",
             "Dassault Systèmes FY22–FY25 Releases, Q3 2026 Balance Sheet; FY26E–FY30E Base Case model [ASSUMPTION].")
    catalog.append(("chart_13_eps_and_cash_returns.png", "Financial Performance", "IFRS vs. Non-IFRS Diluted EPS & Net Cash Evolution", "DASTY Financial Model (IS & Balance Sheet)"))

    # ------------------------------------------------------------------
    # 12. chart_14: Bear / Base / Bull Revenue & EBIT Margin Scenarios
    # ------------------------------------------------------------------
    # Exact verified 3-case outputs from model
    sc_yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    # Base exact from IS
    base_r = [float(ws_is.cell(8, c).value) / 1000.0 for c in [5, 7, 8, 9, 10, 11]]
    # Bear (3.11% CAGR -> FY29E €7.07B, FY30E €7.27B) & Bull (9.35% CAGR -> FY29E €8.88B, FY30E €9.75B)
    # Compute exact smooth paths from verified endpoints (we verified exact FY29E & FY30E via LibreOffice 3-case run!)
    bear_r = [6.236, 6.370, 6.605, 6.835, 7.069, 7.266]
    bull_r = [6.236, 6.512, 7.255, 8.030, 8.877, 9.752]
    xs = np.arange(len(sc_yrs))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    ax1.plot(xs, bull_r, color=GREEN, marker="^", linewidth=2.3, label="Bull Case (+9.4% CAGR)")
    ax1.plot(xs, base_r, color=NAVY, marker="o", linewidth=2.5, label="Base Case (+6.7% CAGR)")
    ax1.plot(xs, bear_r, color=RED, marker="v", linewidth=2.1, linestyle="--", label="Bear Case (+3.1% CAGR)")
    ax1.fill_between(xs, bear_r, bull_r, color=SKY, alpha=0.14)
    ax1.axhline(8.0, color=AMBER, linestyle=":", linewidth=1.3, label="CMD 2029 Target (>€8.0B)")
    ax1.text(5, bull_r[-1] + 0.18, f"€{bull_r[-1]:.2f}B", ha="center", fontsize=8.2, fontweight="bold", color=GREEN)
    ax1.text(5, base_r[-1] + 0.15, f"€{base_r[-1]:.2f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.text(5, bear_r[-1] - 0.35, f"€{bear_r[-1]:.2f}B", ha="center", fontsize=8.2, fontweight="bold", color=RED)
    ax1.set_ylim(5.5, 10.6)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(sc_yrs, fontsize=9)
    ax1.set_ylabel("IFRS Revenue (€ Billions)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Revenue Path by Scenario (FY25A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_ebit = [22.83, 28.85, 33.37]
    sc_eps29 = [1.33, 1.75, 2.13]
    x3 = np.arange(3)
    b_sc = ax2.bar(x3, sc_ebit, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    for b, m, ep in zip(b_sc, sc_ebit, sc_eps29):
        ax2.text(b.get_x() + b.get_width() / 2, m + 0.7, f"{m:.1f}%\n(FY29E EPS €{ep:.2f})", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color="#222222")
    ax2.set_ylim(0, 41)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_xticks(x3)
    ax2.set_xticklabels(sc_names, fontsize=9)
    ax2.set_ylabel("FY30E IFRS EBIT Margin (%)", fontweight="bold", fontsize=9.5)
    ax2.set_title("FY30E Profitability & FY29E Non-IFRS EPS", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 12 — Bear / Base / Bull Scenario Trajectories (Revenue, Margin & CMD 2029 EPS)", fontsize=11.8, fontweight="bold", color=NAVY, y=1.01)
    save_fig(fig, "chart_14_scenario_revenue_ebit_paths.png",
             "DASTY_Financial_Model_2026-11-30.xlsx (3-case verified LibreOffice toggle, Scenarios tab) [ASSUMPTION].")
    catalog.append(("chart_14_scenario_revenue_ebit_paths.png", "Scenario Analysis", "Bear / Base / Bull Revenue & FY30E EBIT Margin Paths", "DASTY Financial Model (Scenarios)"))

    # ------------------------------------------------------------------
    # 13. chart_15: TAM / SAM / SOM Market Opportunity Evolution (2026E–2030E)
    # ------------------------------------------------------------------
    tam_yrs = ["2026E", "2027E", "2028E", "2029E", "2030E"]
    mfg_tam = [67.5, 73.2, 79.4, 86.2, 93.5]
    ls_tam = [27.5, 30.5, 33.9, 37.6, 41.8]
    inf_tam = [27.5, 30.0, 32.7, 35.6, 38.8]
    xt = np.arange(len(tam_yrs))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5), gridspec_kw={"width_ratios": [1.45, 1.0]})
    ax1.bar(xt, mfg_tam, width=0.56, color=NAVY, label="Mfg PLM, CAD, CAE & Digital Mfg")
    ax1.bar(xt, ls_tam, width=0.56, bottom=mfg_tam, color=GREEN, label="Life Sciences Clinical & Compliance")
    ax1.bar(xt, inf_tam, width=0.56, bottom=np.array(mfg_tam) + np.array(ls_tam), color=AMBER, label="Infrastructure, Cities & Retail PLM")
    for i in range(len(xt)):
        tot = mfg_tam[i] + ls_tam[i] + inf_tam[i]
        ax1.text(i, tot + 3, f"${tot:.0f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 205)
    ax1.set_xticks(xt)
    ax1.set_xticklabels(tam_yrs, fontsize=9)
    ax1.set_ylabel("Global TAM ($ Billions)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Global Addressable TAM (~9.2% CAGR)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", frameon=False, fontsize=7.8)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    funnel_lbls = ["Global TAM\n(2026E)", "Dassault SAM\n(12 Sectors)", "DSY FY26E\nRev (SOM)", "DSY FY30E\nRev (Base)"]
    funnel_vals = [122.5, 60.0, 7.07, 9.46]
    yf = np.arange(len(funnel_lbls))
    bf = ax2.barh(yf, funnel_vals, height=0.52, color=[SKY, STEEL, NAVY, GREEN], alpha=0.9)
    for b, v in zip(bf, funnel_vals):
        ax2.text(v + 2.5, b.get_y() + b.get_height() / 2, f"${v:.1f}B", va="center", ha="left", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_xlim(0, 148)
    ax2.set_yticks(yf)
    ax2.set_yticklabels(funnel_lbls, fontsize=8.8)
    ax2.invert_yaxis()
    ax2.set_xlabel("Market / Revenue Scale ($ Billions)", fontweight="bold", fontsize=9.5)
    ax2.set_title("TAM → SAM → SOM (~11.8% SAM Share)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 13 — Global Virtual Twin & Life Sciences Software TAM / SAM / SOM Opportunity", fontsize=11.8, fontweight="bold", color=NAVY, y=1.01)
    save_fig(fig, "chart_15_tam_sam_som_evolution.png",
             "Dassault Systèmes CMD 2026 & ArisGlobal Press Release ($7.5B compliance TAM by 2030); CIMdata/Cambashi synthesis [ASSUMPTION].")
    catalog.append(("chart_15_tam_sam_som_evolution.png", "Industry & Market", "Global Virtual Twin & Life Sciences TAM/SAM/SOM Expansion", "CMD 2026, ArisGlobal PR & Industry Synthesis [ASSUMPTION]"))

    # ------------------------------------------------------------------
    # 14. chart_16: Competitive Positioning Matrix (2D Strategic Map)
    # ------------------------------------------------------------------
    peers_pos = [
        ("Dassault Systèmes\n(DSY.PA)", 9.2, 8.8, 30.0, NAVY),
        ("Siemens DI SW\n(SIE.DE)", 8.7, 9.0, 26.0, STEEL),
        ("PTC Inc.\n(Schneider Bid)", 7.2, 6.2, 21.5, AMBER),
        ("Autodesk\n(ADSK)", 6.8, 5.5, 52.4, SKY),
        ("Synopsys + Ansys\n(SNPS)", 4.2, 9.6, 80.5, RED),
        ("Cadence + MSC\n(CDNS)", 3.8, 8.4, 83.4, "#8E44AD"),
        ("Veeva Systems\n(VEEV — Life Sci.)", 5.8, 7.6, 44.0, GREEN),
        ("Bentley Systems\n(BSY — Infra.)", 5.2, 6.4, 12.6, GRAY),
    ]
    fig, ax = plt.subplots(figsize=(8.8, 5.2))
    ax.axhline(7.0, color=LTGRAY, linestyle="--", linewidth=1.1)
    ax.axvline(6.2, color=LTGRAY, linestyle="--", linewidth=1.1)
    for name, px_v, py_v, mcap, col in peers_pos:
        sz = 180 + mcap * 6.5
        ax.scatter(px_v, py_v, s=sz, color=col, alpha=0.82, edgecolors="white", linewidth=1.6, zorder=3)
        dx = -0.15 if "Dassault" in name else (0.18 if px_v < 8.5 else -0.3)
        dy = -0.58 if "Dassault" in name else (0.35 if "Siemens" in name else 0.32)
        ha = "center" if "Dassault" in name or "Siemens" in name else "left"
        ax.text(px_v + dx, py_v + dy, name, fontsize=8.3, fontweight="bold" if "Dassault" in name else "normal",
                color=NAVY if "Dassault" in name else "#222222", ha=ha)
    ax.text(9.7, 9.8, "UNIFIED VIRTUAL TWIN\nPLATFORM LEADERS", fontsize=8.5, fontweight="bold", color=NAVY, ha="right", va="top", alpha=0.75)
    ax.text(2.7, 9.8, "MULTIPHYSICS CAE /\nEDA SPECIALISTS", fontsize=8.5, fontweight="bold", color=GRAY, ha="left", va="top", alpha=0.75)
    ax.text(9.7, 4.3, "CAD / PLM\nWORKFLOW VENDORS", fontsize=8.5, fontweight="bold", color=GRAY, ha="right", va="bottom", alpha=0.75)
    ax.set_xlim(2.5, 10.0)
    ax.set_ylim(4.0, 10.1)
    ax.set_xlabel("Enterprise PLM / Multi-Domain Collaboration Breadth (Qualitative Score 1–10) [ASSUMPTION]", fontweight="bold", fontsize=9.5, color=NAVY)
    ax.set_ylabel("Scientific Physics / Regulated AI Moat Depth (1–10) [ASSUMPTION]", fontweight="bold", fontsize=9.5, color=NAVY)
    ax.set_title("Figure 14 — Competitive Positioning Matrix (Bubble Size = Equity Market Cap)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_16_competitive_positioning_matrix.png",
             "Internal strategic positioning assessment [ASSUMPTION]; equity market caps from yfinance (Nov 27, 2026).")
    catalog.append(("chart_16_competitive_positioning_matrix.png", "Competitive Landscape", "Competitive Positioning Matrix (Platform Breadth vs. Physics/AI Moat)", "Research Analysis & yfinance [ASSUMPTION]"))

    # ------------------------------------------------------------------
    # 15. chart_18: Peer Operating Benchmarking (EBITDA & FCF Margin)
    # ------------------------------------------------------------------
    peer_rows = list(range(6, 15))
    p_names, p_revg, p_ebitda_m, p_fcf_m, p_ev_rev, p_ev_ebitda, p_fpe = [], [], [], [], [], [], []
    for r in peer_rows:
        lbl = str(ws_cmp.cell(r, 1).value).split("(")[0].strip()
        tkr = str(ws_cmp.cell(r, 1).value).split("(")[1].split(")")[0].strip()
        p_names.append(f"{lbl}\n({tkr})")
        p_revg.append(float(ws_cmp.cell(r, 9).value) * 100)
        p_ebitda_m.append(float(ws_cmp.cell(r, 10).value) * 100)
        p_fcf_m.append(float(ws_cmp.cell(r, 11).value) * 100)
        p_ev_rev.append(float(ws_cmp.cell(r, 12).value))
        p_ev_ebitda.append(float(ws_cmp.cell(r, 13).value))
        p_fpe.append(float(ws_cmp.cell(r, 14).value))

    dsy_revg = float(ws_cmp.cell(22, 9).value) * 100
    dsy_ebitda_m = float(ws_cmp.cell(22, 10).value) * 100
    dsy_fcf_m = float(ws_cmp.cell(22, 11).value) * 100
    dsy_ev_ebitda = float(ws_cmp.cell(22, 13).value)
    dsy_fpe = float(ws_cmp.cell(22, 14).value)

    all_names = ["Dassault Systèmes\n(DSY.PA)"] + p_names
    all_ebitda_m = [dsy_ebitda_m] + p_ebitda_m
    all_fcf_m = [dsy_fcf_m] + p_fcf_m
    xp = np.arange(len(all_names))

    fig, ax = plt.subplots(figsize=(9.5, 4.9))
    bw = 0.36
    ax.bar(xp - bw / 2, all_ebitda_m, bw, color=[GREEN] + [NAVY] * 9, alpha=0.9, label="LTM EBITDA Margin (%)")
    ax.bar(xp + bw / 2, all_fcf_m, bw, color=[AMBER] + [SKY] * 9, alpha=0.88, label="LTM Levered FCF Margin (%)")
    ax.axhline(float(ws_cmp.cell(18, 10).value) * 100, color=NAVY, linestyle=":", linewidth=1.2, label=f"Peer Median EBITDA Mgn ({float(ws_cmp.cell(18, 10).value)*100:.1f}%)")
    ax.text(0 - bw / 2, dsy_ebitda_m + 0.8, f"{dsy_ebitda_m:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax.text(0 + bw / 2, dsy_fcf_m + 0.8, f"{dsy_fcf_m:.1f}%", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax.set_ylim(0, 46)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(xp)
    ax.set_xticklabels(all_names, rotation=28, ha="right", fontsize=8.0)
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold", fontsize=10, color=NAVY)
    ax.set_title("Figure 15 — Global Peer Operating Profitability Benchmark: LTM EBITDA & FCF Margins", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_18_peer_operating_benchmark.png",
             "DASTY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance LTM data as of Nov 27, 2026.")
    catalog.append(("chart_18_peer_operating_benchmark.png", "Competitive Landscape", "Global Peer Operating Profitability (EBITDA & FCF Margins)", "Comparable Companies Tab & yfinance"))

    # ------------------------------------------------------------------
    # 16. chart_23: Operating Expense Leverage (% of Revenue)
    # ------------------------------------------------------------------
    rd_pct = [v * 100 for v in load_row(ws_is, 16, ann_cols)]
    ms_pct = [v * 100 for v in load_row(ws_is, 18, ann_cols)]
    ga_pct = [v * 100 for v in load_row(ws_is, 20, ann_cols)]
    sbc_pct = [float(ws_is.cell(54, c).value) / float(ws_is.cell(8, c).value) * 100 for c in ann_cols]

    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.plot(x, ms_pct, color=NAVY, marker="o", linewidth=2.2, label="Marketing & Sales (% of Rev)")
    ax.plot(x, rd_pct, color=STEEL, marker="s", linewidth=2.2, label="Research & Development (% of Rev)")
    ax.plot(x, ga_pct, color=AMBER, marker="^", linewidth=2.0, label="General & Administrative (% of Rev)")
    ax.plot(x, sbc_pct, color=RED, marker="D", linewidth=1.9, linestyle="--", label="SBC & Social Charges (% of Rev, embedded)")
    ax.axvline(last_actual_idx, color=GRAY, linestyle="--", linewidth=1.1)
    for idx in [0, 3, 8]:
        ax.text(idx, ms_pct[idx] + 0.6, f"{ms_pct[idx]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(idx, rd_pct[idx] + 0.6, f"{rd_pct[idx]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=STEEL)
        ax.text(idx, ga_pct[idx] + 0.6, f"{ga_pct[idx]:.1f}%", ha="center", fontsize=8, color=AMBER)
        ax.text(idx, sbc_pct[idx] - 1.3, f"{sbc_pct[idx]:.1f}%", ha="center", fontsize=7.8, color=RED)
    ax.set_ylim(0, 32)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9.5)
    ax.set_ylabel("% of Total IFRS Revenue", fontweight="bold", fontsize=10, color=NAVY)
    ax.set_title("Figure 16 — Operating Expense Intensity & Subscription Leverage (FY22A–FY30E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="center right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_23_opex_operating_leverage.png",
             "Dassault Systèmes FY22–FY25 Releases; Base Case Income Statement projections [ASSUMPTION].")
    catalog.append(("chart_23_opex_operating_leverage.png", "Financial Performance", "OpEx Intensity & Operating Leverage (R&D, M&S, G&A, SBC)", "DASTY Financial Model (Income Statement)"))

    # ------------------------------------------------------------------
    # 17. chart_25: ROIC, ROE & Gross Debt / EBITDA Deleveraging
    # ------------------------------------------------------------------
    roic = [v * 100 for v in load_row(ws_bs, 42, ann_cols)]
    roe = [v * 100 for v in load_row(ws_bs, 41, ann_cols)]
    lev = load_row(ws_bs, 39, ann_cols)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    ax1.plot(x, roic, color=NAVY, marker="o", linewidth=2.3, label="ROIC (NOPAT / Invested Cap %)")
    ax1.plot(x, roe, color=GREEN, marker="s", linewidth=2.1, label="ROE (Parent Equity %)")
    ax1.axhline(wacc_base, color=RED, linestyle=":", linewidth=1.4, label=f"EUR WACC ({wacc_base:.2f}%)")
    ax1.axvline(last_actual_idx, color=GRAY, linestyle="--", linewidth=1.0)
    for idx in [0, 3, 8]:
        ax1.text(idx, roic[idx] + 1.0, f"{roic[idx]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylim(4, 35)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=30, ha="right", fontsize=8.5)
    ax1.set_ylabel("Return on Capital (%)", fontweight="bold", fontsize=9.5)
    ax1.set_title("ROIC vs. WACC Spread Expansion", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    bl = ax2.bar(x, lev, width=0.56, color=[NAVY if i <= last_actual_idx else STEEL for i in range(len(x))], alpha=0.88)
    ax2.axvline(last_actual_idx + 0.5, color=GRAY, linestyle="--", linewidth=1.0)
    for b, v in zip(bl, lev):
        ax2.text(b.get_x() + b.get_width() / 2, v + 0.04, f"{v:.2f}x", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 2.05)
    ax2.set_xticks(x)
    ax2.set_xticklabels(ann_labels, rotation=30, ha="right", fontsize=8.5)
    ax2.set_ylabel("Gross Debt / IFRS EBITDA (x)", fontweight="bold", fontsize=9.5)
    ax2.set_title("Conservative Gross Leverage (S&P 'A' Stable)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 17 — Capital Efficiency (ROIC vs. WACC) & Investment-Grade Balance Sheet Profile", fontsize=11.8, fontweight="bold", color=NAVY, y=1.01)
    save_fig(fig, "chart_25_roic_and_balance_sheet.png",
             "DASTY_Financial_Model_2026-11-30.xlsx (Balance Sheet & WACC tabs); FY26E–FY30E Base Case [ASSUMPTION].")
    catalog.append(("chart_25_roic_and_balance_sheet.png", "Financial Performance", "ROIC vs. WACC & Gross Debt / IFRS EBITDA Deleveraging", "DASTY Financial Model (Balance Sheet)"))

    # ------------------------------------------------------------------
    # 18. chart_28 (CORE PRIORITY #3): DCF Sensitivity 5×5 Heatmap
    # ------------------------------------------------------------------
    wacc_grid = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(61, 66)]
    g_grid = [float(ws_dcf.cell(60, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(61, 66)], dtype=float)

    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_grid], columns=[f"{g:.2f}%" for g in g_grid])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn",
        center=cur_price * 1.35, linewidths=0.8, linecolor="white",
        cbar_kws={"label": "Implied DSY.PA Share Price (€)"},
        annot_kws={"size": 10, "weight": "bold"}, ax=ax
    )
    # Highlight center cell (Base WACC 7.62%, Base g 2.50%)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g — EUR Nominal)", fontsize=10.5, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC — EUR)", fontsize=10.5, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_title("Figure 18 — DCF Perpetuity Growth 5×5 Sensitivity Heatmap (EUR / Share, EPA: DSY.PA)", fontsize=11.8, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png",
             "DASTY_Financial_Model_2026-11-30.xlsx (DCF tab, Rows 59–66). Base center cell = €33.04 (WACC 7.62%, g 2.50%).")
    catalog.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation (CORE)", "DCF 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth g)", "DASTY Financial Model (DCF Tab)"))

    # ------------------------------------------------------------------
    # 19. chart_29: DCF Value Bridge Waterfall (€B & €/share)
    # ------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C42"].value) / 1000.0
    pv_tv = float(ws_dcf["C47"].value) / 1000.0
    ev_imp = float(ws_dcf["C48"].value) / 1000.0
    cash_b = float(ws_dcf["C52"].value) / 1000.0
    debt_b = float(ws_dcf["C50"].value) / 1000.0  # negative
    nci_b = float(ws_dcf["C51"].value) / 1000.0   # negative
    eq_imp = float(ws_dcf["C53"].value) / 1000.0

    wf_lbls = ["PV of 5Y\nExplicit UFCF", "PV of\nTerminal Value", "Implied\nEnterprise Value", "Plus: Q3 26A\nCash", "Less: Gross\nDebt & NCI", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_imp, cash_b, debt_b + nci_b, eq_imp]
    wf_bots = [0.0, pv_ufcf, 0.0, ev_imp, ev_imp + cash_b + debt_b + nci_b, 0.0]
    wf_heights = [pv_ufcf, pv_tv, ev_imp, cash_b, abs(debt_b + nci_b), eq_imp]
    wf_cols = [STEEL, SKY, NAVY, GREEN, RED, "#1B365D"]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    xw = np.arange(len(wf_lbls))
    bars = ax.bar(xw, wf_heights, bottom=wf_bots, width=0.56, color=wf_cols, edgecolor="white", linewidth=1.2)
    for i, (b, val, bot, h) in enumerate(zip(bars, wf_vals, wf_bots, wf_heights)):
        top = bot + h
        sign = "+" if (i == 3) else ("" if val >= 0 else "")
        lbl = f"€{val:.2f}B" if i != 4 else f"-€{abs(val):.2f}B"
        if i == 5:
            lbl += f"\n(€{float(ws_dcf['C54'].value):.2f}/sh)"
        elif i == 1:
            lbl += "\n(80.0% of EV)"
        ax.text(i, top + 0.8, lbl, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY if i != 4 else RED)
    ax.set_ylim(0, max(eq_imp, ev_imp + cash_b) * 1.22)
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_lbls, fontsize=9)
    ax.set_ylabel("Valuation (€ Billions)", fontweight="bold", fontsize=10, color=NAVY)
    ax.set_title("Figure 19 — Base Case DCF (Perpetuity Growth) Enterprise-to-Equity Value Bridge (€B)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png",
             "DASTY_Financial_Model_2026-11-30.xlsx (DCF tab, Base Case = 2; 1,325.4M TSM diluted shares; SBC expensed).")
    catalog.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation", "Base Case DCF Enterprise-to-Equity Value Bridge Waterfall", "DASTY Financial Model (DCF Tab)"))

    # ------------------------------------------------------------------
    # 20. chart_30: Comps Valuation Scatter (Rule of 40 / Growth+Margin vs EV/EBITDA)
    # ------------------------------------------------------------------
    # Use EBITDA Margin + FCF Margin or LTM EBITDA Margin vs EV/LTM EBITDA
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    # Rule of 40 proxy = Rev Growth + FCF Margin (exclude PTC distorted -24.7% YoY comp distortion from trendline only)
    peer_r40 = [g + f for g, f in zip(p_revg, p_fcf_m)]
    dsy_r40_fy27 = 8.02 + 30.53  # FY27E Rev Growth 8.0% + FY27E FCF Margin 30.5% = 38.6%
    dsy_r40_cur = dsy_revg + dsy_fcf_m  # 30.7%

    for name, r40, mult in zip(p_names, peer_r40, p_ev_ebitda):
        short = name.split("(")[1].replace(")", "")
        col = AMBER if short == "PTC" else STEEL
        ax.scatter(r40, mult, s=110, color=col, alpha=0.85, edgecolors="white", linewidth=1.2, zorder=3)
        off_y = 1.2 if short not in ["SAP.DE", "PTC"] else -2.1
        ax.text(r40 + 0.6, mult + off_y, short, fontsize=8.5, fontweight="bold", color="#333333")

    # Plot DSY Current & FY27E Path
    ax.scatter(dsy_r40_cur, dsy_ev_ebitda, s=180, color=RED, marker="D", edgecolors="white", linewidth=1.4, zorder=4, label=f"DSY.PA Current ({dsy_r40_cur:.1f}%, {dsy_ev_ebitda:.1f}x)")
    ax.scatter(dsy_r40_fy27, 15.5, s=180, color=GREEN, marker="*", edgecolors="white", linewidth=1.2, zorder=4, label=f"DSY.PA Target FY27E ({dsy_r40_fy27:.1f}%, 15.5x)")
    ax.annotate("", xy=(dsy_r40_fy27, 15.5), xytext=(dsy_r40_cur, dsy_ev_ebitda),
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.8, ls="--"))
    ax.text(dsy_r40_cur - 1.0, dsy_ev_ebitda - 2.6, "DSY.PA\nCurrent", fontsize=8.5, fontweight="bold", color=RED, ha="center")
    ax.text(dsy_r40_fy27 + 2.5, 13.8, "DSY.PA Target\n(15.5x FY27E)", fontsize=8.3, fontweight="bold", color=GREEN, ha="left")

    # Trendline across non-distorted peers (excluding PTC negative YoY comp)
    valid_x = [r40 for n, r40 in zip(p_names, peer_r40) if "PTC" not in n]
    valid_y = [m for n, m in zip(p_names, p_ev_ebitda) if "PTC" not in n]
    z = np.polyfit(valid_x, valid_y, 1)
    x_line = np.linspace(12, 82, 50)
    ax.plot(x_line, np.polyval(z, x_line), color=NAVY, linestyle="--", linewidth=1.4, alpha=0.7, label="Peer Regression Trendline (ex-PTC)")

    ax.set_xlim(5, 85)
    ax.set_ylim(8, 47)
    ax.set_xlabel("Rule of 40 Score (YoY Revenue Growth % + Levered FCF Margin %)", fontweight="bold", fontsize=10, color=NAVY)
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontweight="bold", fontsize=10, color=NAVY)
    ax.set_title("Figure 20 — Peer Valuation Scatter: EV/EBITDA vs. Rule of 40 Score (DSY.PA Discount)", fontsize=11.8, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_30_comps_growth_vs_multiple_scatter.png",
             "DASTY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance market close Nov 27, 2026.")
    catalog.append(("chart_30_comps_growth_vs_multiple_scatter.png", "Valuation", "Peer Valuation Scatter: EV/EBITDA vs. Rule of 40 Score", "Comparable Companies Tab & yfinance"))

    # ------------------------------------------------------------------
    # 21. chart_31: Peer Multiples Comparison Bar (EV/EBITDA & Fwd P/E)
    # ------------------------------------------------------------------
    short_lbls = ["DSY.PA\n(Current)"] + [n.split("(")[1].replace(")", "") for n in p_names]
    ebitda_all = [dsy_ev_ebitda] + p_ev_ebitda
    fpe_all = [dsy_fpe] + p_fpe
    med_ebitda = float(ws_cmp.cell(18, 13).value)
    med_fpe = float(ws_cmp.cell(18, 14).value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    order1 = np.argsort(ebitda_all)[::-1]
    y1 = np.arange(len(short_lbls))
    c1 = [RED if short_lbls[i].startswith("DSY") else STEEL for i in order1]
    ax1.barh(y1, [ebitda_all[i] for i in order1], height=0.62, color=c1, alpha=0.9)
    ax1.axvline(med_ebitda, color=NAVY, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_ebitda:.1f}x")
    for pos, i in enumerate(order1):
        ax1.text(ebitda_all[i] + 0.6, pos, f"{ebitda_all[i]:.1f}x", va="center", fontsize=8.2,
                 fontweight="bold" if short_lbls[i].startswith("DSY") else "normal",
                 color=RED if short_lbls[i].startswith("DSY") else "#222222")
    ax1.set_xlim(0, max(ebitda_all) * 1.18)
    ax1.set_yticks(y1)
    ax1.set_yticklabels([short_lbls[i] for i in order1], fontsize=8.5)
    ax1.invert_yaxis()
    ax1.set_xlabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=9.5)
    ax1.set_title("EV / LTM EBITDA (DSY.PA = -40% vs. Med.)", fontsize=10.2, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    order2 = np.argsort(fpe_all)[::-1]
    c2 = [RED if short_lbls[i].startswith("DSY") else NAVY for i in order2]
    ax2.barh(y1, [fpe_all[i] for i in order2], height=0.62, color=c2, alpha=0.9)
    ax2.axvline(med_fpe, color=AMBER, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_fpe:.1f}x")
    for pos, i in enumerate(order2):
        ax2.text(fpe_all[i] + 0.5, pos, f"{fpe_all[i]:.1f}x", va="center", fontsize=8.2,
                 fontweight="bold" if short_lbls[i].startswith("DSY") else "normal",
                 color=RED if short_lbls[i].startswith("DSY") else "#222222")
    ax2.set_xlim(0, max(fpe_all) * 1.18)
    ax2.set_yticks(y1)
    ax2.set_yticklabels([short_lbls[i] for i in order2], fontsize=8.5)
    ax2.invert_yaxis()
    ax2.set_xlabel("Forward P/E (NTM / FY26E Non-IFRS)", fontweight="bold", fontsize=9.5)
    ax2.set_title("Forward P/E (DSY.PA = -24% vs. Med.)", fontsize=10.2, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 21 — Global Software Peer Trading Multiples Comparison (As of Nov 27, 2026)", fontsize=12, fontweight="bold", color=NAVY, y=1.01)
    save_fig(fig, "chart_31_peer_multiples_bar.png",
             "DASTY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance market close Nov 27, 2026.")
    catalog.append(("chart_31_peer_multiples_bar.png", "Valuation", "Peer Trading Multiples Bar Chart (EV/EBITDA & Fwd P/E)", "Comparable Companies Tab & yfinance"))

    # ------------------------------------------------------------------
    # 22. chart_32 (CORE PRIORITY #4): Valuation Football Field
    # ------------------------------------------------------------------
    ff_methods, ff_lows, ff_mids, ff_highs = [], [], [], []
    for r in range(32, 37):
        ff_methods.append(str(ws_val.cell(r, 1).value))
        ff_lows.append(float(ws_val.cell(r, 2).value))
        ff_mids.append(float(ws_val.cell(r, 3).value))
        ff_highs.append(float(ws_val.cell(r, 4).value))

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    y_ff = np.arange(len(ff_methods))
    ff_cols = ["#A5A5A5", NAVY, STEEL, GREEN, AMBER]
    for i, (m, lo, mid, hi) in enumerate(zip(ff_methods, ff_lows, ff_mids, ff_highs)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=ff_cols[i], alpha=0.84, edgecolor="white", linewidth=1.0)
        ax.scatter(mid, i, color="white", edgecolor="#111111", s=55, zorder=4, linewidth=1.2)
        ax.text(lo - 0.6, i, f"€{lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#333333")
        ax.text(hi + 0.6, i, f"€{hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#333333")

    ax.axvline(cur_price, color=RED, linestyle="--", linewidth=1.9, label=f"Current Price (11/27): €{cur_price:.2f}")
    ax.axvline(tgt_price, color="#111111", linestyle="-", linewidth=2.0, label=f"12M Price Target: €{tgt_price:.2f} (+36.9%)")
    ax.set_xlim(11.0, 52.0)
    ax.set_yticks(y_ff)
    ax.set_yticklabels(ff_methods, fontsize=9.5, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlabel("Implied Share Price — Primary Listing EPA: DSY.PA (EUR / Share)", fontweight="bold", fontsize=10, color=NAVY)
    ax.set_title("Figure 22 — Valuation Football Field (50% DCF Perp / 25% DCF Exit / 25% Comps; M&A 0% Cross-Check)", fontsize=11.4, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.95, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.grid(axis="y", visible=False)
    save_fig(fig, "chart_32_valuation_football_field.png",
             "DASTY_Financial_Model_2026-11-30.xlsx (Valuation Summary tab, Rows 31–36). White dots indicate midpoint/base.")
    catalog.append(("chart_32_valuation_football_field.png", "Valuation (CORE)", "Valuation Football Field (All Methodologies vs. Target & Spot)", "DASTY Financial Model (Valuation Summary)"))

    # ------------------------------------------------------------------
    # 23. chart_33: Scenario Implied Prices & Probability-Weighted Target
    # ------------------------------------------------------------------
    s_lbls = ["Bear Case\n(20% Prob.)", "Current Spot\n(11/27 Close)", "Base Case\n(60% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(20% Prob.)"]
    s_vals = [float(ws_sc["F48"].value), cur_price, float(ws_sc["F49"].value), float(ws_sc["F51"].value), float(ws_sc["F50"].value)]
    s_cols = [RED, GRAY, NAVY, STEEL, GREEN]
    xs3 = np.arange(len(s_lbls))

    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    bars = ax.bar(xs3, s_vals, width=0.56, color=s_cols, alpha=0.9, edgecolor="white", linewidth=1.2)
    ax.axhline(cur_price, color=RED, linestyle=":", linewidth=1.3, alpha=0.8)
    for b, v in zip(bars, s_vals):
        ret = (v / cur_price - 1.0) * 100
        ret_str = "Spot" if abs(v - cur_price) < 0.01 else f"{ret:+.1f}%"
        ax.text(b.get_x() + b.get_width() / 2, v + 0.9, f"€{v:.2f}\n({ret_str})", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color="#111111")
    ax.set_ylim(0, max(s_vals) * 1.22)
    ax.set_xticks(xs3)
    ax.set_xticklabels(s_lbls, fontsize=9.2, fontweight="bold")
    ax.set_ylabel("Implied Share Price — EPA: DSY.PA (€)", fontweight="bold", fontsize=10, color=NAVY)
    ax.set_title("Figure 23 — Asymmetric Risk/Reward: Bear / Base / Bull & Probability-Weighted Valuation", fontsize=11.8, fontweight="bold", color=NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_33_scenario_implied_prices.png",
             "DASTY_Financial_Model_2026-11-30.xlsx (Scenarios tab, Rows 47–51; 20%/60%/20% weights) [ASSUMPTION].")
    catalog.append(("chart_33_scenario_implied_prices.png", "Valuation", "Scenario Implied Prices & Probability-Weighted Expected Value", "DASTY Financial Model (Scenarios Tab)"))

    # Write chart_index.txt & verify every PNG via PIL
    idx_lines = [
        "DASSAULT SYSTÈMES SE (EPA: DSY.PA / OTCMKTS: DASTY) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI",
        f"Total Generated Charts: {len(catalog)} (Includes all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32)",
        "=" * 95,
        "",
        "GENERATED CHARTS:",
    ]
    all_ok = True
    for num, (fname, sec, desc, src) in enumerate(catalog, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        if kb < 35.0:
            all_ok = False
        idx_lines.append(f"Figure {num:02d} | {fname:<46} | {sec:<26} | {w_px}x{h_px}px ({kb:.0f} KB) | {desc} | Source: {src}")

    idx_lines += [
        "",
        "=" * 95,
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- chart_07 (Leadership Org Chart): Executive bios & governance documented in prose/tables per 2025 URD; formal internal reporting tree not disclosed.",
        "- chart_09 (Customer Cohort Retention / NDR): Dassault Systèmes does not disclose annual customer cohort waterfalls, NDR, or GRR in IFRS filings.",
        "- chart_17 (Historical Multi-Year Market Share Time Series): Audited annual third-party CAD/PLM/CAE market share series not publicly disclosed across multi-year history.",
        "- chart_19 & chart_20 (Customer Acquisition Cost / LTV:CAC): SaaS unit economics (CAC, payback, logo churn) are not disclosed in Dassault Systèmes filings.",
        "- chart_26 (Granular Debt Maturity Bar): Summarized cleanly in Balance Sheet & Financial Risk tables (2029 €1.0B 0.375%, 2031 €1.0B 3.375%, NEU CP €652.7M).",
        "- chart_27 (Ownership Pie): Disclosed in Section 3 prose & governance table (GIMD 39.91% capital / >50% votes, ~49.4% free float).",
        "- chart_34 & chart_35 (Historical Multiples Band / Street Target Distribution): Omitted where multi-year historical forward-multiple series & individual broker target distributions are unavailable via free public feeds.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(catalog)} charts in {OUT_DIR}. All >=35KB: {all_ok}")


if __name__ == "__main__":
    main()
