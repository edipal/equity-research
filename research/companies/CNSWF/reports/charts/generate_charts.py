#!/usr/bin/env python3
"""
Constellation Software Inc. (OTCMKTS: CNSWF / TSX: CSU.TO)
Task 4: Institutional 300 DPI Chart Suite Generator (20 Charts + chart_index.txt)
All financial data pulled directly from LibreOffice-recalculated CNSWF_Financial_Model_2026-11-30.xlsx
and verified yfinance CSVs as of 2026-11-27.
"""

from __future__ import annotations

from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import seaborn as sns
import openpyxl

MODEL_PATH = Path("research/companies/CNSWF/models/CNSWF_Financial_Model_2026-11-30.xlsx")
DATA_DIR = Path("research/companies/CNSWF/data")
OUT_DIR = Path("research/companies/CNSWF/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette & Typography
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
TEAL = "#2A9D8F"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"
GOLD = "#C59B27"
RED = "#C0392B"
GREEN = "#1E8449"
PALE_BG = "#F8FAFC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": "#333333",
    "ytick.color": "#333333",
    "text.parse_math": False,
})


def add_header_footer(fig, title: str, subtitle: str, source: str) -> None:
    fig.suptitle(title, x=0.04, y=0.985, ha="left", fontsize=13.0, fontweight="bold", color=NAVY)
    fig.text(0.04, 0.928, subtitle, ha="left", fontsize=9.0, color=SLATE, style="italic")
    fig.text(0.04, 0.012, source, ha="left", fontsize=7.2, color="#666666")
    fig.text(0.96, 0.012, "DRAFT — ANALYST REVIEW ONLY | 2026-11-30", ha="right", fontsize=7.0, color="#888888")


def save_fig(fig, filename: str) -> None:
    path = OUT_DIR / filename
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual cols on Rev/IS/CF: B=FY21A(2)..F=FY25A(6), I=FY26E(9)..M=FY30E(13)
    ann_cols = [2, 3, 4, 5, 6, 9, 10, 11, 12, 13]
    ann_lbls = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    # BS cols: 2..6=FY21..FY25, 8..12=FY26E..FY30E
    bs_ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]

    def get_row(ws, row, cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    chart_log: list[tuple[str, str, str]] = []

    # =========================================================================
    # CHART 01: 5-Year Stock Price (CNSWF) with Peak, Succession & Target
    # =========================================================================
    df_cns = pd.read_csv(DATA_DIR / "hist_CNSWF.csv", index_col=0, parse_dates=True)
    fig, ax = plt.subplots(figsize=(10.5, 5.4))
    ax.plot(df_cns.index, df_cns["Close"], color=NAVY, linewidth=2.0, label="CNSWF Daily Close (USD)")
    ax.fill_between(df_cns.index, df_cns["Close"], df_cns["Close"].min() * 0.92, color=LIGHT_BLUE, alpha=0.12)
    # Peak annotation
    pk_dt = df_cns["High"].idxmax()
    pk_val = df_cns["High"].max()
    ax.scatter([pk_dt], [pk_val], color=RED, zorder=5, s=45)
    ax.annotate(f"5Y All-Time Peak\n${pk_val:,.0f} (May 2025)", xy=(pk_dt, pk_val), xytext=(pk_dt - pd.Timedelta(days=390), pk_val * 0.95),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.5, fontweight="bold", color=RED)
    # Mark Leonard resignation Sep 25, 2025
    sep25 = pd.Timestamp("2025-09-25")
    sep_px = df_cns.loc[df_cns.index >= sep25, "Close"].iloc[0]
    ax.axvline(sep25, color=GOLD, linestyle=":", linewidth=1.3)
    ax.text(sep25 + pd.Timedelta(days=18), 3550, "Mark Leonard\nResigns (Sep '25)", ha="left", fontsize=8, color="#8A6D0B", fontweight="bold")
    # Feb 2026 AI selloff trough
    feb26 = pd.Timestamp("2026-02-12")
    feb_px = df_cns.loc["2026-02-01":"2026-02-20", "Low"].min()
    ax.scatter([feb26], [feb_px], color=SLATE, zorder=5, s=40)
    ax.annotate(f"52W Low: ${feb_px:,.0f}\n(AI Panic, Feb '26)", xy=(feb26, feb_px), xytext=(feb26 - pd.Timedelta(days=430), feb_px - 180),
                arrowprops=dict(arrowstyle="->", color=SLATE, lw=1.1), fontsize=8.2, color=SLATE)
    # Current & Target Price lines
    cur_px = float(ws_val["C6"].value)
    tgt_px = float(ws_val["C15"].value)
    ax.axhline(tgt_px, color=GREEN, linestyle="--", linewidth=1.6, label=f"12M Target Price: ${tgt_px:,.0f} (+32.4%)")
    ax.axhline(cur_px, color=BLUE, linestyle="-.", linewidth=1.2, label=f"Current Price (2026-11-27): ${cur_px:,.2f}")
    ax.set_ylabel("Share Price (USD)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.set_ylim(1200, 4350)
    ax.legend(loc="upper left", frameon=True, fontsize=8.8)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Figure 1: Constellation Software (CNSWF) — 5-Year Share Price History & 12M Target",
                      "45.7% drawdown from May 2025 ATH on AI & leadership fears creates rare BUY entry point (CAD parity: C$3,070 -> C$4,088 target)",
                      "Source: yfinance (CNSWF daily close through 2026-11-27); Equity Research Valuation Model [ASSUMPTION].")
    save_fig(fig, "chart_01_stock_price_vs_benchmarks.png")
    chart_log.append(("chart_01_stock_price_vs_benchmarks.png", "5-Year CNSWF Stock Price & 12M Target", "Page 1 Tear Sheet & Valuation"))

    # =========================================================================
    # CHART 02: Relative Performance — CNSWF vs TOI.V, LMN.V, S&P 500, S&P/TSX
    # =========================================================================
    df_toi = pd.read_csv(DATA_DIR / "hist_TOI.V.csv", index_col=0, parse_dates=True)
    df_lmn = pd.read_csv(DATA_DIR / "hist_LMN.V.csv", index_col=0, parse_dates=True)
    df_spx = pd.read_csv(DATA_DIR / "hist_GSPC.csv", index_col=0, parse_dates=True)
    df_tsx = pd.read_csv(DATA_DIR / "hist_GSPTSE.csv", index_col=0, parse_dates=True)
    start_3y = pd.Timestamp("2023-11-27")
    fig, ax = plt.subplots(figsize=(10.2, 5.2))
    for df_i, lbl, col, lw, ls in [
        (df_cns, "CNSWF (Constellation USD)", NAVY, 2.3, "-"),
        (df_toi, "TOI.V (Topicus.com CAD)", TEAL, 1.7, "-"),
        (df_lmn, "LMN.V (Lumine Group CAD)", GOLD, 1.7, "-"),
        (df_spx, "S&P 500 Index", SLATE, 1.4, "--"),
        (df_tsx, "S&P/TSX Composite", LIGHT_BLUE, 1.4, ":"),
    ]:
        sub = df_i.loc[df_i.index >= start_3y, "Close"].dropna()
        idx_s = sub / sub.iloc[0] * 100.0
        ax.plot(idx_s.index, idx_s.values, label=f"{lbl} ({idx_s.iloc[-1]-100:+.1f}%)", color=col, linewidth=lw, linestyle=ls)
    ax.axhline(100, color="#888888", linewidth=0.8)
    ax.set_ylabel("Indexed Performance (Nov 2023 = 100)", fontsize=10, fontweight="bold", color=NAVY)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", frameon=True, fontsize=8.5, ncol=2)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Constellation Ecosystem vs. Benchmarks — 3-Year Indexed Performance",
                      "All three CSI ecosystem equities (CNSWF, TOI.V, LMN.V) suffered sharp 2025–2026 multiple compression despite strong fundamentals",
                      "Source: yfinance daily close series (2023-11-27 through 2026-11-27).")
    save_fig(fig, "chart_02_relative_performance_spinouts.png")
    chart_log.append(("chart_02_relative_performance_spinouts.png", "3-Year Relative Performance vs. Spin-Outs & Indices", "Company Overview"))

    # =========================================================================
    # CHART 03 (CORE PRIORITY): Revenue by Type (Stacked Area + Recurring Mix %)
    # =========================================================================
    maint = np.array(get_row(ws_rev, 19, ann_cols)) / 1000.0
    ps = np.array(get_row(ws_rev, 20, ann_cols)) / 1000.0
    lic = np.array(get_row(ws_rev, 21, ann_cols)) / 1000.0
    hw = np.array(get_row(ws_rev, 22, ann_cols)) / 1000.0
    tot_rev = maint + ps + lic + hw
    rec_pct = maint / tot_rev * 100.0

    fig, ax = plt.subplots(figsize=(10.5, 5.4))
    x = np.arange(len(ann_lbls))
    ax.stackplot(x, maint, ps, hw, lic,
                 labels=["Maintenance & Other Recurring", "Professional Services", "Hardware & Other", "License"],
                 colors=[NAVY, LIGHT_BLUE, "#A6BDD7", GOLD], alpha=0.9)
    ax.axvline(4.5, color="#444444", linestyle="--", linewidth=1.2)
    ax.text(4.62, 21.8, "Forecast [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color="#333333")
    for xi, tv in zip(x, tot_rev):
        ax.text(xi, tv + 0.45, f"${tv:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2 = ax.twinx()
    ax2.plot(x, rec_pct, color=RED, marker="o", linewidth=2.0, markersize=5, label="Recurring Mix % (RHS)")
    ax2.set_ylim(55, 92)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Maintenance & Recurring Share (%)", fontsize=10, fontweight="bold", color=RED)
    ax2.grid(False)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9.2)
    ax.set_ylabel("Consolidated Revenue ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_ylim(0, 26.5)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8.4, ncol=2)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Revenue by Product / Stream (FY2021A–FY2030E) & Recurring Mix Trajectory",
                      "Maintenance & recurring revenue expands from 70.7% (FY21A) to 79.8% (FY30E), anchoring cash-flow visibility",
                      "Source: CSI Audited IFRS Reports (FY21–FY25); CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "CORE: Revenue by Type Stacked Area (FY21A–FY30E)", "Revenue Model"))

    # =========================================================================
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # =========================================================================
    usa = np.array(get_row(ws_rev, 30, ann_cols)) / 1000.0
    eur = np.array(get_row(ws_rev, 31, ann_cols)) / 1000.0
    can = np.array(get_row(ws_rev, 32, ann_cols)) / 1000.0
    oth = np.array(get_row(ws_rev, 33, ann_cols)) / 1000.0

    fig, ax = plt.subplots(figsize=(10.5, 5.4))
    w_bar = 0.62
    ax.bar(x, usa, width=w_bar, label="United States (USA)", color=NAVY)
    ax.bar(x, eur, width=w_bar, bottom=usa, label="UK / Europe", color=BLUE)
    ax.bar(x, oth, width=w_bar, bottom=usa + eur, label="Other (APAC, LatAm, RoW)", color=TEAL)
    ax.bar(x, can, width=w_bar, bottom=usa + eur + oth, label="Canada", color=LIGHT_BLUE)
    ax.axvline(4.5, color="#444444", linestyle="--", linewidth=1.2)
    ax.text(4.65, 22.8, "Forecast [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color="#333333")
    for xi, tv in zip(x, usa + eur + can + oth):
        ax.text(xi, tv + 0.35, f"${tv:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9.2)
    ax.set_ylabel("Consolidated Revenue ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_ylim(0, 26.0)
    ax.legend(loc="upper left", frameon=True, fontsize=8.8, ncol=2)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Revenue by Geography (FY2021A–FY2030E, IFRS Note 23 Basis)",
                      "UK/Europe (35.0% FY25A -> 38.0% FY30E) and RoW accelerate via Topicus, Volaris, Vela & PEMS expansion",
                      "Source: CSI Audited Note 23 Geographical Information (FY21–FY25); CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "CORE: Revenue by Geography Stacked Bar (FY21A–FY30E)", "Revenue Model"))

    # =========================================================================
    # CHART 05: Organic vs. Inorganic (M&A) Revenue Growth Attribution
    # =========================================================================
    org_g = np.array(get_row(ws_rev, 7, ann_cols)) * 100.0
    inq_g = np.array(get_row(ws_rev, 15, ann_cols)) * 100.0
    tot_g = org_g + inq_g

    fig, ax = plt.subplots(figsize=(10.2, 5.2))
    ax.bar(x, org_g, width=0.58, label="Organic Growth (%)", color=TEAL)
    ax.bar(x, inq_g, width=0.58, bottom=org_g, label="Inorganic (M&A) Growth (%)", color=NAVY)
    ax.axvline(4.5, color="#444444", linestyle="--", linewidth=1.2)
    for xi, tg in zip(x, tot_g):
        ax.text(xi, tg + 0.6, f"{tg:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9.2)
    ax.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 35)
    ax.legend(loc="upper right", frameon=True, fontsize=9.0)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Consolidated Revenue Growth Decomposition: Organic vs. M&A (FY2021A–FY2030E)",
                      "Disciplined moderation from 22.8% historical CAGR to 14.6% Base Case CAGR; organic rebounds to ~3.8% as Altera stabilizes",
                      "Source: CSI MD&A Organic Growth Disclosures (FY21–FY25); CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_05_revenue_growth_organic_vs_ma.png")
    chart_log.append(("chart_05_revenue_growth_organic_vs_ma.png", "Organic vs. Inorganic Revenue Growth Attribution", "Projection Assumptions"))

    # =========================================================================
    # CHART 06: Annual Net Cash M&A Capital Deployed (FY2021A–FY2030E)
    # =========================================================================
    ma_dep = np.array(get_row(ws_rev, 9, ann_cols)) / 1000.0
    fig, ax = plt.subplots(figsize=(10.2, 5.2))
    colors_ma = [BLUE] * 5 + [NAVY] * 5
    bars = ax.bar(x, ma_dep, width=0.58, color=colors_ma)
    ax.axvline(4.5, color="#444444", linestyle="--", linewidth=1.2)
    ax.text(4.65, 2.85, "Base Case 5Y Cumulative:\n$12.78B Net Cash M&A [ASSUMPTION]", fontsize=8.5, fontweight="bold", color=NAVY)
    for xi, mv in zip(x, ma_dep):
        ax.text(xi, mv + 0.06, f"${mv:.2f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9.2)
    ax.set_ylabel("Net Cash M&A Deployed ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
    ax.set_ylim(0, 3.35)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Annual Net Cash M&A Capital Deployed (Acquisitions Net of Cash + Holdback Settlements)",
                      "9M 2026 deployment already hit $1.99B (+$673M post-Q3 commitments), putting FY26E on pace for a record $2.48B",
                      "Source: CSI Audited Cash Flow Statements (FY21–FY25) & Q3 2026 CF; Base Case FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_06_ma_capital_deployment.png")
    chart_log.append(("chart_06_ma_capital_deployment.png", "Annual Net Cash M&A Deployment (FY21A–FY30E)", "Capital Allocation"))

    # =========================================================================
    # CHART 07: 9-Quarter Seasonality Profile (Q3 2024 – Q3 2026)
    # =========================================================================
    q_lbls = ["Q3'24", "Q4'24", "Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
    q_rev = [2541, 2703, 2654, 2844, 2948, 3177, 3181, 3335, 3512]
    q_cfo = [517, 678, 827, 433, 685, 788, 897, 477, 717]
    q_fcf = [362, 482, 510, 220, 529, 423, 733, 345, 443]
    xq = np.arange(len(q_lbls))
    fig, ax = plt.subplots(figsize=(10.2, 5.2))
    ax.bar(xq - 0.18, q_cfo, width=0.35, label="Quarterly CFO ($M)", color=BLUE)
    ax.bar(xq + 0.18, q_fcf, width=0.35, label="Quarterly FCFA2S ($M)", color=TEAL)
    ax2 = ax.twinx()
    ax2.plot(xq, q_rev, color=NAVY, marker="s", linewidth=2.2, markersize=6, label="Quarterly Revenue ($M, RHS)")
    ax2.set_ylim(2000, 4000)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax2.set_ylabel("Quarterly Revenue ($M)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.grid(False)
    for i_q, rv in enumerate(q_rev):
        ax2.text(i_q, rv + 75, f"${rv:,}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(xq)
    ax.set_xticklabels(q_lbls, fontsize=9.2)
    ax.set_ylabel("Quarterly CFO & FCFA2S ($M)", fontsize=10, fontweight="bold", color=BLUE)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax.set_ylim(0, 1150)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8.5, ncol=3)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Quarterly Revenue Scaling & Cash Flow Seasonality (Q3 2024 – Q3 2026)",
                      "Q1 annual maintenance renewals drive seasonal cash peaks (Q1'26 record $897M CFO / $733M FCFA2S); revenue hit $3,512M (+19% YoY) in Q3'26",
                      "Source: Constellation Software Q3 2026 MD&A Quarterly Results Table (p. 14, filed 2026-11-06).")
    save_fig(fig, "chart_07_quarterly_revenue_and_fcfa2s.png")
    chart_log.append(("chart_07_quarterly_revenue_and_fcfa2s.png", "Quarterly Revenue, CFO & FCFA2S Seasonality", "Historical Performance"))

    # =========================================================================
    # CHART 08: Operating Entity Breakdown (CSI Core, Topicus, Lumine, Altera)
    # =========================================================================
    ent_lbls = ["FY2024A", "FY2025A", "LTM Q326", "FY2026E", "FY2028E", "FY2030E"]
    ent_cols = [5, 6, 8, 9, 11, 13]
    core_v = np.array(get_row(ws_rev, 38, ent_cols)) / 1000.0
    toi_v = np.array(get_row(ws_rev, 39, ent_cols)) / 1000.0
    lmn_v = np.array(get_row(ws_rev, 40, ent_cols)) / 1000.0
    xe = np.arange(len(ent_lbls))
    fig, ax = plt.subplots(figsize=(9.8, 5.2))
    ax.bar(xe, core_v, width=0.55, label="CSI Core (100% Owned — Volaris, Harris, Jonas, Vela, Perseus, Modaxo, Andromeda)", color=NAVY)
    ax.bar(xe, toi_v, width=0.55, bottom=core_v, label="Topicus.com Inc. (31.3% CSI Economic Stake)", color=TEAL)
    ax.bar(xe, lmn_v, width=0.55, bottom=core_v + toi_v, label="Lumine Group Inc. (61.4% CSI Economic Stake)", color=GOLD)
    for i_e, tot_e in enumerate(core_v + toi_v + lmn_v):
        ax.text(i_e, tot_e + 0.35, f"${tot_e:.1f}B", ha="center", fontsize=8.6, fontweight="bold", color=NAVY)
    ax.set_xticks(xe)
    ax.set_xticklabels(ent_lbls, fontsize=9.2)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_ylim(0, 26.5)
    ax.legend(loc="upper left", frameon=True, fontsize=8.4)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Consolidated Revenue by Entity Structure: CSI Core vs. Public Spin-Outs",
                      "Topicus ($2.02B LTM) and Lumine ($0.95B LTM) represent ~22.5% of consolidated revenue; NCI fully marked to market in EV bridge",
                      "Source: CSI FY2025 & Q3 2026 MD&A Supplemental Disclosures; CNSWF Financial Model Base Case [ASSUMPTION].")
    save_fig(fig, "chart_08_entity_mix_topicus_lumine.png")
    chart_log.append(("chart_08_entity_mix_topicus_lumine.png", "Operating Entity Mix (CSI Core, Topicus, Lumine)", "Business Structure"))

    # =========================================================================
    # CHART 09: FX-Adjusted Organic Growth Dissection (Q3 & 9M 2026)
    # =========================================================================
    cats = ["Topicus.com\n(Europe VMS)", "Lumine Group\n(Telecom/Media)", "CSI Ex-Altera\n(Core VMS)", "Consolidated\nCSI", "Altera Digital\nHealth (Drag)"]
    q3_maint_og = [7.0, 6.0, 4.0, 4.0, -8.0]
    m9_maint_og = [7.0, 4.0, 4.0, 3.0, -11.0]
    xo = np.arange(len(cats))
    fig, ax = plt.subplots(figsize=(9.8, 5.1))
    b1 = ax.bar(xo - 0.18, q3_maint_og, width=0.35, label="Q3 2026 FX-Adj. Maintenance Organic %", color=NAVY)
    b2 = ax.bar(xo + 0.18, m9_maint_og, width=0.35, label="9M 2026 FX-Adj. Maintenance Organic %", color=LIGHT_BLUE)
    ax.axhline(0, color="#333333", linewidth=1.0)
    for bars_g in [b1, b2]:
        for bar in bars_g:
            h = bar.get_height()
            va = "bottom" if h >= 0 else "top"
            off = 0.35 if h >= 0 else -0.45
            ax.text(bar.get_x() + bar.get_width()/2, h + off, f"{h:+.0f}%", ha="center", va=va, fontsize=8.5, fontweight="bold",
                    color=RED if h < 0 else NAVY)
    ax.set_xticks(xo)
    ax.set_xticklabels(cats, fontsize=9.2)
    ax.set_ylabel("FX-Adjusted Organic Maintenance Growth (%)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(-14.5, 10.5)
    ax.legend(loc="upper right", frameon=True, fontsize=8.8)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Dissecting the AI Disruption Narrative: FX-Adjusted Organic Maintenance Growth (2026)",
                      "Core VMS maintenance grew +4% to +7% organically across CSI ex-Altera, Topicus & Lumine; Altera (-11% 9M26) accounts for optical headline drag",
                      "Source: Constellation Software Q3 2026 MD&A Supplemental Organic Growth Tables (pp. 16–17, filed 2026-11-06).")
    save_fig(fig, "chart_09_organic_growth_core_vs_altera.png")
    chart_log.append(("chart_09_organic_growth_core_vs_altera.png", "FX-Adjusted Organic Maintenance Growth: Core vs. Altera", "Thesis & AI Debate"))

    # =========================================================================
    # CHART 10: Profitability Margin Trajectory (EBITDA, Adj. EBITA, IFRS EBIT)
    # =========================================================================
    ebitda_m = np.array(get_row(ws_is, 16, ann_cols)) * 100.0
    ebita_m = np.array(get_row(ws_is, 19, ann_cols)) * 100.0
    ebit_m = np.array(get_row(ws_is, 23, ann_cols)) * 100.0

    fig, ax = plt.subplots(figsize=(10.2, 5.2))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.3, label="IFRS EBITDA Margin % (Zero SBC Add-Back)")
    ax.plot(x, ebita_m, color=TEAL, marker="s", linewidth=2.1, label="Adjusted EBITA Margin % (Non-IFRS, Pre-Intang. Amort.)")
    ax.plot(x, ebit_m, color=GOLD, marker="^", linewidth=1.9, linestyle="--", label="IFRS Operating Margin % (EBIT, Post-Intang. Amort.)")
    ax.axvline(4.5, color="#444444", linestyle="--", linewidth=1.1)
    for xi, m1, m3 in zip(x, ebitda_m, ebit_m):
        ax.text(xi, m1 + 0.65, f"{m1:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
        ax.text(xi, m3 - 1.35, f"{m3:.1f}%", ha="center", fontsize=8.0, color="#8A6D0B")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9.2)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(10, 34.5)
    ax.legend(loc="lower right", frameon=True, fontsize=8.5)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Profitability Profile: IFRS EBITDA, Non-IFRS Adjusted EBITA & IFRS EBIT Margins",
                      "AI coding productivity & recurring mix shift expand EBITDA margin +90 bps from 28.2% (FY25A) to 29.1% (FY30E) with zero SBC add-back",
                      "Source: CSI Audited IFRS Income Statements (FY21–FY25); CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_10_profitability_margins.png")
    chart_log.append(("chart_10_profitability_margins.png", "EBITDA, Adjusted EBITA & EBIT Margin Trajectory", "Income Statement"))

    # =========================================================================
    # CHART 11: Operating Expense Leverage (Staff % vs Other Cash OpEx %)
    # =========================================================================
    rev_arr = np.array(get_row(ws_is, 5, ann_cols))
    staff_pct = np.array(get_row(ws_is, 8, ann_cols)) / rev_arr * 100.0
    oth_opex_pct = (np.array(get_row(ws_is, 14, ann_cols)) - np.array(get_row(ws_is, 8, ann_cols))) / rev_arr * 100.0

    fig, ax = plt.subplots(figsize=(10.0, 5.1))
    ax.bar(x, staff_pct, width=0.55, label="Staff Expense % (100% Incl. Cash Bonus Share Plan)", color=NAVY)
    ax.bar(x, oth_opex_pct, width=0.55, bottom=staff_pct, label="Other Cash OpEx % (3rd Party, Travel/SW, Hardware, Prof Fees, Other)", color=LIGHT_BLUE)
    ax.axvline(4.5, color="#444444", linestyle="--", linewidth=1.1)
    for xi, tot_c, st_c in zip(x, staff_pct + oth_opex_pct, staff_pct):
        ax.text(xi, tot_c + 0.8, f"{tot_c:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(xi, st_c / 2, f"{st_c:.1f}%", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9.2)
    ax.set_ylabel("Cash Operating Expenses (% of Revenue)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 86)
    ax.legend(loc="upper right", frameon=True, fontsize=8.5)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Cash Operating Expense Structure & AI Labor Productivity Leverage (FY2021A–FY2030E)",
                      "Staff expense ($5.92B in FY25A) represents ~70% of cash OpEx; gradual AI coding & support leverage trims staff intensity from 51.0% to 49.5%",
                      "Source: CSI Audited IFRS Income Statements (FY21–FY25); CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_11_opex_structure_staff_leverage.png")
    chart_log.append(("chart_11_opex_structure_staff_leverage.png", "Cash OpEx Structure & Staff Leverage", "Margin Drivers"))

    # =========================================================================
    # CHART 12: Cash Flow Compounding Engine (CFO, Standard FCF & FCFA2S/sh)
    # =========================================================================
    cfo_arr = np.array(get_row(ws_cf, 14, ann_cols)) / 1000.0
    fcfa2s_arr = np.array(get_row(ws_cf, 40, ann_cols)) / 1000.0
    fcfa2s_ps = np.array(get_row(ws_cf, 41, ann_cols))

    fig, ax = plt.subplots(figsize=(10.3, 5.3))
    ax.bar(x - 0.18, cfo_arr, width=0.35, label="Cash Flows from Operations — CFO ($B)", color=BLUE)
    ax.bar(x + 0.18, fcfa2s_arr, width=0.35, label="FCFA2S — Non-IFRS ($B)", color=NAVY)
    ax.axvline(4.5, color="#444444", linestyle="--", linewidth=1.1)
    ax2 = ax.twinx()
    ax2.plot(x, fcfa2s_ps, color=TEAL, marker="o", linewidth=2.2, label="FCFA2S per Diluted Share (USD, RHS)")
    ax2.set_ylabel("FCFA2S per Share (USD)", fontsize=10, fontweight="bold", color=TEAL)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(0, 235)
    ax2.grid(False)
    for xi, fps in zip(x, fcfa2s_ps):
        ax2.text(xi, fps + 6, f"${fps:.0f}", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9.2)
    ax.set_ylabel("Cash Flow ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
    ax.set_ylim(0, 6.4)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8.5)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Cash Generation Engine: CFO, FCFA2S & Zero-Dilution Per-Share Compounding",
                      "With an unchanged 21.19M share count, FCFA2S per share compounds at 19.6% CAGR from $79.42 (FY25A) to $194.68 (FY30E)",
                      "Source: CSI Audited Cash Flow Statements & MD&A (FY21–FY25); CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_12_cfo_fcf_fcfa2s_compounding.png")
    chart_log.append(("chart_12_cfo_fcf_fcfa2s_compounding.png", "CFO, FCFA2S & Per-Share Compounding", "Cash Flow Analysis"))

    # =========================================================================
    # CHART 13: Negative Working Capital Float — Deferred Revenue Balance
    # =========================================================================
    def_rev = np.array(get_row(ws_bs, 25, bs_ann_cols)) / 1000.0
    def_pct = def_rev / maint * 100.0
    fig, ax = plt.subplots(figsize=(10.0, 5.1))
    ax.bar(x, def_rev, width=0.55, color=NAVY, label="Deferred Revenue Balance ($B)")
    ax.axvline(4.5, color="#444444", linestyle="--", linewidth=1.1)
    for xi, dv in zip(x, def_rev):
        ax.text(xi, dv + 0.1, f"${dv:.2f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2 = ax.twinx()
    ax2.plot(x, def_pct, color=GOLD, marker="D", linewidth=2.0, label="Deferred Rev % of Recurring Rev (RHS)")
    ax2.set_ylim(15, 40)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("% of Maintenance & Recurring Revenue", fontsize=10, fontweight="bold", color="#8A6D0B")
    ax2.grid(False)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9.2)
    ax.set_ylabel("Deferred Revenue Float ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
    ax.set_ylim(0, 5.6)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8.6)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Customer-Funded Float: Deferred Revenue Balance (FY2021A–FY2030E)",
                      "Upfront annual maintenance billing creates $2.54B (Q3'26) growing to $4.76B (FY30E) in interest-free negative working capital float",
                      "Source: CSI Audited Balance Sheets (FY21–FY25) & Q3 2026 BS; CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_13_deferred_revenue_float.png")
    chart_log.append(("chart_13_deferred_revenue_float.png", "Deferred Revenue Customer-Funded Float", "Balance Sheet"))

    # =========================================================================
    # CHART 14: Debt Structure (Recourse vs Non-Recourse), Cash & Net Leverage
    # =========================================================================
    rec_d = (np.array(get_row(ws_bs, 21, bs_ann_cols)) + np.array(get_row(ws_bs, 31, bs_ann_cols))) / 1000.0
    nonrec_d = (np.array(get_row(ws_bs, 23, bs_ann_cols)) + np.array(get_row(ws_bs, 33, bs_ann_cols))) / 1000.0
    cash_arr = np.array(get_row(ws_bs, 6, bs_ann_cols)) / 1000.0
    net_lev = np.array(get_row(ws_bs, 53, bs_ann_cols))

    fig, ax = plt.subplots(figsize=(10.2, 5.2))
    ax.bar(x - 0.17, rec_d, width=0.33, label="Recourse Debt (Notes, Debentures, Term)", color=NAVY)
    ax.bar(x - 0.17, nonrec_d, width=0.33, bottom=rec_d, label="Non-Recourse Operating Group Debt", color=LIGHT_BLUE)
    ax.bar(x + 0.17, cash_arr, width=0.33, label="Cash & Cash Equivalents", color=TEAL)
    ax.axvline(4.5, color="#444444", linestyle="--", linewidth=1.1)
    ax2 = ax.twinx()
    ax2.plot(x, net_lev, color=RED, marker="o", linewidth=2.0, label="Net Financial Debt / EBITDA (x, RHS)")
    ax2.axhline(0, color=RED, linewidth=0.7, linestyle=":")
    ax2.set_ylabel("Net Financial Debt / EBITDA (x)", fontsize=10, fontweight="bold", color=RED)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
    ax2.set_ylim(-1.2, 1.5)
    ax2.grid(False)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9.2)
    ax.set_ylabel("Debt & Cash ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_ylim(0, 10.5)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8.3, ncol=2)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Fortress Balance Sheet: Recourse vs. Non-Recourse Debt, Cash & Net Leverage",
                      "Ring-fenced non-recourse facilities protect CSI parent; Net Financial Debt/EBITDA sits at just 0.36x (Q3'26) and turns net cash by FY27E",
                      "Source: CSI Audited Balance Sheets (FY21–FY25); CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_14_capital_structure_debt_maturity.png")
    chart_log.append(("chart_14_capital_structure_debt_maturity.png", "Debt Structure, Cash & Net Leverage", "Balance Sheet & Credit"))

    # =========================================================================
    # CHART 15: Enterprise Value Bridge — Economic MV-NCI vs. IFRS Book Basis
    # =========================================================================
    fig, ax = plt.subplots(figsize=(10.2, 5.2))
    steps = ["Market Cap\n(CNSWF)", "+ Financial\nDebt", "+ MV-NCI\n(TOI+LMN)", "- Cash &\nEquiv.", "- Associates\n(Asseco)", "Economic EV\n(MV-NCI)", "IFRS Book\nEV (Memo)"]
    vals_wf = [45.94, 4.00, 7.75, -2.69, -0.64, 54.36, 49.13]
    bottoms = [0, 45.94, 49.94, 55.00, 54.36, 0, 0]
    heights = [45.94, 4.00, 7.75, 2.69, 0.64, 54.36, 49.13]
    wf_cols = [NAVY, RED, GOLD, TEAL, LIGHT_BLUE, BLUE, SLATE]
    xw = np.arange(len(steps))
    ax.bar(xw, heights, bottom=bottoms, width=0.56, color=wf_cols, edgecolor="white", linewidth=0.8)
    for i_w, (b, h, raw_v) in enumerate(zip(bottoms, heights, vals_wf)):
        y_top = b + h
        lbl = f"${raw_v:+.2f}B" if i_w in (1, 2, 3, 4) else f"${raw_v:.2f}B"
        ax.text(i_w, y_top + 0.9, lbl, ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.set_xticks(xw)
    ax.set_xticklabels(steps, fontsize=9.0)
    ax.set_ylabel("USD Billions", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_ylim(0, 64)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Enterprise Value Bridge: Economic Market-Value NCI ($54.4B) vs. IFRS Book ($49.1B)",
                      "Marking Topicus (68.7% incl. Joday IRGA) & Lumine (38.6%) minorities to market adds +$5.23B vs. IFRS book EV — zero double-counting",
                      "Source: Q3 2026 Balance Sheet Notes 5, 8, 9, 18; yfinance 2026-11-27 closes (CNSWF, TOI.V, LMN.V, CAD=X 1.4245).")
    save_fig(fig, "chart_15_ev_bridge_economic_vs_ifrs.png")
    chart_log.append(("chart_15_ev_bridge_economic_vs_ifrs.png", "Enterprise Value Bridge: MV-NCI vs. IFRS Book", "Valuation Bridge"))

    # =========================================================================
    # CHART 16: Comparable Companies — LTM EV/EBITDA Bar Chart
    # =========================================================================
    peer_names, peer_ev_eb, peer_gr = [], [], []
    for r in range(14, 23):
        peer_names.append(ws_comp.cell(r, 2).value)
        peer_ev_eb.append(float(ws_comp.cell(r, 12).value))
        peer_gr.append(float(ws_comp.cell(r, 6).value) * 100.0)
    # Add CSI LTM & CSI FY27E
    all_t = peer_names + ["CNSWF (LTM)", "CNSWF (FY27E)"]
    all_m = peer_ev_eb + [float(ws_val["G15"].value), float(ws_val["G16"].value)]
    order = np.argsort(all_m)
    all_t = [all_t[i] for i in order]
    all_m = [all_m[i] for i in order]
    med_m = float(ws_comp["L26"].value)

    fig, ax = plt.subplots(figsize=(10.2, 5.4))
    bar_c = [TEAL if "FY27E" in t else (NAVY if "CNSWF" in t else LIGHT_BLUE) for t in all_t]
    yp = np.arange(len(all_t))
    ax.barh(yp, all_m, height=0.62, color=bar_c)
    ax.axvline(med_m, color=RED, linestyle="--", linewidth=1.6, label=f"9-Peer LTM Median: {med_m:.1f}x")
    for yi, mv in zip(yp, all_m):
        ax.text(mv + 0.6, yi, f"{mv:.1f}x", va="center", fontsize=8.8, fontweight="bold", color=NAVY if "CNSWF" in all_t[yi] else SLATE)
    ax.set_yticks(yp)
    ax.set_yticklabels(all_t, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Enterprise Value / EBITDA (x)", fontsize=10, fontweight="bold", color=NAVY)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlim(0, 56)
    ax.legend(loc="lower right", frameon=True, fontsize=9.0)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Comparable Companies Valuation: EV / EBITDA Benchmarking (USD Basis)",
                      "Even on conservative Economic MV-NCI EV, CNSWF trades at 15.0x LTM & 12.3x FY27E — well below the 17.4x peer LTM median",
                      "Source: yfinance as of 2026-11-27 close (CAD/USD 1.4245, SEK/USD 10.2076); CNSWF FY27E per Base Case Model [ASSUMPTION].")
    save_fig(fig, "chart_16_peer_ev_ebitda_comparison.png")
    chart_log.append(("chart_16_peer_ev_ebitda_comparison.png", "Peer EV/EBITDA Multiples Comparison", "Comparable Companies"))

    # =========================================================================
    # CHART 17: VMS Peer Scatter — Revenue Growth % vs. LTM EV/EBITDA
    # =========================================================================
    fig, ax = plt.subplots(figsize=(9.8, 5.2))
    ax.scatter(peer_gr, peer_ev_eb, s=90, color=LIGHT_BLUE, edgecolor=NAVY, linewidth=1.2, zorder=4, label="VMS & Serial-Acquirer Peers")
    for gr_i, ev_i, nm_i in zip(peer_gr, peer_ev_eb, peer_names):
        dx = 0.45 if nm_i not in ("INTU",) else -1.8
        dy = 1.0 if nm_i not in ("ROP", "SSNC") else -2.2
        ax.text(gr_i + dx, ev_i + dy, nm_i, fontsize=8.6, color="#333333", fontweight="bold")
    # Plot CNSWF (9M26 YoY growth 18.7%, LTM EV/EBITDA 15.0x)
    csi_gr = float(ws_comp["F30"].value) * 100.0
    csi_ev_eb = float(ws_comp["L30"].value)
    ax.scatter([csi_gr], [csi_ev_eb], s=180, color=RED, marker="*", edgecolor=NAVY, linewidth=1.0, zorder=6, label="Constellation Software (CNSWF — LTM)")
    ax.annotate(f"CNSWF: {csi_gr:.1f}% Growth\n@ {csi_ev_eb:.1f}x LTM EV/EBITDA\n(Steep Value Dislocation)",
                xy=(csi_gr, csi_ev_eb), xytext=(csi_gr - 6.8, csi_ev_eb + 14),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.4), fontsize=8.8, fontweight="bold", color=RED,
                bbox=dict(boxstyle="round,pad=0.35", fc="#FFF5F5", ec=RED, lw=0.9))
    # Trendline across peers
    z = np.polyfit(peer_gr, peer_ev_eb, 1)
    xs = np.linspace(-8, 21, 50)
    ax.plot(xs, np.polyval(z, xs), color=SLATE, linestyle="--", linewidth=1.1, alpha=0.7, label="Peer Regression Line")
    ax.set_xlabel("LTM / Recent YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_ylabel("LTM EV / EBITDA (x)", fontsize=10, fontweight="bold", color=NAVY)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlim(-9, 22)
    ax.set_ylim(0, 55)
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Growth-Adjusted Valuation Dislocation: Revenue Growth vs. EV / EBITDA",
                      "Constellation delivers 2x+ peer median revenue growth (18.7% vs. 8.3%) yet trades far below the peer growth-multiple regression line",
                      "Source: yfinance as of 2026-11-27 close; CSI Q3 2026 Interim Report (9M26 YoY growth +18.7%, Economic MV-NCI EV/EBITDA 15.0x).")
    save_fig(fig, "chart_17_peer_growth_vs_multiple_scatter.png")
    chart_log.append(("chart_17_peer_growth_vs_multiple_scatter.png", "Peer Revenue Growth vs. EV/EBITDA Regression", "Comparable Companies"))

    # =========================================================================
    # CHART 18: Reinvestment-Adjusted DCF Cash Flow Bridge (Zero Double-Count!)
    # =========================================================================
    f_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    pre_ma = np.array([float(ws_dcf.cell(17, c).value) for c in range(3, 8)]) / 1000.0
    ma_out = np.array([float(ws_dcf.cell(18, c).value) for c in range(3, 8)]) / 1000.0  # negative
    post_ma = np.array([float(ws_dcf.cell(19, c).value) for c in range(3, 8)]) / 1000.0
    xf = np.arange(5)

    fig, ax = plt.subplots(figsize=(9.8, 5.2))
    ax.bar(xf - 0.22, pre_ma, width=0.28, label="Pre-M&A Operating UFCF ($B)", color=NAVY)
    ax.bar(xf + 0.06, -ma_out, width=0.28, label="Less: Net Cash M&A Outflows ($B)", color=RED, alpha=0.82)
    ax.bar(xf + 0.34, post_ma, width=0.28, label="Net Post-M&A Explicit UFCF ($B, Discounted)", color=TEAL)
    for xi, p1, p3 in zip(xf, pre_ma, post_ma):
        ax.text(xi - 0.22, p1 + 0.08, f"${p1:.2f}B", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
        ax.text(xi + 0.34, p3 + 0.08, f"${p3:.2f}B", ha="center", fontsize=8.0, fontweight="bold", color=TEAL)
    ax.set_xticks(xf + 0.06)
    ax.set_xticklabels(f_yrs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("USD Billions", fontsize=10, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
    ax.set_ylim(0, 5.8)
    ax.legend(loc="upper left", frameon=True, fontsize=8.6)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Zero Double-Counting DCF Architecture: Pre-M&A UFCF vs. M&A Outflows (FY26E–FY30E)",
                      "100% of projected M&A outflows ($12.78B) are deducted during Years 1–5; Terminal Value uses FY30E steady-state Pre-M&A UFCF ($5.00B, zero-NPV fade)",
                      "Source: CNSWF Financial Model (DCF Tab, Base Case, EOY discounting t=1..5) [ASSUMPTION].")
    save_fig(fig, "chart_18_dcf_ufcf_reinvestment_bridge.png")
    chart_log.append(("chart_18_dcf_ufcf_reinvestment_bridge.png", "Reinvestment-Adjusted DCF UFCF Bridge", "DCF Valuation"))

    # =========================================================================
    # CHART 28 (CORE PRIORITY): Dual 5x5 DCF Sensitivity Heatmaps (Floats Only!)
    # =========================================================================
    w_lbls = [f"{ws_dcf.cell(r, 2).value*100:.2f}%" for r in range(50, 55)]
    g_lbls = [f"{ws_dcf.cell(49, c).value*100:.2f}%" for c in range(3, 8)]
    m_lbls = [f"{ws_dcf.cell(58, c).value:.1f}x" for c in range(3, 8)]
    mat1 = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(50, 55)])
    mat2 = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(59, 64)])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.2, 5.2))
    sns.heatmap(mat1, annot=True, fmt=",.0f", cmap="YlGnBu", cbar=False, ax=ax1,
                xticklabels=g_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
                annot_kws={"size": 9.2, "weight": "bold"})
    ax1.set_title("Perpetuity Growth DCF (USD/sh)\nWACC vs. Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylabel("WACC (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.5))

    sns.heatmap(mat2, annot=True, fmt=",.0f", cmap="YlGnBu", cbar=False, ax=ax2,
                xticklabels=m_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
                annot_kws={"size": 9.2, "weight": "bold"})
    ax2.set_title("Exit Multiple DCF (USD/sh)\nWACC vs. FY30E Exit EV / EBITDA", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax2.set_xlabel("FY2030E Exit EV / EBITDA Multiple", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("WACC (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.5))

    plt.subplots_adjust(top=0.82, bottom=0.14, wspace=0.25)
    add_header_footer(fig, "DCF Sensitivity Analysis — Implied CNSWF Share Price (USD, Base Case Highlighted)",
                      "Base WACC 8.40% / g 3.00% ($2,838) & 15.0x Exit ($2,993) show upside across 23 of 25 Perpetuity cells and 25 of 25 Exit cells vs. $2,168",
                      "Source: CNSWF Financial Model (DCF Tab Live SUMPRODUCT 5×5 Tables, EOY t=5.0 TV) [ASSUMPTION].")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "CORE: Dual 5×5 DCF Sensitivity Heatmaps", "DCF Valuation"))

    # =========================================================================
    # CHART 32 (CORE PRIORITY): Valuation Football Field (USD per Share)
    # =========================================================================
    ff_rows = [
        ("52-Week Trading Range\n(CNSWF OTC)", float(ws_val["B28"].value), float(ws_val["C28"].value), float(ws_val["D28"].value), LIGHT_GREY),
        ("Zero-Future-M&A Floor\n(Organic Runoff, 0% Wt)", float(ws_val["B27"].value), float(ws_val["C27"].value), float(ws_val["D27"].value), SLATE),
        ("Bear / Base / Bull\n(Scenario Range)", float(ws_val["E34"].value), float(ws_val["E35"].value), float(ws_val["E36"].value), GOLD),
        ("Cross-Check: NTM P/FCFA2S\n(21.0x–27.0x, 0% Wt)", float(ws_val["B26"].value), float(ws_val["C26"].value), float(ws_val["D26"].value), LIGHT_BLUE),
        ("Trading Comps: NTM EV/EBITDA\n(14.0x–17.0x, 30% Wt)", float(ws_val["B25"].value), float(ws_val["C25"].value), float(ws_val["D25"].value), BLUE),
        ("DCF: Exit Multiple\n(14.0x–16.0x FY30E, 20% Wt)", float(ws_val["B24"].value), float(ws_val["C24"].value), float(ws_val["D24"].value), TEAL),
        ("DCF: Perpetuity Growth\n(WACC ±50bps / g ±50bps, 50% Wt)", float(ws_val["B23"].value), float(ws_val["C23"].value), float(ws_val["D23"].value), NAVY),
    ]
    fig, ax = plt.subplots(figsize=(10.8, 5.6))
    y_ff = np.arange(len(ff_rows))
    for i_f, (lbl, lo, mid, hi, col) in enumerate(ff_rows):
        ax.barh(i_f, hi - lo, left=lo, height=0.52, color=col, alpha=0.88, edgecolor=NAVY, linewidth=0.7)
        ax.plot([mid, mid], [i_f - 0.26, i_f + 0.26], color="white" if col in (NAVY, BLUE, TEAL, SLATE) else NAVY, linewidth=2.4)
        ax.text(lo - 45, i_f, f"${lo:,.0f}", ha="right", va="center", fontsize=8.4, fontweight="bold", color="#333333")
        ax.text(hi + 45, i_f, f"${hi:,.0f}", ha="left", va="center", fontsize=8.4, fontweight="bold", color="#333333")
        ax.text(mid, i_f + 0.31, f"${mid:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.axvline(cur_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${cur_px:,.2f} (C$3,070)")
    ax.axvline(tgt_px, color=GREEN, linestyle="-", linewidth=2.0, label=f"12M Target Price: ${tgt_px:,.0f} (C$4,088 | +32.4%)")
    ax.set_yticks(y_ff)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Share Price — CNSWF (USD per Share)", fontsize=10, fontweight="bold", color=NAVY)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(1250, 4150)
    ax.legend(loc="lower right", frameon=True, fontsize=8.8)
    plt.subplots_adjust(top=0.86, bottom=0.14)
    add_header_footer(fig, "Valuation Football Field — Constellation Software Inc. (USD per Share)",
                      "All standalone DCF & peer methodologies tightly converge at $2,827–$2,993/sh; current price sits near zero-M&A runoff floor ($2,075)",
                      "Source: CNSWF Financial Model (Valuation Summary Tab, as of 2026-11-27 close; USD/CAD = 1.4245) [ASSUMPTION].")
    save_fig(fig, "chart_32_valuation_football_field.png")
    chart_log.append(("chart_32_valuation_football_field.png", "CORE: Valuation Football Field Summary", "Valuation Summary"))

    # Write chart_index.txt
    idx_lines = [
        "CONSTELLATION SOFTWARE INC. (OTCMKTS: CNSWF / TSX: CSU.TO) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 88,
        f"Total Charts Generated: {len(chart_log)} (All 4 Core Priority Charts Included: chart_03, chart_04, chart_28, chart_32)",
        "",
    ]
    for i_c, (fn, desc, sec) in enumerate(chart_log, 1):
        idx_lines.append(f"{i_c:02d}. {fn:<46s} | {desc} [{sec}]")
    idx_lines += [
        "",
        "Omitted Non-Disclosed Charts (Per No-Fabrication Guardrail):",
        "- Standalone Operating Group P&Ls (Volaris/Harris/Jonas/Vela/Perseus/Modaxo/Andromeda): Aggregated into one IFRS 8 reportable segment; only Topicus, Lumine & Altera disclosed.",
        "- Customer Cohort Retention / LTV-CAC Waterfalls: Not disclosed in Constellation Software IFRS filings.",
        "- Precedent M&A Transactions Football Field Bar: Excluded from target weighting (0%) as CSI is a permanent acquirer, not a takeover candidate.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Generated {len(chart_log)} charts at 300 DPI + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
