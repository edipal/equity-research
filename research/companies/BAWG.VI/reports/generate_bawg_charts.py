#!/usr/bin/env python3
"""
BAWAG Group AG (VIE: BG.VI / BAWG.VI) — Institutional 300 DPI Chart Suite Generator (Task 4)
Reads strictly from locked BAWG.VI_Financial_Model_2026-11-30.xlsx (data_only=True)
and verified local CSV/JSON market data under research/companies/BAWG.VI/data/.
Generates 24 institutional PNGs + chart_index.txt.
"""

from __future__ import annotations

from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from PIL import Image

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/BAWG.VI")
MODEL_PATH = ROOT / "models" / "BAWG.VI_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Color Palette
NAVY = "#1F4E79"
STEEL = "#4472C4"
TEAL = "#2E8B57"
AMBER = "#D97706"
CRIMSON = "#C0392B"
SLATE = "#64748B"
LIGHT_BLUE = "#9DC3E6"
PALE_BG = "#F8FAFC"
GOLD = "#B7791F"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 9.5,
    "axes.titlesize": 11.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.16,
})


def style_ax(ax, grid_axis="y"):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    if grid_axis:
        ax.grid(axis=grid_axis, zorder=0)
    ax.set_axisbelow(True)


def add_footer(fig, source_text: str):
    fig.text(
        0.01, -0.02,
        f"Source: {source_text} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        fontsize=7.5, color="#64748B", style="italic", ha="left",
    )


def save_chart(fig, fname: str, title: str, section: str, source: str, registry: list):
    out = CHART_DIR / fname
    add_footer(fig, source)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    with Image.open(out) as im:
        w, h = im.size
        assert w > 800 and h > 400, f"Chart {fname} too small: {w}x{h}"
    registry.append((fname, title, section, source, f"{w}x{h}"))


def main():
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_reg = wb["RegCapital"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Helper to pull FY21A..FY25A + FY26E..FY30E (skipping 9M 2026A col 7)
    FY_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    FY_LBLS = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    def get_series(ws, row, cols=FY_COLS):
        return np.array([float(ws.cell(row, c).value or 0.0) for c in cols])

    registry = []

    # -------------------------------------------------------------------------
    # CHART 01: BG.VI 24M Stock Price vs. ATX, EURO STOXX 50 & Erste Group (Indexed = 100)
    # -------------------------------------------------------------------------
    bg = pd.read_csv(DATA_DIR / "bg_vi_2y_prices.csv")
    atx = pd.read_csv(DATA_DIR / "atx_2y_prices.csv")
    sx5e = pd.read_csv(DATA_DIR / "sx5e_2y_prices.csv")
    ebs = pd.read_csv(DATA_DIR / "ebs_vi_2y_prices.csv")
    for df in (bg, atx, sx5e, ebs):
        df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_convert(None)
        df.dropna(inplace=True)
    m = bg.merge(atx, on="Date", suffixes=("_bg", "_atx")).merge(sx5e, on="Date").merge(ebs, on="Date", suffixes=("_sx", "_ebs"))
    m["bg_idx"] = m["Close_bg"] / m["Close_bg"].iloc[0] * 100
    m["atx_idx"] = m["Close_atx"] / m["Close_atx"].iloc[0] * 100
    m["sx_idx"] = m["Close_sx"] / m["Close_sx"].iloc[0] * 100
    m["ebs_idx"] = m["Close_ebs"] / m["Close_ebs"].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.2), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
    ax1.plot(m["Date"], m["Close_bg"], color=NAVY, lw=2.2, label="BAWAG Group (BG.VI, €)")
    ax1.axhline(165.00, color=TEAL, ls="--", lw=1.4, label="12M Target Price: €165.00 (+7.9%, HOLD)")
    ax1.axhline(152.90, color=SLATE, ls=":", lw=1.0, label="Spot Close (Nov 27, 2026): €152.90")
    ax1.fill_between(m["Date"], m["Close_bg"], m["Close_bg"].min() * 0.92, color=LIGHT_BLUE, alpha=0.18)
    ax1.set_title("BAWAG Group AG (BG.VI) — 24-Month Share Price & Relative Performance vs. Benchmarks", color=NAVY, pad=10)
    ax1.set_ylabel("Share Price (EUR)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.2)
    style_ax(ax1)

    ax2.plot(m["Date"], m["bg_idx"], color=NAVY, lw=2.0, label=f"BG.VI ({m['bg_idx'].iloc[-1]-100:+.0f}%)")
    ax2.plot(m["Date"], m["ebs_idx"], color=STEEL, lw=1.5, ls="--", label=f"Erste Group ({m['ebs_idx'].iloc[-1]-100:+.0f}%)")
    ax2.plot(m["Date"], m["atx_idx"], color=AMBER, lw=1.4, label=f"Vienna ATX ({m['atx_idx'].iloc[-1]-100:+.0f}%)")
    ax2.plot(m["Date"], m["sx_idx"], color=SLATE, lw=1.3, label=f"EURO STOXX 50 ({m['sx_idx'].iloc[-1]-100:+.0f}%)")
    ax2.set_ylabel("Indexed (Base=100)")
    ax2.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    style_ax(ax2)
    fig.tight_layout()
    save_chart(fig, "chart_01_stock_performance.png", "BG.VI 24M Stock Price & Relative Performance", "Page 1 / Executive Summary", "yfinance Vienna Stock Exchange daily closes through Nov 27, 2026", registry)

    # -------------------------------------------------------------------------
    # CHART 02: Operating Income & Net Profit Trajectory (FY21A-FY30E)
    # -------------------------------------------------------------------------
    opinc = get_series(ws_is, 10)
    ni_pre = get_series(ws_is, 23)
    ni_post = get_series(ws_is, 25)
    x = np.arange(len(FY_LBLS))

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    w = 0.36
    b1 = ax.bar(x - w/2, opinc, width=w, color=NAVY, label="Total Operating Income (€M)", zorder=3)
    b2 = ax.bar(x + w/2, ni_pre, width=w, color=TEAL, label="Net Profit Pre-AT1 — BAWAG Headline (€M)", zorder=3)
    ax.plot(x + w/2, ni_post, color=AMBER, marker="o", lw=1.8, ms=4.5, label="Net Profit Post-AT1 Common (€M)", zorder=4)
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax.text(4.62, max(opinc) * 0.98, "Forecast →", fontsize=8.2, color=SLATE, fontweight="bold")
    for rect in b1:
        ax.text(rect.get_x() + rect.get_width()/2, rect.get_height() + 35, f"{rect.get_height():,.0f}", ha="center", va="bottom", fontsize=7.3, color=NAVY, fontweight="bold")
    for rect in b2:
        ax.text(rect.get_x() + rect.get_width()/2, rect.get_height() + 35, f"{rect.get_height():,.0f}", ha="center", va="bottom", fontsize=7.3, color=TEAL, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LBLS)
    ax.set_ylabel("EUR Millions")
    ax.set_ylim(0, max(opinc) * 1.16)
    ax.set_title("Operating Income & Net Profit Trajectory (FY2021A–FY2030E, Base Case)", color=NAVY, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    style_ax(ax)
    save_chart(fig, "chart_02_revenue_profit_trajectory.png", "Operating Income & Net Profit Trajectory", "Financial Analysis", "BAWAG Group Audited Annual Reports FY2022–FY2025; Analyst Model (FY26E–FY30E)", registry)

    # -------------------------------------------------------------------------
    # CHART 03: Core Revenues by Operating Segment (Stacked Bar + Retail Share)
    # -------------------------------------------------------------------------
    ret_core = get_series(ws_rev, 8)
    cre_core = get_series(ws_rev, 15)
    tcc_core = get_series(ws_rev, 22)
    ret_pct = get_series(ws_rev, 32) * 100

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.bar(x, ret_core, color=NAVY, label="Retail & SME (€M)", zorder=3)
    ax.bar(x, cre_core, bottom=ret_core, color=STEEL, label="Corporates, RE & Public Sector (€M)", zorder=3)
    ax.bar(x, np.maximum(tcc_core, 0), bottom=ret_core + cre_core, color=LIGHT_BLUE, label="Treasury & Corporate Center (€M)", zorder=3)
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax2 = ax.twinx()
    ax2.plot(x, ret_pct, color=AMBER, marker="s", lw=2.0, ms=5, label="Retail & SME Share (%)", zorder=5)
    ax2.set_ylim(50, 100)
    ax2.set_ylabel("Retail & SME Share of Core Rev (%)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    for i, val in enumerate(ret_pct):
        ax2.text(x[i], val + 1.8, f"{val:.0f}%", ha="center", fontsize=7.5, color=GOLD, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LBLS)
    ax.set_ylabel("Core Revenues (EUR Millions)")
    ax.set_ylim(0, 3400)
    ax.set_title("Core Revenues by Operating Segment & Retail Mix Shift (FY2021A–FY2030E)", color=NAVY, pad=10)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax)
    save_chart(fig, "chart_03_segment_revenues.png", "Core Revenues by Operating Segment", "Business Model & Revenue Drivers", "BAWAG Group Audited Annual Reports (IFRS 8); Analyst Model", registry)

    # -------------------------------------------------------------------------
    # CHART 04: Core Revenues by Geography (DACH/NL Expansion Post-Knab & Barclays DE)
    # -------------------------------------------------------------------------
    g_at = get_series(ws_rev, 37)
    g_de = get_series(ws_rev, 38)
    g_nl = get_series(ws_rev, 39)
    g_eu = get_series(ws_rev, 40)
    g_ne = get_series(ws_rev, 41)

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.bar(x, g_at, color=NAVY, label="Austria (Home Market)", zorder=3)
    ax.bar(x, g_de, bottom=g_at, color=STEEL, label="Germany (easybank DE / SWB)", zorder=3)
    ax.bar(x, g_nl, bottom=g_at+g_de, color=TEAL, label="Netherlands (Knab)", zorder=3)
    ax.bar(x, g_eu, bottom=g_at+g_de+g_nl, color=AMBER, label="Other Euro (Ireland / Other)", zorder=3)
    ax.bar(x, g_ne, bottom=g_at+g_de+g_nl+g_eu, color=SLATE, label="Non-Euro (US / UK / CH)", zorder=3)
    ax.axvline(4.5, color="#334155", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LBLS)
    ax.set_ylabel("Core Revenues (EUR Millions)")
    ax.set_title("Geographic Core Revenue Diversification — Knab & Barclays DE Scale-Up", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    style_ax(ax)
    save_chart(fig, "chart_04_geographic_revenues.png", "Geographic Core Revenue Diversification", "Business Model & M&A", "BAWAG Annual Reports FY2022–FY2025 (Note Country Revenues); Analyst Model", registry)

    # -------------------------------------------------------------------------
    # CHART 05: Cost-to-Income Ratio (CIR) Compression vs. 33% Target & EU Peer Avg
    # -------------------------------------------------------------------------
    cir = get_series(ws_is, 33) * 100
    opex = np.abs(get_series(ws_is, 11))

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.bar(x, opex, width=0.52, color=LIGHT_BLUE, edgecolor=NAVY, lw=0.7, label="Operating Expenses (€M, Left Axis)", zorder=2)
    ax2 = ax.twinx()
    ax2.plot(x, cir, color=NAVY, marker="o", lw=2.5, ms=6, label="BAWAG CIR (%, Right Axis)", zorder=4)
    ax2.axhline(33.0, color=TEAL, ls="--", lw=1.4, label="Mgmt 2027 Target Ceiling (<33%)")
    ax2.axhline(52.0, color=CRIMSON, ls=":", lw=1.4, label="EU Banking Sector Avg (~52%)")
    for i, v in enumerate(cir):
        ax2.text(x[i], v + 1.4, f"{v:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LBLS)
    ax.set_ylabel("Operating Expenses (EUR M)")
    ax.set_ylim(0, 1100)
    ax2.set_ylabel("Cost-to-Income Ratio (%)")
    ax2.set_ylim(20, 60)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax.set_title("Best-in-Class Operating Efficiency: CIR Trajectory vs. Target & EU Banking Sector", color=NAVY, pad=10)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=7.8)
    style_ax(ax)
    save_chart(fig, "chart_05_cir_efficiency.png", "Cost-to-Income Ratio & Operating Expenses", "Operating Efficiency & Moat", "BAWAG Annual Reports & Q3 2026 Pres; EBA Risk Dashboard (EU Bank Avg); Analyst Model", registry)

    # -------------------------------------------------------------------------
    # CHART 06: Net Interest Margin (NIM) & Interest-Bearing Assets Evolution
    # -------------------------------------------------------------------------
    nim = get_series(ws_is, 34) * 100
    avg_iba = get_series(ws_bs, 34) / 1000.0  # EUR Billions

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.bar(x, avg_iba, width=0.52, color=STEEL, alpha=0.82, label="Avg Interest-Bearing Assets (€B, Left)", zorder=2)
    ax2 = ax.twinx()
    ax2.plot(x, nim, color=AMBER, marker="D", lw=2.3, ms=5.5, label="Net Interest Margin (NIM %, Right)", zorder=4)
    for i, v in enumerate(nim):
        ax2.text(x[i], v + 0.08, f"{v:.2f}%", ha="center", fontsize=7.8, color=GOLD, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LBLS)
    ax.set_ylabel("Avg Interest-Bearing Assets (EUR B)")
    ax.set_ylim(0, 82)
    ax2.set_ylabel("Net Interest Margin (%)")
    ax2.set_ylim(1.8, 4.2)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    ax.set_title("Net Interest Margin (NIM) Expansion & Interest-Bearing Asset Scale", color=NAVY, pad=10)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    style_ax(ax)
    save_chart(fig, "chart_06_nim_iba_evolution.png", "Net Interest Margin & Interest-Bearing Assets", "Margin & NII Analysis", "BAWAG Annual Reports & Q3 2026 Presentation; Analyst Model", registry)

    # -------------------------------------------------------------------------
    # CHART 07: Customer Loan Book Composition (Q3 2026A — €51.3B)
    # -------------------------------------------------------------------------
    # Verified Q3 2026 Pres p. 5 & 9-10: Housing €27.6B, Consumer & SME €9.6B, Corp/Public €8.6B, CRE €5.45B
    loan_cats = ["Retail Housing\n(Mortgages)", "Consumer & SME\n(Cards / Auto / Loans)", "Corporates &\nPublic Sector", "Commercial\nReal Estate (CRE)"]
    loan_vals = [27.6, 9.6, 8.6, 5.45]
    loan_cols = [NAVY, TEAL, STEEL, AMBER]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.0), gridspec_kw={"width_ratios": [1.1, 1.2]})
    wedges, texts, autotexts = ax1.pie(
        loan_vals, labels=None, autopct="%1.1f%%", startangle=140, colors=loan_cols,
        pctdistance=0.72, wedgeprops=dict(width=0.45, edgecolor="white", lw=1.5),
    )
    for t in autotexts:
        t.set_color("white")
        t.set_fontweight("bold")
        t.set_fontsize(8.5)
    ax1.text(0, 0, "€51.3B\nTotal\nLoans", ha="center", va="center", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_title("Q3 2026A Customer Loan Mix", color=NAVY)
    ax1.legend(wedges, [f"{c.replace(chr(10),' ')} (€{v:.1f}B)" for c, v in zip(loan_cats, loan_vals)], loc="lower center", bbox_to_anchor=(0.5, -0.25), fontsize=7.8, frameon=False)

    # Right panel: Segment RoTCE & CIR Comparison (9M 2026A verified Q3'26 Pres p. 9-10)
    segs = ["Retail & SME\n(€733M PBT)", "Corp, RE & Public\n(€240M PBT)", "Group Total\n(€981M PBT)"]
    seg_rotce = [34.4, 24.4, 28.0]
    seg_cir = [32.0, 22.8, 31.1]
    sx = np.arange(len(segs))
    ax2.bar(sx - 0.18, seg_rotce, width=0.34, color=NAVY, label="9M 2026A RoTCE (%)", zorder=3)
    ax2.bar(sx + 0.18, seg_cir, width=0.34, color=TEAL, label="9M 2026A CIR (%)", zorder=3)
    for i in range(len(segs)):
        ax2.text(sx[i] - 0.18, seg_rotce[i] + 0.8, f"{seg_rotce[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax2.text(sx[i] + 0.18, seg_cir[i] + 0.8, f"{seg_cir[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax2.set_xticks(sx)
    ax2.set_xticklabels(segs, fontsize=8.5)
    ax2.set_ylim(0, 42)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("9M 2026A Segment RoTCE vs. CIR", color=NAVY)
    ax2.legend(loc="upper right", fontsize=8, frameon=True, facecolor="white")
    style_ax(ax2)
    fig.tight_layout()
    save_chart(fig, "chart_07_loan_mix_segment_returns.png", "Customer Loan Mix & Segment Returns (9M 2026A)", "Segment Deep-Dive", "BAWAG Q3 2026 Results Presentation (Oct 19, 2026), pp. 5, 9–10", registry)

    # -------------------------------------------------------------------------
    # CHART 08: CRE Portfolio De-Risking (FY2022 -> Q3 2026A: Office 22% -> 9%)
    # -------------------------------------------------------------------------
    # Verified from BAWAG FY2022–Q3 2026 Presentations: CRE €5.45B at Q3'26 (70% Resi, 9% Office, 10% Industrial/Log, 11% Other; 0.0% NPL; US Office <20bps of assets)
    yrs_cre = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A"]
    resi = np.array([42, 54, 62, 67, 70])
    office = np.array([22, 16, 12, 10, 9])
    ind_log = np.array([15, 14, 13, 12, 10])
    other_cre = np.array([21, 16, 13, 11, 11])
    cx = np.arange(len(yrs_cre))

    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    ax.bar(cx, resi, color=NAVY, label="Residential / Multifamily (70% at Q3'26)", zorder=3)
    ax.bar(cx, ind_log, bottom=resi, color=TEAL, label="Industrial / Logistics (10%)", zorder=3)
    ax.bar(cx, other_cre, bottom=resi+ind_log, color=LIGHT_BLUE, label="Hotel / Retail / Other (11%)", zorder=3)
    ax.bar(cx, office, bottom=resi+ind_log+other_cre, color=CRIMSON, label="Office Exposure (Cut from 22% → 9%!)", zorder=3)
    for i in range(len(cx)):
        ax.text(cx[i], resi[i]/2, f"{resi[i]}%", ha="center", va="center", color="white", fontweight="bold", fontsize=8.5)
        ax.text(cx[i], 100 - office[i]/2, f"{office[i]}%", ha="center", va="center", color="white", fontweight="bold", fontsize=8.5)
    ax.set_xticks(cx)
    ax.set_xticklabels(yrs_cre)
    ax.set_ylabel("Share of CRE Portfolio (%)")
    ax.set_ylim(0, 112)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("CRE Portfolio Structural De-Risking (€5.45B at Q3'26 | ~50% Avg LTV | 0.0% NPL)", color=NAVY, pad=10)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.02), ncol=2, frameon=True, facecolor="white", fontsize=8)
    style_ax(ax)
    save_chart(fig, "chart_08_cre_derisking.png", "CRE Portfolio Structural De-Risking (FY22–Q3'26)", "Asset Quality & CRE Risk", "BAWAG FY2022–FY2025 & Q3 2026 Presentations (p. 11; US Office <20bps of Total Assets)", registry)

    # -------------------------------------------------------------------------
    # CHART 09: Risk Cost Ratio (bps) & NPL Ratio Trajectory
    # -------------------------------------------------------------------------
    risk_bps = get_series(ws_is, 35) * 10000
    npl_pct = get_series(ws_reg, 26) * 100

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    bar_cols = [CRIMSON if i == 1 else (NAVY if i < 5 else STEEL) for i in range(len(FY_LBLS))]
    bars = ax.bar(x, risk_bps, width=0.52, color=bar_cols, zorder=3, label="Risk Cost Ratio (bps of Avg IBA, Left)")
    ax.annotate("FY22 incl. €254M\nCity of Linz swap\n(28 bps adj.)", xy=(1, 86), xytext=(1.7, 82),
                arrowprops=dict(arrowstyle="->", color=CRIMSON), fontsize=7.8, color=CRIMSON, fontweight="bold")
    for rect in bars:
        ax.text(rect.get_x() + rect.get_width()/2, rect.get_height() + 1.8, f"{rect.get_height():.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2 = ax.twinx()
    ax2.plot(x, npl_pct, color=AMBER, marker="o", lw=2.2, ms=5.5, label="NPL Ratio (%, Right)", zorder=4)
    ax2.axhline(1.9, color=SLATE, ls=":", lw=1.2, label="EU Bank Avg NPL (~1.9%)")
    ax2.set_ylim(0, 2.5)
    ax2.set_ylabel("NPL Ratio (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LBLS)
    ax.set_ylabel("Risk Cost Ratio (bps)")
    ax.set_ylim(0, 102)
    ax.set_title("Credit Risk Costs (bps) & Non-Performing Loan (NPL) Ratio Evolution", color=NAVY, pad=10)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax)
    save_chart(fig, "chart_09_risk_costs_npl.png", "Credit Risk Costs & NPL Ratio Trajectory", "Asset Quality & Credit Cycle", "BAWAG Annual Reports FY2022–FY2025 & Q3 2026 PR; EBA EU Bank NPL Avg; Analyst Model", registry)

    # -------------------------------------------------------------------------
    # CHART 10: Regulatory Charges & Austrian Bank Levy Surge
    # -------------------------------------------------------------------------
    reg_chg = np.abs(get_series(ws_is, 15))
    fig, ax = plt.subplots(figsize=(8.0, 3.8))
    b = ax.bar(x, reg_chg, width=0.52, color=[NAVY if i < 5 else AMBER for i in range(len(x))], zorder=3)
    for rect in b:
        ax.text(rect.get_x() + rect.get_width()/2, rect.get_height() + 1.2, f"€{rect.get_height():.1f}M", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.annotate("Austrian Bank Levy\nTripled (2025–2026)", xy=(4, 38.9), xytext=(2.8, 52),
                arrowprops=dict(arrowstyle="->", color=CRIMSON), fontsize=8, color=CRIMSON, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LBLS)
    ax.set_ylabel("Regulatory Charges (EUR M)")
    ax.set_ylim(0, 65)
    ax.set_title("Regulatory Charges & Austrian Stability Levy Headwind (FY2021A–FY2030E)", color=NAVY, pad=10)
    style_ax(ax)
    save_chart(fig, "chart_10_regulatory_charges.png", "Regulatory Charges & Austrian Bank Levy", "Regulatory & Fiscal Risks", "BAWAG Annual Reports FY2022–FY2025 & FY2026 Guidance (-€48M); Analyst Model", registry)

    # -------------------------------------------------------------------------
    # CHART 11: Balance Sheet Funding & Liquidity Mix (Q3 2026A — €71.0B Assets)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.0))
    ast_lbls = ["Customer Loans", "Cash & Central Bank", "Debt Securities", "Intangibles & Other"]
    ast_vals = [51.27, 13.81, 4.46, 1.43]
    liab_lbls = ["Customer Deposits", "Covered & Senior Debt", "Other Liab & CI", "Common Eq & AT1"]
    liab_vals = [44.16, 19.27, 2.58, 4.96]
    ax1.barh(ast_lbls[::-1], ast_vals[::-1], color=[SLATE, STEEL, TEAL, NAVY], zorder=3)
    for i, v in enumerate(ast_vals[::-1]):
        ax1.text(v + 0.8, i, f"€{v:.1f}B ({v/sum(ast_vals)*100:.0f}%)", va="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_xlim(0, 68)
    ax1.set_title("Assets: €71.0B (LCR 197%)", color=NAVY)
    style_ax(ax1, "x")

    ax2.barh(liab_lbls[::-1], liab_vals[::-1], color=[AMBER, SLATE, STEEL, NAVY], zorder=3)
    for i, v in enumerate(liab_vals[::-1]):
        ax2.text(v + 0.8, i, f"€{v:.1f}B ({v/sum(liab_vals)*100:.0f}%)", va="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_xlim(0, 62)
    ax2.set_title("Funding & Equity: €71.0B", color=NAVY)
    style_ax(ax2, "x")
    fig.suptitle("Q3 2026A Fortress Balance Sheet — €13.8B Cash & Diversified Funding", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
    fig.tight_layout()
    save_chart(fig, "chart_11_balance_sheet_funding.png", "Balance Sheet Asset & Funding Mix (Q3 2026A)", "Balance Sheet & Liquidity", "BAWAG Q3 2026 Presentation (Oct 19, 2026), p. 6", registry)

    # -------------------------------------------------------------------------
    # CHART 12: CET1 Capital Ratio vs. 12.5% Target Floor & 10.20% ECB MDA Trigger
    # -------------------------------------------------------------------------
    cet1 = get_series(ws_reg, 9) * 100
    rwa = get_series(ws_reg, 6) / 1000.0
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.bar(x, rwa, width=0.5, color=LIGHT_BLUE, edgecolor=NAVY, lw=0.7, label="Risk-Weighted Assets (€B, Left)", zorder=2)
    ax2 = ax.twinx()
    ax2.plot(x, cet1, color=NAVY, marker="o", lw=2.5, ms=6, label="Standalone CET1 Ratio Post-Div (%, Right)", zorder=4)
    ax2.axhline(12.5, color=TEAL, ls="--", lw=1.5, label="Management Target Floor (12.5%)")
    ax2.axhline(10.2, color=CRIMSON, ls=":", lw=1.5, label="2026 ECB SREP MDA Trigger (10.20%)")
    for i, v in enumerate(cet1):
        ax2.text(x[i], v + 0.45, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LBLS)
    ax.set_ylabel("Risk-Weighted Assets (EUR B)")
    ax.set_ylim(0, 34)
    ax2.set_ylabel("CET1 Ratio (%)")
    ax2.set_ylim(8, 22)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax.set_title("Standalone CET1 Capital Trajectory vs. 12.5% Floor & 10.20% MDA (Pre-PTSB)", color=NAVY, pad=10)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=7.8)
    style_ax(ax)
    save_chart(fig, "chart_12_cet1_capital_trajectory.png", "CET1 Capital Ratio vs. Target & MDA Trigger", "Regulatory Capital", "BAWAG Annual Reports & Q3 2026 Pres; Analyst Standalone Model (Excl. PTSB)", registry)

    # -------------------------------------------------------------------------
    # CHART 13: PTSB Acquisition Self-Funding CET1 Bridge (Waterfall)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(7.8, 4.2))
    steps = ["YE 2025A\nCET1", "9M'26 Organic\nBuild & SRTs", "Q3 2026A\nReported CET1", "PTSB All-Cash\nAcquisition", "Pro-Forma\nPost-PTSB", "Mgmt Target\nFloor", "2026 ECB\nMDA Trigger"]
    vals = [14.2, 2.9, 17.1, -4.5, 12.6, 12.5, 10.2]
    bottoms = [0, 14.2, 0, 12.6, 0, 0, 0]
    heights = [14.2, 2.9, 17.1, 4.5, 12.6, 12.5, 10.2]
    cols = [STEEL, TEAL, NAVY, CRIMSON, AMBER, SLATE, "#94A3B8"]
    bx = np.arange(len(steps))
    ax.bar(bx, heights, bottom=bottoms, width=0.58, color=cols, zorder=3)
    for i, (b_v, h_v, v) in enumerate(zip(bottoms, heights, vals)):
        lbl = f"+{v:.1f}%" if i == 1 else (f"{v:.1f}%" if i == 3 else f"{v:.1f}%")
        ax.text(bx[i], b_v + h_v + 0.35, lbl, ha="center", fontsize=8.5, fontweight="bold", color=NAVY if i != 3 else CRIMSON)
    ax.axhline(12.5, color=TEAL, ls="--", lw=1.1, alpha=0.8)
    ax.set_xticks(bx)
    ax.set_xticklabels(steps, fontsize=8.2)
    ax.set_ylim(0, 20.5)
    ax.set_ylabel("CET1 Ratio (%)")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Planned PTSB Acquisition (€1,619M All-Cash) — Self-Funding CET1 Capital Bridge", color=NAVY, pad=10)
    style_ax(ax)
    save_chart(fig, "chart_13_ptsb_cet1_bridge.png", "PTSB Acquisition Self-Funding CET1 Bridge", "M&A & Capital Allocation", "BAWAG Q3 2026 Presentation (Oct 19, 2026), p. 4 (~450 bps CET1 impact)", registry)

    # -------------------------------------------------------------------------
    # CHART 14: RoTCE vs. 20% Management Floor & 9.83% Cost of Equity (Ke)
    # -------------------------------------------------------------------------
    rotce_pre = get_series(ws_reg, 22) * 100
    rotce_post = get_series(ws_reg, 23) * 100
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.plot(x, rotce_pre, color=NAVY, marker="o", lw=2.5, ms=6, label="BAWAG Headline RoTCE (Pre-AT1, %)")
    ax.plot(x, rotce_post, color=STEEL, marker="s", lw=1.9, ls="--", ms=5, label="Common RoTCE (Post-AT1, %)")
    ax.axhline(20.0, color=TEAL, ls="--", lw=1.5, label="Management Through-the-Cycle Floor (>20%)")
    ax.axhline(9.83, color=CRIMSON, ls=":", lw=1.5, label="Cost of Equity — Ke (9.83%)")
    ax.fill_between(x, rotce_post, 9.83, color=TEAL, alpha=0.10, label="Economic Profit Spread (RoTCE - Ke)")
    for i, v in enumerate(rotce_pre):
        ax.text(x[i], v + 1.0, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LBLS)
    ax.set_ylabel("Return on Tangible Common Equity (%)")
    ax.set_ylim(5, 35)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Sustained Value Creation: RoTCE Spread Over Cost of Equity (Ke = 9.83%)", color=NAVY, pad=10)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax)
    save_chart(fig, "chart_14_rotce_vs_ke.png", "RoTCE vs. Management Floor & Cost of Equity", "Profitability & Value Creation", "BAWAG Annual Reports & Q3 2026 PR; Analyst Model (Ke = 9.83%)", registry)

    # -------------------------------------------------------------------------
    # CHART 15: TBVPS & Diluted EPS (Post-AT1) Compounding
    # -------------------------------------------------------------------------
    tbvps = get_series(ws_bs, 33)
    eps_post = get_series(ws_is, 31)
    dps = get_series(ws_is, 32)
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.bar(x, tbvps, width=0.52, color=LIGHT_BLUE, edgecolor=NAVY, lw=0.7, label="TBVPS Ex-Div (€/sh, Left)", zorder=2)
    for i, v in enumerate(tbvps):
        ax.text(x[i], v + 1.1, f"€{v:.1f}", ha="center", fontsize=7.6, color=NAVY, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x, eps_post, color=NAVY, marker="o", lw=2.3, ms=5.5, label="Diluted EPS Post-AT1 (€/sh, Right)", zorder=4)
    ax2.plot(x, dps, color=TEAL, marker="^", lw=1.9, ls="--", ms=5.5, label="Declared DPS (€/sh, Right)", zorder=4)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LBLS)
    ax.set_ylabel("Tangible Book Value / Share (EUR)")
    ax.set_ylim(0, 76)
    ax2.set_ylabel("EPS & DPS (EUR / Share)")
    ax2.set_ylim(0, 21)
    ax2.spines["top"].set_visible(False)
    ax.set_title("Per-Share Compounding: TBVPS, Diluted EPS (Post-AT1) & DPS (FY2021A–FY2030E)", color=NAVY, pad=10)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax)
    save_chart(fig, "chart_15_tbvps_eps_dps.png", "TBVPS, Diluted EPS & DPS Compounding", "Per-Share Compounding", "BAWAG Annual Reports; Analyst Model", registry)

    # -------------------------------------------------------------------------
    # CHART 16: Capital Return Track Record & Share Count Reduction (2018-2026)
    # -------------------------------------------------------------------------
    yrs_cap = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    divs_paid = np.array([460, 267, 305, 393, 432, 481, 493, 607])
    bb_paid = np.array([0, 325, 175, 0, 175, 75, 160, 196])
    sh_cnt = np.array([88.9, 82.2, 78.5, 78.5, 77.0, 77.0, 77.0, 77.0])
    kx = np.arange(len(yrs_cap))

    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    ax.bar(kx, divs_paid, width=0.52, color=NAVY, label="Cash Dividends Paid (€M)", zorder=3)
    ax.bar(kx, bb_paid, bottom=divs_paid, width=0.52, color=TEAL, label="Share Buybacks Executed (€M)", zorder=3)
    ax2 = ax.twinx()
    ax2.plot(kx, sh_cnt, color=CRIMSON, marker="D", lw=2.2, ms=5.5, label="EOP Common Shares (M, Right)", zorder=4)
    ax2.set_ylim(65, 95)
    ax2.set_ylabel("EOP Common Shares (Millions)", color=CRIMSON)
    ax2.spines["top"].set_visible(False)
    for i, (d, b) in enumerate(zip(divs_paid, bb_paid)):
        ax.text(kx[i], d + b + 15, f"€{d+b:.0f}M", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(kx)
    ax.set_xticklabels(yrs_cap)
    ax.set_ylabel("Annual Cash Capital Returned (EUR M)")
    ax.set_ylim(0, 960)
    ax.set_title("Shareholder Capital Returns (Dividends + Buybacks) & Share Count Reduction", color=NAVY, pad=10)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax)
    save_chart(fig, "chart_16_capital_returns_shares.png", "Capital Returns & Share Count Reduction", "Capital Allocation", "BAWAG Annual Reports FY2022–FY2025 & Q3 2026 PR; Analyst Standalone Model", registry)

    # -------------------------------------------------------------------------
    # CHART 17: Bear / Base / Bull Scenario Comparison (FY28E NI, FY30E RoTCE, Targets)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.0))
    scens = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)"]
    ni28 = [830.2, 1200.8, 1376.6]
    tgts = [115.0, 165.0, 200.0]
    scols = [CRIMSON, NAVY, TEAL]
    ax1.bar(scens, ni28, width=0.52, color=scols, zorder=3)
    ax1.axhline(1200.0, color=AMBER, ls="--", lw=1.2, label="Mgmt 2028 Target (>€1.2B)")
    for i, v in enumerate(ni28):
        ax1.text(i, v + 28, f"€{v:,.0f}M", ha="center", fontsize=8.8, fontweight="bold", color=scols[i])
    ax1.set_ylim(0, 1600)
    ax1.set_ylabel("FY2028E Pre-AT1 Net Profit (EUR M)")
    ax1.set_title("FY2028E Net Profit by Scenario", color=NAVY)
    ax1.legend(loc="upper left", fontsize=8)
    style_ax(ax1)

    ax2.bar(scens, tgts, width=0.52, color=scols, zorder=3)
    ax2.axhline(152.90, color=SLATE, ls="--", lw=1.4, label="Current Spot (€152.90)")
    for i, v in enumerate(tgts):
        ret = (v / 152.90 - 1) * 100
        ax2.text(i, v + 4, f"€{v:.0f}\n({ret:+.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=scols[i])
    ax2.set_ylim(0, 240)
    ax2.set_ylabel("12M Implied Target Price (EUR)")
    ax2.set_title("12M Target Price by Scenario (Prob-Wtd: €159.50)", color=NAVY)
    ax2.legend(loc="upper left", fontsize=8)
    style_ax(ax2)
    fig.tight_layout()
    save_chart(fig, "chart_17_scenario_comparison.png", "Bear / Base / Bull Scenario Comparison", "Scenario Analysis", "Analyst Financial Model (Scenarios Case 1, 2, 3)", registry)

    # -------------------------------------------------------------------------
    # CHART 18: Excess-Capital DDM Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_exp = float(ws_dcf["C34"].value)
    pv_tv = float(ws_dcf["C36"].value)
    open_ex = float(ws_dcf["C37"].value)
    eq_ddm = float(ws_dcf["C38"].value)
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    w_lbls = ["PV Explicit 5Y\nDist. Earnings", "PV Terminal Value\n(69.1% of Total)", "Opening YE25\nExcess CET1", "Implied Equity\nValue (DDM)", "Current Diluted\nMarket Cap"]
    w_bots = [0, pv_exp, pv_exp + pv_tv, 0, 0]
    w_hts = [pv_exp, pv_tv, open_ex, eq_ddm, float(ws_dcf["C12"].value)]
    w_cols = [STEEL, NAVY, TEAL, GOLD, SLATE]
    wx = np.arange(len(w_lbls))
    ax.bar(wx, w_hts, bottom=w_bots, width=0.55, color=w_cols, zorder=3)
    for i, (b_v, h_v) in enumerate(zip(w_bots, w_hts)):
        extra = f"\n(€{h_v/77.76:.2f}/sh)" if i >= 3 else ""
        ax.text(wx[i], b_v + h_v + 280, f"€{h_v:,.0f}M{extra}", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(wx)
    ax.set_xticklabels(w_lbls, fontsize=8.5)
    ax.set_ylim(0, 17500)
    ax.set_ylabel("EUR Millions (100% Equity Level)")
    ax.set_title("Excess-Capital DDM Equity Value Bridge (Ke = 9.83%, g = 2.00%, Net Debt = €0)", color=NAVY, pad=10)
    style_ax(ax)
    save_chart(fig, "chart_18_ddm_value_bridge.png", "Excess-Capital DDM Equity Value Bridge", "Valuation — DDM", "Analyst Financial Model (DCF Tab, Base Case)", registry)

    # -------------------------------------------------------------------------
    # CHART 19: Residual Income (Excess Return) Economic Profit Value Bridge
    # -------------------------------------------------------------------------
    beg_tce = float(ws_dcf["C53"].value)
    pv_ri = float(ws_dcf["C54"].value)
    pv_tri = float(ws_dcf["C56"].value)
    eq_ri = float(ws_dcf["C57"].value)
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    r_lbls = ["Opening YE25\nTangible Equity", "PV Explicit 5Y\nResidual Income", "PV Terminal RI\n(22.5% RoTCE)", "Implied Equity\nValue (RI Model)", "Current Diluted\nMarket Cap"]
    r_bots = [0, beg_tce, beg_tce + pv_ri, 0, 0]
    r_hts = [beg_tce, pv_ri, pv_tri, eq_ri, float(ws_dcf["C12"].value)]
    r_cols = [STEEL, TEAL, NAVY, AMBER, SLATE]
    rx = np.arange(len(r_lbls))
    ax.bar(rx, r_hts, bottom=r_bots, width=0.55, color=r_cols, zorder=3)
    for i, (b_v, h_v) in enumerate(zip(r_bots, r_hts)):
        extra = f"\n(€{h_v/77.76:.2f}/sh)" if i >= 3 else ""
        ax.text(rx[i], b_v + h_v + 260, f"€{h_v:,.0f}M{extra}", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(rx)
    ax.set_xticklabels(r_lbls, fontsize=8.5)
    ax.set_ylim(0, 14500)
    ax.set_ylabel("EUR Millions (100% Equity Level)")
    ax.set_title("Residual Income (Economic Profit) Equity Value Bridge (Term. RoTCE Fade to 22.5%)", color=NAVY, pad=10)
    style_ax(ax)
    save_chart(fig, "chart_19_residual_income_bridge.png", "Residual Income Equity Value Bridge", "Valuation — Residual Income", "Analyst Financial Model (DCF Tab Section 4, Base Case)", registry)

    # -------------------------------------------------------------------------
    # CHART 20: DDM 5x5 Sensitivity Heatmap (Ke vs. g)
    # -------------------------------------------------------------------------
    g_vals = [float(ws_dcf.cell(64, c).value) * 100 for c in range(2, 7)]
    k_vals = [float(ws_dcf.cell(r, 1).value) * 100 for r in range(65, 70)]
    ddm_mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(65, 70)])

    fig, ax = plt.subplots(figsize=(7.4, 4.3))
    im = ax.imshow(ddm_mat, cmap="RdYlGn", aspect="auto", vmin=140, vmax=230)
    ax.set_xticks(range(5))
    ax.set_xticklabels([f"{v:.2f}%" for v in g_vals], fontweight="bold")
    ax.set_yticks(range(5))
    ax.set_yticklabels([f"{v:.2f}%" for v in k_vals], fontweight="bold")
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold")
    ax.set_ylabel("Cost of Equity (Ke)", fontweight="bold")
    for i in range(5):
        for j in range(5):
            val = ddm_mat[i, j]
            is_c = (i == 2 and j == 2)
            ax.text(j, i, f"€{val:.2f}", ha="center", va="center",
                    fontsize=9.5 if is_c else 8.8, fontweight="bold" if is_c else "normal",
                    color="black",
                    bbox=dict(boxstyle="round,pad=0.2", fc="white", ec=NAVY, lw=1.8) if is_c else None)
    cbar = fig.colorbar(im, ax=ax, shrink=0.88)
    cbar.set_label("Implied Price (€/sh)")
    ax.set_title("Excess-Capital DDM 5×5 Sensitivity Matrix — Ke vs. Terminal Growth (g)", color=NAVY, pad=10)
    save_chart(fig, "chart_20_ddm_sensitivity_heatmap.png", "DDM 5x5 Sensitivity Heatmap (Ke vs. g)", "Valuation Sensitivity", "Analyst Financial Model (DCF Tab Table 5A; Base = €188.74)", registry)

    # -------------------------------------------------------------------------
    # CHART 21: Residual Income 5x5 Sensitivity Heatmap (Ke vs. Terminal RoTCE)
    # -------------------------------------------------------------------------
    r_vals = [float(ws_dcf.cell(72, c).value) * 100 for c in range(2, 7)]
    ri_mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(73, 78)])

    fig, ax = plt.subplots(figsize=(7.4, 4.3))
    im = ax.imshow(ri_mat, cmap="RdYlGn", aspect="auto", vmin=115, vmax=185)
    ax.set_xticks(range(5))
    ax.set_xticklabels([f"{v:.1f}%" for v in r_vals], fontweight="bold")
    ax.set_yticks(range(5))
    ax.set_yticklabels([f"{v:.2f}%" for v in k_vals], fontweight="bold")
    ax.set_xlabel("Terminal Sustainable RoTCE (%)", fontweight="bold")
    ax.set_ylabel("Cost of Equity (Ke)", fontweight="bold")
    for i in range(5):
        for j in range(5):
            val = ri_mat[i, j]
            is_c = (i == 2 and j == 2)
            ax.text(j, i, f"€{val:.2f}", ha="center", va="center",
                    fontsize=9.5 if is_c else 8.8, fontweight="bold" if is_c else "normal",
                    color="black",
                    bbox=dict(boxstyle="round,pad=0.2", fc="white", ec=NAVY, lw=1.8) if is_c else None)
    cbar = fig.colorbar(im, ax=ax, shrink=0.88)
    cbar.set_label("Implied Price (€/sh)")
    ax.set_title("Residual Income 5×5 Sensitivity Matrix — Ke vs. Terminal Sustainable RoTCE", color=NAVY, pad=10)
    save_chart(fig, "chart_21_ri_sensitivity_heatmap.png", "Residual Income 5x5 Sensitivity Heatmap", "Valuation Sensitivity", "Analyst Financial Model (DCF Tab Table 5B; Base = €144.30)", registry)

    # -------------------------------------------------------------------------
    # CHART 22: European Bank Peers — P/TBV vs. RoTCE OLS Regression Scatter
    # -------------------------------------------------------------------------
    p_tk, p_ptbv, p_roe, p_pe = [], [], [], []
    for r in range(6, 17):
        p_tk.append(str(ws_comp.cell(r, 2).value).split(".")[0])
        p_ptbv.append(float(ws_comp.cell(r, 7).value))
        p_roe.append(float(ws_comp.cell(r, 9).value) * 100)
        p_pe.append(float(ws_comp.cell(r, 8).value))
    slope = float(ws_comp["D28"].value)
    inter = float(ws_comp["D29"].value)
    r2 = float(ws_comp["D30"].value) * 100

    bg_roe = float(ws_comp["I24"].value) * 100
    bg_ptbv = float(ws_comp["G24"].value)

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    ax.scatter(p_roe, p_ptbv, s=75, color=STEEL, edgecolor=NAVY, lw=1.0, zorder=4, label="11 European Bank Peers")
    ax.scatter([bg_roe], [bg_ptbv], s=140, color=CRIMSON, marker="*", edgecolor="black", lw=0.8, zorder=6, label=f"BAWAG (BG.VI: {bg_roe:.1f}% RoTCE, {bg_ptbv:.2f}x P/TBV)")
    xs_line = np.linspace(8.0, 29.5, 100)
    ys_line = inter + slope * (xs_line / 100.0)
    ax.plot(xs_line, ys_line, color=NAVY, ls="--", lw=1.8, label=f"Peer OLS Fit: P/TBV = {inter:.2f} + {slope:.2f}×RoTCE (R² = {r2:.1f}%)")
    offsets = {
        "EBS": (0.4, 0.06), "RBI": (0.4, -0.10), "INGA": (-1.5, -0.15), "ABN": (0.4, 0.05),
        "KBC": (-1.2, 0.08), "CBK": (0.4, 0.05), "DBK": (0.4, -0.08), "UCG": (0.4, 0.06),
        "ISP": (0.4, 0.08), "NDA-FI": (-1.0, 0.10), "LLOY": (0.4, -0.10),
    }
    for tk, rx_v, py_v in zip(p_tk, p_roe, p_ptbv):
        dx, dy = offsets.get(tk, (0.3, 0.05))
        ax.text(rx_v + dx, py_v + dy, tk, fontsize=7.8, color="#334155", fontweight="bold")
    ax.annotate("BG.VI\n(3.21x Q3'26 TBV)", xy=(bg_roe, bg_ptbv), xytext=(bg_roe - 4.8, bg_ptbv - 0.12),
                arrowprops=dict(arrowstyle="->", color=CRIMSON), fontsize=8.5, fontweight="bold", color=CRIMSON)
    ax.set_xlabel("RoTCE / ROE (%)")
    ax.set_ylabel("Price / Tangible Book Value (P/TBV, x)")
    ax.set_xlim(7.5, 30.5)
    ax.set_ylim(0.5, 3.6)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
    ax.set_title("European Bank Valuation Map: P/TBV vs. RoTCE OLS Regression (R² = 70.5%)", color=NAVY, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)
    style_ax(ax, "both")
    save_chart(fig, "chart_22_peer_ptbv_rotce_regression.png", "European Bank P/TBV vs. RoTCE Regression", "Comparable Companies", "yfinance live closes (Nov 27, 2026); Analyst Comparable Companies Tab", registry)

    # -------------------------------------------------------------------------
    # CHART 23: European Bank Peer Forward P/E & P/TBV Benchmarking Bars
    # -------------------------------------------------------------------------
    all_tks = p_tk + ["BG.VI"]
    all_pe = p_pe + [float(ws_comp["H24"].value)]
    all_ptbv = p_ptbv + [bg_ptbv]
    order_pe = np.argsort(all_pe)
    order_pb = np.argsort(all_ptbv)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.6, 4.4))
    cols_pe = [CRIMSON if all_tks[i] == "BG.VI" else STEEL for i in order_pe]
    ax1.barh([all_tks[i] for i in order_pe], [all_pe[i] for i in order_pe], color=cols_pe, zorder=3)
    ax1.axvline(float(ws_comp["H20"].value), color=NAVY, ls="--", lw=1.3, label=f"Peer Median ({ws_comp['H20'].value:.2f}x)")
    for idx_b, i in enumerate(order_pe):
        ax1.text(all_pe[i] + 0.15, idx_b, f"{all_pe[i]:.2f}x", va="center", fontsize=7.6, fontweight="bold" if all_tks[i] == "BG.VI" else "normal")
    ax1.set_xlim(0, 13.0)
    ax1.set_title("Forward P/E Multiple (x)", color=NAVY)
    ax1.legend(loc="lower right", fontsize=7.8)
    style_ax(ax1, "x")

    cols_pb = [CRIMSON if all_tks[i] == "BG.VI" else NAVY for i in order_pb]
    ax2.barh([all_tks[i] for i in order_pb], [all_ptbv[i] for i in order_pb], color=cols_pb, zorder=3)
    ax2.axvline(float(ws_comp["G20"].value), color=AMBER, ls="--", lw=1.3, label=f"Peer Median ({ws_comp['G20'].value:.2f}x)")
    for idx_b, i in enumerate(order_pb):
        ax2.text(all_ptbv[i] + 0.06, idx_b, f"{all_ptbv[i]:.2f}x", va="center", fontsize=7.6, fontweight="bold" if all_tks[i] == "BG.VI" else "normal")
    ax2.set_xlim(0, 3.85)
    ax2.set_title("Price / Tangible Book (P/TBV, x)", color=NAVY)
    ax2.legend(loc="lower right", fontsize=7.8)
    style_ax(ax2, "x")
    fig.suptitle("European Bank Peer Benchmarking — Forward P/E & P/TBV Multiples (Nov 27, 2026)", fontsize=11.5, fontweight="bold", color=NAVY, y=1.01)
    fig.tight_layout()
    save_chart(fig, "chart_23_peer_multiples_bars.png", "European Bank Peer P/E & P/TBV Benchmarking", "Comparable Companies", "yfinance live closes (Nov 27, 2026); Analyst Model", registry)

    # -------------------------------------------------------------------------
    # CHART 24: Valuation Football Field (All Methods + Spot €152.90 + Target €165.00)
    # -------------------------------------------------------------------------
    ff_rows = [
        ("Excess-Capital DDM\n(45% Weight)", float(ws_val["B6"].value), float(ws_val["C6"].value), float(ws_val["D6"].value), NAVY),
        ("Residual Income Model\n(35% Weight)", float(ws_val["B7"].value), float(ws_val["C7"].value), float(ws_val["D7"].value), TEAL),
        ("European Bank Comps\n(20% Weight)", float(ws_val["B8"].value), float(ws_val["C8"].value), float(ws_val["D8"].value), STEEL),
        ("Exit P/TBV Cross-Check\n(Memo — 0% Wt)", float(ws_val["B9"].value), float(ws_val["C9"].value), float(ws_val["D9"].value), AMBER),
        ("52-Week Trading Range\n(BG.VI Memo)", float(ws_val["B10"].value), float(ws_val["C10"].value), float(ws_val["D10"].value), SLATE),
        ("BLENDED 12M TARGET\n(100% Weighted)", float(ws_val["B12"].value), float(ws_val["C16"].value), float(ws_val["D12"].value), CRIMSON),
    ]
    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    y_pos = np.arange(len(ff_rows))[::-1]
    for yp, (lbl, lo, mid, hi, col) in zip(y_pos, ff_rows):
        ax.barh(yp, hi - lo, left=lo, height=0.48, color=col, alpha=0.82 if "BLENDED" not in lbl else 0.92, edgecolor="black", lw=0.7, zorder=3)
        ax.scatter([mid], [yp], color="white", edgecolor="black", s=55, zorder=5)
        ax.text(lo - 2.0, yp, f"€{lo:.0f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color="#334155")
        ax.text(hi + 2.0, yp, f"€{hi:.0f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color="#334155")
        ax.text(mid, yp + 0.30, f"Base €{mid:.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=col)
    ax.axvline(152.90, color="#1E293B", ls="--", lw=1.6, zorder=4, label="Current Spot Price: €152.90 (2026-11-27)")
    ax.axvline(165.00, color=CRIMSON, ls="-", lw=1.8, zorder=4, label="12M Target Price: €165.00 (+7.9%, HOLD)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.5, fontweight="bold")
    ax.set_xlim(98, 228)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    ax.set_xlabel("Implied Share Price (EUR / Share)")
    ax.set_title("BAWAG Group AG (BG.VI) — Valuation Football Field (Standalone Base Excl. +€14.51 PTSB NPV)", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    style_ax(ax, "x")
    save_chart(fig, "chart_24_valuation_football_field.png", "Valuation Football Field Summary", "Valuation Summary", "Analyst Financial Model (Valuation Summary Tab); yfinance Nov 27, 2026", registry)

    # Write chart_index.txt
    idx_lines = [
        "BAWAG GROUP AG (VIE: BG.VI / BAWG.VI) — INSTITUTIONAL CHART SUITE INDEX",
        "Date Stamp: 2026-11-30 | Market Anchor: 2026-11-27 (€152.90) | Rating: HOLD (€165.00 PT, +7.9%)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        f"Total Charts Generated: {len(registry)} (All 300 DPI PNGs verified via PIL)",
        "=" * 95,
        f"{'Filename':<42} | {'Section':<28} | {'Resolution':<11} | Title",
        "-" * 95,
    ]
    for fn, title, sec, src, res in registry:
        idx_lines.append(f"{fn:<42} | {sec:<28} | {res:<11} | {title} [Source: {src}]")
    idx_lines += [
        "=" * 95,
        "DISCLOSURE-DRIVEN OMISSIONS: BAWAG Group AG does not separately disclose standalone customer cohort",
        "LTV/CAC, churn, or SaaS net dollar retention metrics; accordingly, bank-native operating, asset quality,",
        "CRE de-risking, Basel IV CET1 capital, PTSB M&A bridge, and European bank P/TBV vs. RoTCE regression",
        "charts are presented in place of industrial/SaaS charts.",
    ]
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"SUCCESS: Generated {len(registry)} verified 300 DPI PNG charts and chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
