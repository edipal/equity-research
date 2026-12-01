#!/usr/bin/env python3
"""
Generate 20 institutional-grade 300 DPI PNG charts and chart_index.txt
for Roche Holding AG (SIX: RO.SW / RO.S) Initiating Coverage Report.
Reads live cached values directly from RO.S_Financial_Model_2026-11-30.xlsx
and primary market/audit datasets in research/companies/RO.S/data/.
"""

import json
import os
from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
from matplotlib.patches import Patch

# Paths
ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/RO.S")
MODEL_PATH = ROOT / "models" / "RO.S_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Color Palette (Roche / Wall Street Navy)
NAVY = "#1F4E79"
ROCHE_BLUE = "#0B66C3"
MID_BLUE = "#3B82C4"
LIGHT_BLUE = "#8AB6D6"
PALE_BLUE = "#D6E4F0"
GREEN = "#2E7D32"
LIGHT_GREEN = "#81C784"
RED = "#C62828"
AMBER = "#D97706"
PURPLE = "#5C6BC0"
TEAL = "#00838F"
SLATE = "#546E7A"
GRAY = "#7F8C8D"
LIGHT_GRAY = "#E0E6ED"
BG_COLOR = "#FFFFFF"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 9.5,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "axes.labelcolor": "#222222",
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "xtick.color": "#333333",
    "ytick.color": "#333333",
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": BG_COLOR,
    "axes.facecolor": BG_COLOR,
    "legend.frameon": True,
    "legend.facecolor": "#FFFFFF",
    "legend.edgecolor": "#CBD5E1",
    "legend.fontsize": 8.5,
})


def style_axes(ax, ygrid=True, xgrid=False):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    if ygrid:
        ax.yaxis.grid(True, zorder=0)
    if xgrid:
        ax.xaxis.grid(True, zorder=0)
    ax.set_axisbelow(True)


def add_header_footer(fig, title, subtitle, source):
    fig.text(0.06, 0.955, title, fontsize=13, fontweight="bold", color=NAVY, ha="left", va="top")
    fig.text(0.06, 0.915, subtitle, fontsize=9.2, color="#4A5568", ha="left", va="top")
    fig.text(0.06, 0.015, f"Source: {source}  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.5, color="#64748B", ha="left", va="bottom", style="italic")


def save_fig(fig, fname):
    path = OUT_DIR / fname
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor=BG_COLOR)
    plt.close(fig)
    return path


def load_series(ws, row, cols):
    return [float(ws.cell(row, c).value) for c in cols]


def load_csv_close(path):
    df = pd.read_csv(path)
    df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_convert(None).dt.normalize()
    df = df.sort_values("Date").drop_duplicates("Date")
    return df.set_index("Date")["Close"].astype(float)


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_vs = wb["Valuation Summary"]

    with open(DATA_DIR / "model_scenarios_audit.json") as f:
        scen_data = json.load(f)

    # Columns in IS/BS/CF/Rev: B=2(FY22A), C=3(FY23A), D=4(FY24A), E=5(FY25A), F=6(LTM H1 26A), G=7(FY26E)..K=11(FY30E)
    annual_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    annual_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    f24_30_cols = [4, 5, 7, 8, 9, 10, 11]
    f24_30_lbls = ["FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    chart_meta = []

    # ------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M RO.SW vs ^SSMI & XLV)
    # ------------------------------------------------------------------
    ro = load_csv_close(DATA_DIR / "hist_RO_SW.csv")
    smi = load_csv_close(DATA_DIR / "hist_SSMI.csv")
    xlv = load_csv_close(DATA_DIR / "hist_XLV.csv")
    df_px = pd.concat({"RO.SW": ro, "SMI": smi, "XLV": xlv}, axis=1).ffill().dropna()
    df_24m = df_px.loc[df_px.index >= "2024-11-27"].copy()
    idx_df = df_24m / df_24m.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(10.5, 6.2), gridspec_kw={"height_ratios": [1.35, 1]}, sharex=True)
    fig.subplots_adjust(top=0.84, bottom=0.11, left=0.08, right=0.95, hspace=0.14)
    add_header_footer(
        fig,
        "Roche Holding AG (RO.SW) — 24-Month Share Price & Relative Performance",
        "Price in CHF (Top) vs. Indexed Performance (Nov 2024 = 100, Bottom) | Close: CHF 412.80 vs. 12M Target: CHF 442.00 (+7.1%)",
        "Yahoo Finance (SIX: RO.SW, ^SSMI, XLV as of 2026-11-27); Analyst Valuation Model"
    )
    ax1.plot(df_24m.index, df_24m["RO.SW"], color=NAVY, lw=2.0, label="RO.SW Bearer Share (CHF)")
    ax1.axhline(442.0, color=GREEN, ls="--", lw=1.4, label="12M Price Target: CHF 442.00 (+7.1%)")
    ax1.axhline(412.8, color=GRAY, ls=":", lw=1.0)
    ax1.scatter([df_24m.index[-1]], [412.8], color=NAVY, s=36, zorder=5)
    ax1.annotate("CHF 412.80\n(2026-11-27)", xy=(df_24m.index[-1], 412.8),
                 xytext=(-95, -56), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                 bbox=dict(boxstyle="round,pad=0.3", facecolor="#FFFFFF", edgecolor=NAVY, alpha=0.95, lw=0.8),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0))
    ax1.set_ylabel("Share Price (CHF)")
    ax1.set_ylim(min(df_24m["RO.SW"]) * 0.92, max(465, df_24m["RO.SW"].max() * 1.07))
    ax1.legend(loc="upper left")
    style_axes(ax1)

    ax2.plot(idx_df.index, idx_df["RO.SW"], color=NAVY, lw=2.0, label=f"RO.SW ({idx_df['RO.SW'].iloc[-1]-100:+.1f}%)")
    ax2.plot(idx_df.index, idx_df["SMI"], color=AMBER, lw=1.5, ls="-", label=f"Swiss Market Index ^SSMI ({idx_df['SMI'].iloc[-1]-100:+.1f}%)")
    ax2.plot(idx_df.index, idx_df["XLV"], color=TEAL, lw=1.5, ls="--", label=f"US Healthcare ETF XLV ({idx_df['XLV'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#94A3B8", lw=0.8)
    ax2.set_ylabel("Indexed (Nov 24 = 100)")
    ax2.legend(loc="upper left", ncol=3)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax2.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
    style_axes(ax2)
    save_fig(fig, "chart_01_stock_price_performance.png")
    chart_meta.append(("chart_01_stock_price_performance.png", "24M Stock Price & Relative Performance (RO.SW vs SMI & XLV)", "Executive Summary / Page 1"))

    # ------------------------------------------------------------------
    # CHART 02: Group Revenue & YoY CHF Growth (FY22A-FY30E)
    # ------------------------------------------------------------------
    tot_rev = [v / 1000.0 for v in load_series(ws_is, 8, annual_cols)]
    rev_g = [None] + [ws_is.cell(9, c).value * 100.0 for c in annual_cols[1:]]

    fig, ax1 = plt.subplots(figsize=(10.2, 5.4))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.09, right=0.91)
    add_header_footer(
        fig,
        "Roche Group Total IFRS Revenue & Annual CHF Growth (FY2022A–FY2030E)",
        "Post-COVID Diagnostics normalization (FY23A) gives way to steady +4.0% CHF (+~6% CER) 5-year Base Case CAGR",
        "Roche FY2022–FY2025 Finance Reports (IFRS); Analyst Estimates (FY26E–FY30E)"
    )
    x = np.arange(len(annual_lbls))
    colors = [NAVY if i < 4 else ROCHE_BLUE for i in range(len(annual_lbls))]
    bars = ax1.bar(x, tot_rev, width=0.58, color=colors, edgecolor="none", zorder=3)
    ax1.axvline(3.5, color="#94A3B8", ls="--", lw=1.0)
    ax1.text(3.58, 82.0, "Estimates →", fontsize=8.5, color="#475569", fontweight="bold")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 1.0, f"{tot_rev[i]:.1f}",
                 ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#1E293B")
    ax1.set_ylabel("Total IFRS Revenue (CHF Billions)")
    ax1.set_ylim(0, 88)
    ax1.set_xticks(x)
    ax1.set_xticklabels(annual_lbls)
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x[1:], rev_g[1:], color=AMBER, marker="o", lw=2.2, ms=6, label="YoY CHF Growth (%)", zorder=5)
    for xi, gv in zip(x[1:], rev_g[1:]):
        offset = 1.1 if gv >= 0 else -1.8
        ax2.text(xi, gv + offset, f"{gv:+.1f}%", ha="center", va="center", fontsize=8, fontweight="bold", color=AMBER)
    ax2.axhline(0, color="#CBD5E1", lw=0.8)
    ax2.set_ylabel("YoY CHF Revenue Growth (%)", color=AMBER)
    ax2.set_ylim(-14, 14)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    handles = [Patch(facecolor=NAVY, label="Historical Actuals (FY22A–FY25A)"),
               Patch(facecolor=ROCHE_BLUE, label="Base Case Estimates (FY26E–FY30E)"),
               plt.Line2D([0], [0], color=AMBER, marker="o", lw=2, label="YoY CHF Growth (%)")]
    ax1.legend(handles=handles, loc="upper left", ncol=3)
    save_fig(fig, "chart_02_revenue_and_growth.png")
    chart_meta.append(("chart_02_revenue_and_growth.png", "Group Total IFRS Revenue & Annual CHF Growth (FY22A–FY30E)", "Financial Analysis"))

    # ------------------------------------------------------------------
    # CHART 03: CORE PRIORITY — Revenue by Product / Therapeutic Area Stacked Area (FY24A-FY30E)
    # ------------------------------------------------------------------
    ta_rows = [
        ("Oncology (Pharma)", 6, NAVY),
        ("Neurology (Pharma)", 8, ROCHE_BLUE),
        ("Haematology (Pharma)", 7, MID_BLUE),
        ("Immunology (Pharma)", 9, TEAL),
        ("Ophthalmology (Pharma)", 10, GREEN),
        ("Other Pharma & Obesity", 11, AMBER),
        ("Diagnostics Division", 19, PURPLE),
    ]
    ys = [[v / 1000.0 for v in load_series(ws_rev, r, f24_30_cols)] for _, r, _ in ta_rows]
    lbls_ta = [t[0] for t in ta_rows]
    cols_ta = [t[2] for t in ta_rows]

    fig, ax = plt.subplots(figsize=(10.5, 5.6))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.09, right=0.76)
    add_header_footer(
        fig,
        "Roche Group Sales Mix by Therapeutic Area & Division (FY2024A–FY2030E)",
        "Diversified growth led by Haematology (Hemlibra/Polivy), Ophthalmology (Vabysmo), Oncology re-acceleration (Wilserdly), and Obesity",
        "Roche FY2025 Finance Report (Note 2); Analyst Segment Model (CHF Billions, Group Sales excl. Other Revenue)"
    )
    x7 = np.arange(len(f24_30_lbls))
    ax.stackplot(x7, ys, labels=lbls_ta, colors=cols_ta, alpha=0.92, edgecolor="#FFFFFF", linewidth=0.6)
    totals = np.sum(ys, axis=0)
    for xi, tot in zip(x7, totals):
        ax.text(xi, tot + 1.1, f"{tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(1.5, color="#FFFFFF", ls="--", lw=1.4)
    ax.text(1.58, 76.0, "Forecasts →", fontsize=8.5, color="#334155", fontweight="bold")
    ax.set_xticks(x7)
    ax.set_xticklabels(f24_30_lbls)
    ax.set_ylabel("Group Sales (CHF Billions)")
    ax.set_ylim(0, 84)
    ax.legend(loc="center left", bbox_to_anchor=(1.01, 0.5), frameon=True)
    style_axes(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    chart_meta.append(("chart_03_revenue_by_product_stacked_area.png", "Group Sales Mix by Therapeutic Area & Division Stacked Area (FY24A–FY30E) [CORE]", "Products & Revenue Model"))

    # ------------------------------------------------------------------
    # CHART 04: CORE PRIORITY — Revenue by Geography Stacked Bar (FY22A-FY30E)
    # ------------------------------------------------------------------
    geo_rows = [
        ("North America (US ~97%)", 43, NAVY),
        ("Europe", 44, ROCHE_BLUE),
        ("China", 46, RED),
        ("Rest of Asia", 47, TEAL),
        ("Japan (Chugai)", 45, AMBER),
        ("LatAm & AAO", None, LIGHT_BLUE),
    ]
    geo_vals = []
    for name, r, _ in geo_rows:
        if r is not None:
            geo_vals.append(np.array(load_series(ws_rev, r, annual_cols)) / 1000.0)
        else:
            lat = np.array(load_series(ws_rev, 48, annual_cols))
            aao = np.array(load_series(ws_rev, 49, annual_cols))
            geo_vals.append((lat + aao) / 1000.0)

    fig, ax = plt.subplots(figsize=(10.5, 5.6))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.09, right=0.77)
    add_header_footer(
        fig,
        "Roche Group Sales by Geography (FY2022A–FY2030E)",
        "North America expands from 45.9% (FY22A) to 51.0% (FY30E) of Group sales; China VBP drag stabilizes post-FY26E",
        "Roche FY2022–FY2025 Finance Reports (Geographic Disaggregation); Analyst Estimates"
    )
    bottom = np.zeros(len(annual_lbls))
    for idx, (name, _, col) in enumerate(geo_rows):
        vals = geo_vals[idx]
        ax.bar(x, vals, bottom=bottom, width=0.58, color=col, label=name, edgecolor="#FFFFFF", linewidth=0.4, zorder=3)
        if idx == 0:  # label NA share inside bar
            tot_s = np.sum(geo_vals, axis=0)
            for xi, v, ts in zip(x, vals, tot_s):
                ax.text(xi, v * 0.5, f"{v/ts*100:.0f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
        bottom += vals
    for xi, tot in zip(x, bottom):
        ax.text(xi, tot + 1.0, f"{tot:.1f}", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color="#94A3B8", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(annual_lbls)
    ax.set_ylabel("Group Sales (CHF Billions)")
    ax.set_ylim(0, 84)
    ax.legend(loc="center left", bbox_to_anchor=(1.01, 0.5))
    style_axes(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    chart_meta.append(("chart_04_revenue_by_geography_stacked_bar.png", "Group Sales by Geography Stacked Bar (FY22A–FY30E) [CORE]", "Geographic Exposure"))

    # ------------------------------------------------------------------
    # CHART 05: Top 12 Pharma Products (9M 2026 CHF Sales & CER Growth %)
    # ------------------------------------------------------------------
    prods = [
        ("Ocrevus (MS)", 5317, 7),
        ("Hemlibra (Hemophilia A)", 3750, 12),
        ("Vabysmo (Ophthalmology)", 3196, 10),
        ("Tecentriq (Oncology)", 2615, 5),
        ("Xolair (Allergy / Asthma)", 2521, 20),
        ("Phesgo (HER2+ BC SC)", 2064, 18),
        ("Perjeta (HER2+ BC IV)", 2040, -8),
        ("Actemra / RoActemra", 1621, -10),
        ("Evrysdi (SMA)", 1470, 18),
        ("Kadcyla (HER2+ ADC)", 1339, -9),
        ("Polivy (DLBCL ADC)", 1302, 24),
        ("Alecensa (ALK+ NSCLC)", 1213, 6),
    ]
    prods_rev = prods[::-1]
    p_names = [p[0] for p in prods_rev]
    p_sales = [p[1] for p in prods_rev]
    p_cer = [p[2] for p in prods_rev]
    p_cols = [GREEN if g >= 10 else (ROCHE_BLUE if g >= 0 else RED) for g in p_cer]

    fig, ax = plt.subplots(figsize=(10.5, 5.8))
    fig.subplots_adjust(top=0.84, bottom=0.12, left=0.25, right=0.92)
    add_header_footer(
        fig,
        "Pharmaceuticals Division — Top 12 Products by 9M 2026 Sales & CER Growth",
        "Growth drivers (Ocrevus, Hemlibra, Vabysmo, Xolair, Phesgo, Evrysdi, Polivy) offset legacy Perjeta/Actemra/Kadcyla erosion",
        "Roche 9M 2026 Sales Update Appendix Tables (released October 2026)"
    )
    y_pos = np.arange(len(p_names))
    bars = ax.barh(y_pos, p_sales, color=p_cols, height=0.64, zorder=3)
    for i, (s, g) in enumerate(zip(p_sales, p_cer)):
        lbl_col = GREEN if g >= 10 else (NAVY if g >= 0 else RED)
        ax.text(s + 80, i, f"CHF {s:,}M  ({g:+d}% CER)", va="center", ha="left", fontsize=8.5, fontweight="bold", color=lbl_col)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(p_names, fontsize=9)
    ax.set_xlabel("9M 2026 Product Sales (CHF Millions)")
    ax.set_xlim(0, 6800)
    handles = [Patch(facecolor=GREEN, label="Double-Digit CER Growth (>= +10%)"),
               Patch(facecolor=ROCHE_BLUE, label="Steady Growth (0% to +9% CER)"),
               Patch(facecolor=RED, label="Legacy / Biosimilar Decline (< 0% CER)")]
    ax.legend(handles=handles, loc="lower right")
    style_axes(ax, ygrid=False, xgrid=True)
    save_fig(fig, "chart_05_top_pharma_products_9m26.png")
    chart_meta.append(("chart_05_top_pharma_products_9m26.png", "Top 12 Pharmaceuticals Products — 9M 2026 Sales & CER Growth", "Products & Pipeline"))

    # ------------------------------------------------------------------
    # CHART 06: Diagnostics Customer Areas (FY24A-FY30E)
    # ------------------------------------------------------------------
    diag_rows = [
        ("Core Lab (cobas / Elecsys)", 15, NAVY),
        ("Molecular Lab (incl. AXELIOS 1 SBX)", 16, ROCHE_BLUE),
        ("Near Patient Care (PoC / Diabetes)", 17, LIGHT_BLUE),
        ("Pathology Lab (Ventana + PathAI)", 18, TEAL),
    ]
    d_vals = [np.array(load_series(ws_rev, r, f24_30_cols)) / 1000.0 for _, r, _ in diag_rows]
    d_tot = np.sum(d_vals, axis=0)
    d_g = [None] + [(d_tot[i] / d_tot[i-1] - 1) * 100.0 for i in range(1, len(d_tot))]

    fig, ax1 = plt.subplots(figsize=(10.2, 5.4))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.09, right=0.89)
    add_header_footer(
        fig,
        "Diagnostics Division Sales by Customer Area & Recovery Trajectory (FY2024A–FY2030E)",
        "China VBP pricing trough passes in FY26E; AXELIOS 1 (SBX NGS), Elecsys pTau217 & Pathology Lab drive +4.1% 5Y CHF CAGR",
        "Roche FY2025 Finance Report; Analyst Diagnostics Segment Model (CHF Billions)"
    )
    bot = np.zeros(len(f24_30_lbls))
    for idx, (nm, _, col) in enumerate(diag_rows):
        ax1.bar(x7, d_vals[idx], bottom=bot, width=0.55, color=col, label=nm, edgecolor="#FFFFFF", lw=0.4, zorder=3)
        bot += d_vals[idx]
    for xi, tot in zip(x7, bot):
        ax1.text(xi, tot + 0.3, f"{tot:.2f}B", ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=NAVY)
    ax1.set_xticks(x7)
    ax1.set_xticklabels(f24_30_lbls)
    ax1.set_ylabel("Diagnostics Sales (CHF Billions)")
    ax1.set_ylim(0, 20.5)
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x7[1:], d_g[1:], color=AMBER, marker="s", lw=2.2, ms=6, label="Division CHF Growth (%)", zorder=5)
    for xi, gv in zip(x7[1:], d_g[1:]):
        ax2.text(xi, gv + (0.7 if gv >= 0 else -1.1), f"{gv:+.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=AMBER)
    ax2.set_ylabel("YoY CHF Growth (%)", color=AMBER)
    ax2.set_ylim(-8, 12)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2)
    save_fig(fig, "chart_06_diagnostics_customer_areas.png")
    chart_meta.append(("chart_06_diagnostics_customer_areas.png", "Diagnostics Division Sales by Customer Area & Growth Trajectory", "Diagnostics Division"))

    # ------------------------------------------------------------------
    # CHART 07: Dual-Class Structure — RO.SW (Bearer) vs ROP.SW (Participation Cert)
    # ------------------------------------------------------------------
    rop = load_csv_close(DATA_DIR / "hist_ROP_SW.csv")
    dc = pd.concat({"RO.SW": ro, "ROP.SW": rop}, axis=1).ffill().dropna()
    dc = dc.loc[dc.index >= "2024-01-01"].copy()
    dc["SpreadPct"] = (dc["RO.SW"] / dc["ROP.SW"] - 1.0) * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(10.2, 5.8), gridspec_kw={"height_ratios": [1.4, 1]}, sharex=True)
    fig.subplots_adjust(top=0.84, bottom=0.12, left=0.09, right=0.95, hspace=0.14)
    add_header_footer(
        fig,
        "Dual-Class Governance Spread — RO.SW (Bearer Voting) vs. ROP.SW (Participation Cert)",
        "1:1 identical economic & dividend rights post-March 2026 Genussschein conversion | Bearer voting premium narrowed to +2.15%",
        "Yahoo Finance (SIX: RO.SW & ROP.SW, Jan 2024–Nov 2026); Roche March 2026 AGM Release"
    )
    ax1.plot(dc.index, dc["RO.SW"], color=NAVY, lw=1.9, label="RO.SW Bearer Voting (106.7M shares) — CHF 412.80")
    ax1.plot(dc.index, dc["ROP.SW"], color=ROCHE_BLUE, lw=1.7, ls="--", label="ROP.SW Participation Cert (702.6M certs) — CHF 404.10")
    ax1.axvline(pd.Timestamp("2026-03-17"), color=AMBER, ls=":", lw=1.4)
    ax1.text(pd.Timestamp("2026-03-22"), dc["RO.SW"].min() * 1.03, "Mar 17, 2026:\nROG → ROP\nConversion", fontsize=8, color=AMBER, fontweight="bold")
    ax1.set_ylabel("Share Price (CHF)")
    ax1.legend(loc="upper left")
    style_axes(ax1)

    ax2.fill_between(dc.index, dc["SpreadPct"], 0, color=LIGHT_BLUE, alpha=0.55)
    ax2.plot(dc.index, dc["SpreadPct"], color=NAVY, lw=1.5, label=f"RO.SW Premium over ROP.SW (Latest: {dc['SpreadPct'].iloc[-1]:+.2f}%)")
    ax2.axhline(dc["SpreadPct"].mean(), color=RED, ls="--", lw=1.1, label=f"Period Average: {dc['SpreadPct'].mean():+.2f}%")
    ax2.set_ylabel("Voting Premium (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.legend(loc="upper right")
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    style_axes(ax2)
    save_fig(fig, "chart_07_dual_class_ro_vs_rop.png")
    chart_meta.append(("chart_07_dual_class_ro_vs_rop.png", "Dual-Class Governance Spread (RO.SW vs ROP.SW)", "Governance & Capital Structure"))

    # ------------------------------------------------------------------
    # CHART 08: Structural CHF FX Headwind (CER vs CHF Growth & USD/CHF Trend)
    # ------------------------------------------------------------------
    usdchf = load_csv_close(DATA_DIR / "hist_CHF_X.csv")
    usdchf_3y = usdchf.loc[usdchf.index >= "2023-11-27"]
    periods = ["FY2025\nGroup", "H1 2026\nGroup", "9M 2026\nGroup", "9M 2026\nPharma", "9M 2026\nDiag."]
    cer_vals = [7.0, 6.0, 6.0, 7.0, 4.0]
    chf_vals = [2.0, 0.0, 1.0, 2.0, 0.0]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.6, 5.1), gridspec_kw={"width_ratios": [1.15, 1]})
    fig.subplots_adjust(top=0.82, bottom=0.15, left=0.08, right=0.96, wspace=0.25)
    add_header_footer(
        fig,
        "Structural Swiss Franc (CHF) Appreciation — CER vs. Reported CHF Growth Gap",
        "Strong CHF shaved ~500 bps off reported top-line growth in FY25–9M26 as USD/CHF fell from ~0.92 to 0.8345",
        "Roche FY2025 Finance Report, H1 2026 Interim Report, 9M 2026 Sales Release; Yahoo Finance (CHF=X)"
    )
    xp = np.arange(len(periods))
    w = 0.35
    b1 = ax1.bar(xp - w/2, cer_vals, width=w, color=ROCHE_BLUE, label="Constant Exchange Rate (CER %)", zorder=3)
    b2 = ax1.bar(xp + w/2, chf_vals, width=w, color=NAVY, label="Reported CHF Growth (%)", zorder=3)
    for b in b1:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.2, f"+{b.get_height():.0f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=ROCHE_BLUE)
    for b in b2:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.2, f"{b.get_height():+.0f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(xp)
    ax1.set_xticklabels(periods, fontsize=8.5)
    ax1.set_ylabel("YoY Sales Growth (%)")
    ax1.set_ylim(0, 9.5)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.legend(loc="upper right")
    ax1.set_title("A. CER vs. Reported CHF Sales Growth", fontsize=10, color=NAVY, pad=8)
    style_axes(ax1)

    ax2.plot(usdchf_3y.index, usdchf_3y.values, color=RED, lw=1.8, label="USD/CHF Spot Rate")
    ax2.axhline(0.8345, color=NAVY, ls="--", lw=1.1, label="Nov 27, 2026 Close: 0.8345")
    ax2.set_ylabel("CHF per 1 USD (Lower = Stronger CHF)")
    ax2.set_title("B. 3-Year USD/CHF Exchange Rate", fontsize=10, color=NAVY, pad=8)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax2.xaxis.set_major_locator(mdates.MonthLocator(interval=6))
    ax2.legend(loc="upper right")
    style_axes(ax2)
    save_fig(fig, "chart_08_chf_fx_headwind_cer_vs_chf.png")
    chart_meta.append(("chart_08_chf_fx_headwind_cer_vs_chf.png", "CHF FX Headwind — CER vs. Reported CHF Growth & USD/CHF Trend", "FX & Macro Risk"))

    # ------------------------------------------------------------------
    # CHART 10: Gross, Core Operating & IFRS EBIT Margins (FY22A-FY30E)
    # ------------------------------------------------------------------
    gm = [v * 100.0 for v in load_series(ws_is, 12, annual_cols)]
    core_om = [v * 100.0 for v in load_series(ws_is, 43, annual_cols)]
    ifrs_om = [v * 100.0 for v in load_series(ws_is, 19, annual_cols)]

    fig, ax = plt.subplots(figsize=(10.2, 5.4))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.09, right=0.95)
    add_header_footer(
        fig,
        "Profitability & Margin Expansion Trajectory (FY2022A–FY2030E)",
        "Gross margin rises toward 75.3% on biologics mix; IFRS EBIT margin expands +440 bps (FY25A→FY30E) as impairments normalize",
        "Roche FY2022–FY2025 Finance Reports (IFRS & Non-GAAP Core); Analyst Estimates"
    )
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.3, ms=6, label="Gross Margin (% Total Rev)")
    ax.plot(x, core_om, color=ROCHE_BLUE, marker="s", lw=2.2, ms=6, ls="--", label="Core Operating Margin (Non-GAAP, % Total Rev)")
    ax.plot(x, ifrs_om, color=GREEN, marker="^", lw=2.3, ms=6, label="IFRS EBIT Margin (Statutory, SBC Expensed)")
    ax.axvline(3.5, color="#94A3B8", ls="--", lw=1.0)
    for xi, (g, c, e) in enumerate(zip(gm, core_om, ifrs_om)):
        ax.text(xi, g + 1.4, f"{g:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(xi, c + 1.5, f"{c:.1f}%", ha="center", fontsize=8, color=ROCHE_BLUE)
        ax.text(xi, e - 2.6, f"{e:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax.annotate("FY24A Goodwill/Intangible\nImpairments (CHF 5.4B)", xy=(2, ifrs_om[2]), xytext=(2.5, 13.5),
                fontsize=8, color=RED, fontweight="bold", arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
    ax.set_xticks(x)
    ax.set_xticklabels(annual_lbls)
    ax.set_ylabel("Margin (% of Total IFRS Revenue)")
    ax.set_ylim(10, 84)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="center right")
    style_axes(ax)
    save_fig(fig, "chart_10_gross_and_operating_margins.png")
    chart_meta.append(("chart_10_gross_and_operating_margins.png", "Gross Margin, Core Operating Margin & IFRS EBIT Margin (FY22A–FY30E)", "Profitability Analysis"))

    # ------------------------------------------------------------------
    # CHART 11: FY2025 IFRS Operating Profit to Core Operating Profit Bridge
    # ------------------------------------------------------------------
    # Exact FY2025 Finance Report p.148 / Core results table:
    # IFRS EBIT 18,476 + Global Restructuring 1,105 + Amort of Intangibles 1,185 + Impairment of Intangibles 612 + M&A & Other 455 = Core Op Profit 21,833 (Delta 3,357)
    steps = ["FY25A IFRS\nEBIT\n(SBC Expensed)", "Global\nRestructuring\nPlans", "Amortization\nof Intangibles",
             "Impairment\nof Intangibles", "M&A, Legal\n& Other\nNon-Core", "FY25A Core\nOperating Profit\n(Non-GAAP)"]
    vals_b = [18476, 1105, 1185, 612, 455, 21833]
    starts = [0, 18476, 19581, 20766, 21378, 0]
    bar_cols = [NAVY, AMBER, ROCHE_BLUE, RED, LIGHT_BLUE, GREEN]

    fig, ax = plt.subplots(figsize=(10.2, 5.4))
    fig.subplots_adjust(top=0.83, bottom=0.16, left=0.09, right=0.95)
    add_header_footer(
        fig,
        "FY2025 Statutory IFRS EBIT to Non-GAAP Core Operating Profit Bridge",
        "Strict GAAP/Non-GAAP separation: Total Non-Core adjustments CHF 3,357M (5.3% of rev); SBC (CHF 857M) remains expensed in both",
        "Roche FY2025 Finance Report (Alternative Performance Measures / Core Results Reconciliation, CHF Millions)"
    )
    xb = np.arange(len(steps))
    for i in range(len(steps)):
        h = vals_b[i]
        b = starts[i]
        ax.bar(xb[i], h, bottom=b, width=0.56, color=bar_cols[i], edgecolor="#FFFFFF", lw=0.6, zorder=3)
        top_y = b + h
        lbl = f"CHF {h:,}M" if i in (0, 5) else f"+{h:,}M"
        ax.text(xb[i], top_y + 350, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold",
                color=NAVY if i in (0, 5) else "#334155")
        if i < 5:
            ax.plot([xb[i] + 0.28, xb[i+1] - 0.28], [top_y, top_y], color="#94A3B8", ls=":", lw=1.0)
    ax.set_xticks(xb)
    ax.set_xticklabels(steps, fontsize=8.5)
    ax.set_ylabel("CHF Millions")
    ax.set_ylim(0, 25500)
    ax.yaxis.set_major_formatter(mtick.FuncFormatter(lambda v, _: f"{int(v):,}"))
    style_axes(ax)
    save_fig(fig, "chart_11_core_vs_ifrs_bridge_fy25.png")
    chart_meta.append(("chart_11_core_vs_ifrs_bridge_fy25.png", "FY2025 IFRS Operating Profit to Core Operating Profit Waterfall", "Accounting Quality & Core Reconciliation"))

    # ------------------------------------------------------------------
    # CHART 12: Free Cash Flow & 39+ Year Consecutive CHF Dividend Progression
    # ------------------------------------------------------------------
    cfo = [v / 1000.0 for v in load_series(ws_cf, 11, annual_cols)]
    capex = [abs(v) / 1000.0 for v in load_series(ws_cf, 15, annual_cols)]
    fcf = [v / 1000.0 for v in load_series(ws_cf, 19, annual_cols)]
    dps = load_series(ws_is, 33, annual_cols)

    fig, ax1 = plt.subplots(figsize=(10.3, 5.5))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.09, right=0.90)
    add_header_footer(
        fig,
        "Operating Cash Flow, Capital Expenditures, Free Cash Flow & Dividend Progression",
        "FCF expands from CHF 13.1B (FY25A) to CHF 19.5B (FY30E), covering Roche's 39+ year consecutive CHF dividend streak by >2.2x",
        "Roche FY2022–FY2025 Finance Reports (IFRS Cash Flow); Analyst Estimates (FY26E–FY30E)"
    )
    w3 = 0.26
    ax1.bar(x - w3, cfo, width=w3, color=LIGHT_BLUE, label="Operating Cash Flow (CFO)", zorder=3)
    ax1.bar(x, fcf, width=w3, color=NAVY, label="Free Cash Flow (CFO − |CapEx|)", zorder=3)
    ax1.bar(x + w3, capex, width=w3, color=AMBER, label="Total CapEx (PP&E + Intangibles)", zorder=3)
    for xi, fv in zip(x, fcf):
        ax1.text(xi, fv + 0.4, f"{fv:.1f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color="#94A3B8", ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(annual_lbls)
    ax1.set_ylabel("Cash Flow (CHF Billions)")
    ax1.set_ylim(0, 31)
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, dps, color=GREEN, marker="D", lw=2.3, ms=5.5, label="Dividend / Share (CHF, Right Axis)", zorder=5)
    for xi, dv in zip(x, dps):
        ax2.text(xi, dv + 0.16, f"{dv:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Dividend per Share / Participation Cert (CHF)", color=GREEN)
    ax2.set_ylim(8.0, 12.0)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2)
    save_fig(fig, "chart_12_free_cash_flow_and_dividends.png")
    chart_meta.append(("chart_12_free_cash_flow_and_dividends.png", "Cash Flow Generation (CFO, CapEx, FCF) & CHF Dividend Progression", "Cash Flow & Capital Allocation"))

    # ------------------------------------------------------------------
    # CHART 14: Scenario Analysis — Bear / Base / Bull Revenue & Core EPS (FY25A-FY30E)
    # ------------------------------------------------------------------
    yrs_sc = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xs = np.arange(len(yrs_sc))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.6, 5.1))
    fig.subplots_adjust(top=0.81, bottom=0.14, left=0.08, right=0.96, wspace=0.22)
    add_header_footer(
        fig,
        "Scenario Modeling — Bear, Base & Bull Financial Trajectories (FY2025A–FY2030E)",
        "Targets: Bear CHF 360 (-12.8%, SELL) | Base CHF 442 (+7.1%, HOLD) | Bull CHF 537 (+30.1%, BUY) | Prob-Wtd EV: CHF 440.73",
        "Roche Integrated 3-Statement Model (Scenarios Tab, Case 1/2/3 Audited with BS Check = 0.00)"
    )
    sc_styles = [("Bull", GREEN, "^", "--"), ("Base", NAVY, "o", "-"), ("Bear", RED, "v", ":")]
    for cname, col, mk, ls in sc_styles:
        revs = [v / 1000.0 for v in scen_data[cname]["rev_fy25_30"]]
        epss = scen_data[cname]["core_eps_fy25_30"]
        ax1.plot(xs, revs, color=col, marker=mk, ls=ls, lw=2.2, ms=6, label=f"{cname} (FY30E: CHF {revs[-1]:.1f}B)")
        ax2.plot(xs, epss, color=col, marker=mk, ls=ls, lw=2.2, ms=6, label=f"{cname} (FY30E: CHF {epss[-1]:.2f})")
        ax1.text(xs[-1] + 0.08, revs[-1], f"{revs[-1]:.1f}B", va="center", fontsize=8.3, fontweight="bold", color=col)
        ax2.text(xs[-1] + 0.08, epss[-1], f"{epss[-1]:.2f}", va="center", fontsize=8.3, fontweight="bold", color=col)

    ax1.fill_between(xs, [v/1000.0 for v in scen_data["Bear"]["rev_fy25_30"]],
                     [v/1000.0 for v in scen_data["Bull"]["rev_fy25_30"]], color=PALE_BLUE, alpha=0.45)
    ax2.fill_between(xs, scen_data["Bear"]["core_eps_fy25_30"],
                     scen_data["Bull"]["core_eps_fy25_30"], color=PALE_BLUE, alpha=0.45)

    ax1.set_title("A. Total IFRS Revenue (CHF Billions)", fontsize=10.2, color=NAVY, pad=8)
    ax1.set_xticks(xs); ax1.set_xticklabels(yrs_sc); ax1.set_xlim(-0.2, 5.75); ax1.set_ylim(58, 88)
    ax1.set_ylabel("CHF Billions"); ax1.legend(loc="upper left")
    style_axes(ax1)

    ax2.set_title("B. Core Diluted EPS (CHF / Share, Non-GAAP)", fontsize=10.2, color=NAVY, pad=8)
    ax2.set_xticks(xs); ax2.set_xticklabels(yrs_sc); ax2.set_xlim(-0.2, 5.75); ax2.set_ylim(16, 33)
    ax2.set_ylabel("CHF / Share"); ax2.legend(loc="upper left")
    style_axes(ax2)
    save_fig(fig, "chart_14_scenario_revenue_and_eps.png")
    chart_meta.append(("chart_14_scenario_revenue_and_eps.png", "Bear / Base / Bull Revenue & Core EPS Scenarios (FY25A–FY30E)", "Scenario Analysis"))

    # ------------------------------------------------------------------
    # CHART 15: Global Rx Pharma + IVD TAM & Roche Addressable SAM (2026E-2030E)
    # ------------------------------------------------------------------
    tam_yrs = ["2026E", "2027E", "2028E", "2029E", "2030E"]
    xt = np.arange(len(tam_yrs))
    # Anchored to Task 1 Section 8 TAM/SAM/SOM (EvaluatePharma/IQVIA & MarketsandMarkets/Kalorama):
    # Global Rx Pharma: ~$1.42T (2026E) -> ~$1.78T (2030E) (~5.8% CAGR); Global IVD: ~$106B -> ~$132B (~5.6% CAGR)
    # Roche Addressable SAM (Oncology, Neurology, Immunology, Haem, Ophth, Obesity + Core/Mol/Path IVD): ~$470B -> ~$665B (~9.1% CAGR)
    tam_rx = [1420, 1502, 1590, 1682, 1780]
    tam_ivd = [106, 112, 118, 125, 132]
    sam_roche = [470, 513, 560, 610, 665]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 5.1))
    fig.subplots_adjust(top=0.81, bottom=0.14, left=0.08, right=0.96, wspace=0.25)
    add_header_footer(
        fig,
        "Global Healthcare TAM & Roche Addressable SAM Expansion (2026E–2030E)",
        "Global Rx Pharma + IVD TAM reaches USD 1.91T by 2030E; Obesity, ER+ Breast Cancer & NGS expand Roche's SAM at +9.1% CAGR",
        "IQVIA / EvaluatePharma Industry Forecasts; Kalorama IVD Estimates; Analyst SAM Build (USD Billions)"
    )
    ax1.bar(xt, tam_rx, width=0.52, color=NAVY, label="Global Rx Pharmaceuticals TAM", zorder=3)
    ax1.bar(xt, tam_ivd, bottom=tam_rx, width=0.52, color=TEAL, label="Global In-Vitro Diagnostics (IVD) TAM", zorder=3)
    for xi, r, iv in zip(xt, tam_rx, tam_ivd):
        ax1.text(xi, r + iv + 35, f"${(r+iv)/1000:.2f}T", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_title("A. Total Addressable Market (TAM, USD B)", fontsize=10, color=NAVY, pad=8)
    ax1.set_xticks(xt); ax1.set_xticklabels(tam_yrs); ax1.set_ylabel("USD Billions"); ax1.set_ylim(0, 2250)
    ax1.legend(loc="upper left")
    style_axes(ax1)

    ax2.bar(xt, sam_roche, width=0.52, color=ROCHE_BLUE, label="Roche Addressable SAM (Core TAs + Obesity + IVD)", zorder=3)
    for xi, s in zip(xt, sam_roche):
        ax2.text(xi, s + 14, f"${s}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=ROCHE_BLUE)
    ax2.annotate("Roche 2026E SOM:\n~USD 75B (~16% SAM)\n#1 Global IVD (~16% share)",
                 xy=(0, 470), xytext=(0.6, 675), fontsize=8.2, color=NAVY, fontweight="bold",
                 bbox=dict(boxstyle="round,pad=0.35", facecolor=PALE_BLUE, edgecolor=NAVY, lw=0.8),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    ax2.set_title("B. Roche Serviceable Addressable Market (SAM, USD B)", fontsize=10, color=NAVY, pad=8)
    ax2.set_xticks(xt); ax2.set_xticklabels(tam_yrs); ax2.set_ylabel("USD Billions"); ax2.set_ylim(0, 820)
    ax2.legend(loc="lower right")
    style_axes(ax2)
    save_fig(fig, "chart_15_tam_pharma_ivd.png")
    chart_meta.append(("chart_15_tam_pharma_ivd.png", "Global Rx Pharma & IVD TAM and Roche Addressable SAM (2026E–2030E)", "Industry & Market Opportunity"))

    # ------------------------------------------------------------------
    # CHART 23: R&D Investment Intensity & 2026-2030 Launch Wave
    # ------------------------------------------------------------------
    rd_abs = [v / 1000.0 for v in load_series(ws_is, 13, annual_cols)]
    rd_pct = [v * 100.0 for v in load_series(ws_is, 14, annual_cols)]

    fig, ax1 = plt.subplots(figsize=(10.3, 5.4))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.09, right=0.90)
    add_header_footer(
        fig,
        "Industry-Leading R&D Investment & 2026–2030 Late-Stage Commercial Wave",
        "Roche invests CHF 13.4B–15.6B/yr (~20–21% of revenue), supporting 66 NMEs and up to 20 major launches by 2030",
        "Roche FY2022–FY2025 Finance Reports (IFRS R&D); Roche Pharma Day 2026 & Nov 2026 FDA Releases"
    )
    ax1.bar(x, rd_abs, width=0.56, color=[NAVY if i < 4 else ROCHE_BLUE for i in range(len(x))], label="IFRS R&D Expense (CHF B)", zorder=3)
    for xi, rv in zip(x, rd_abs):
        ax1.text(xi, rv + 0.3, f"{rv:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color="#94A3B8", ls="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(annual_lbls); ax1.set_ylabel("IFRS R&D Spend (CHF Billions)"); ax1.set_ylim(0, 20.5)
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, rd_pct, color=RED, marker="o", lw=2.2, ms=6, label="R&D Intensity (% of Total Rev)", zorder=5)
    for xi, rp in zip(x, rd_pct):
        ax2.text(xi, rp + 0.45, f"{rp:.1f}%", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax2.set_ylabel("R&D % of Total Revenue", color=RED)
    ax2.set_ylim(14, 28)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    callout = ("Key 2026–2030 Catalysts:\n"
               "• Nov 2026: Wilserdly (giredestrant) Dual FDA Approval\n"
               "• H1 2027: Fenebrutinib FDA Priority Review (RMS/PPMS)\n"
               "• 2027–28: Enicepatide (CT-388) & Petrelintide Ph III\n"
               "• 2026–28: Trontinemab Brainshuttle & AXELIOS 1 NGS")
    ax1.text(4.0, 17.5, callout, fontsize=7.8, color="#1E293B", va="top",
             bbox=dict(boxstyle="round,pad=0.4", facecolor="#F8FAFC", edgecolor=NAVY, lw=0.8))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    save_fig(fig, "chart_23_rd_intensity_and_pipeline.png")
    chart_meta.append(("chart_23_rd_intensity_and_pipeline.png", "R&D Investment Intensity & 2026–2030 Pipeline Launch Wave", "R&D & Innovation"))

    # ------------------------------------------------------------------
    # CHART 26: Debt Maturity Profile & Net Debt / EBITDA Deleveraging
    # ------------------------------------------------------------------
    # FY2025 Finance Report Note 21 p.100 exact bond maturity ladder:
    mat_lbls = ["<1Y\n(2026)", "1–2Y\n(2027)", "2–3Y\n(2028)", "3–4Y\n(2029)", "4–5Y\n(2030)", ">5Y\n(2031+)"]
    mat_vals = [2.8, 3.1, 3.2, 2.7, 2.7, 15.7]
    nd_ebitda = load_series(ws_bs, 49, annual_cols)
    net_debt = [v / 1000.0 for v in load_series(ws_bs, 34, annual_cols)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.6, 5.1))
    fig.subplots_adjust(top=0.81, bottom=0.15, left=0.08, right=0.92, wspace=0.28)
    add_header_footer(
        fig,
        "Balance Sheet Strength — Bond Maturity Ladder & Net Debt Deleveraging",
        "AA / Aa2 credit profile with 52% of bonds maturing beyond 5 years; organic FCF drives transition to net cash by FY2029E",
        "Roche FY2025 Finance Report (Note 21 Debt Maturities, p.100); Analyst Balance Sheet Model"
    )
    xm = np.arange(len(mat_lbls))
    ax1.bar(xm, mat_vals, width=0.56, color=[AMBER if i < 2 else (ROCHE_BLUE if i < 5 else NAVY) for i in range(6)], zorder=3)
    for xi, mv in zip(xm, mat_vals):
        ax1.text(xi, mv + 0.35, f"CHF {mv:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.set_title("A. Bond & Note Maturity Profile (FY25A, CHF B)", fontsize=10, color=NAVY, pad=8)
    ax1.set_xticks(xm); ax1.set_xticklabels(mat_lbls, fontsize=8.3); ax1.set_ylabel("Principal Maturing (CHF Billions)")
    ax1.set_ylim(0, 18.5)
    style_axes(ax1)

    ax2.bar(x, net_debt, width=0.55, color=[RED if v > 0 else GREEN for v in net_debt], alpha=0.85, label="Net Financial Debt / (Cash) (CHF B)", zorder=3)
    ax2.axhline(0, color="#334155", lw=1.0)
    ax2.set_title("B. Net Financial Debt & Leverage (FY22A–FY30E)", fontsize=10, color=NAVY, pad=8)
    ax2.set_xticks(x); ax2.set_xticklabels(annual_lbls, fontsize=7.8, rotation=25)
    ax2.set_ylabel("Net Financial Debt (CHF Billions)")
    ax2.set_ylim(-20, 24)
    style_axes(ax2)

    ax2b = ax2.twinx()
    ax2b.spines["top"].set_visible(False)
    ax2b.plot(x, nd_ebitda, color=NAVY, marker="o", lw=2.0, ms=5, label="Net Debt / IFRS EBITDA (x)", zorder=5)
    ax2b.set_ylabel("Net Debt / IFRS EBITDA (x)", color=NAVY)
    ax2b.set_ylim(-1.0, 1.4)
    h1, l1 = ax2.get_legend_handles_labels()
    h2, l2 = ax2b.get_legend_handles_labels()
    ax2.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=7.8)
    save_fig(fig, "chart_26_debt_maturity_and_net_debt.png")
    chart_meta.append(("chart_26_debt_maturity_and_net_debt.png", "Bond Maturity Profile & Net Debt / EBITDA Deleveraging", "Balance Sheet & Credit"))

    # ------------------------------------------------------------------
    # CHART 28: CORE PRIORITY — Centered 5x5 DCF Sensitivity Heatmap (WACC x g)
    # ------------------------------------------------------------------
    g_vals = [ws_dcf.cell(67, c).value * 100.0 for c in range(3, 8)]
    wacc_vals = [ws_dcf.cell(r, 2).value * 100.0 for r in range(68, 73)]
    grid = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(68, 73)])

    fig, ax = plt.subplots(figsize=(9.8, 5.6))
    fig.subplots_adjust(top=0.82, bottom=0.14, left=0.14, right=0.88)
    add_header_footer(
        fig,
        "DCF Perpetuity Sensitivity Matrix — Implied Fair Value per Share (CHF)",
        "Centered at Base Case CHF WACC = 5.37% and Terminal Growth g = 1.50% (Base Value: CHF 501.42 vs. Current RO.SW CHF 412.80)",
        "Roche DCF Valuation Model (DCF Tab Rows 67–72, Live Formula Grid; Post-Chugai MV NCI Deduction)"
    )
    im = ax.imshow(grid, cmap="RdYlGn", aspect="auto", vmin=350, vmax=660)
    cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    cbar.set_label("Implied Share Price (CHF)", fontsize=9)

    ax.set_xticks(np.arange(5))
    ax.set_xticklabels([f"{g:.2f}%" for g in g_vals], fontweight="bold")
    ax.set_yticks(np.arange(5))
    ax.set_yticklabels([f"{w:.2f}%" for w in wacc_vals], fontweight="bold")
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g — CHF Nominal)", fontweight="bold", labelpad=8)
    ax.set_ylabel("CHF Weighted Average Cost of Capital (WACC)", fontweight="bold", labelpad=8)

    for i in range(5):
        for j in range(5):
            val = grid[i, j]
            ret = (val / 412.80 - 1.0) * 100.0
            is_center = (i == 2 and j == 2)
            txt_col = "#111827" if 400 <= val <= 610 else "#FFFFFF"
            ax.text(j, i, f"CHF {val:.2f}\n({ret:+.1f}%)", ha="center", va="center",
                    fontsize=9.2 if is_center else 8.4,
                    fontweight="bold" if is_center else "normal", color=txt_col)
            if is_center:
                rect = plt.Rectangle((j - 0.5, i - 0.5), 1, 1, fill=False, edgecolor=NAVY, linewidth=3.0)
                ax.add_patch(rect)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    chart_meta.append(("chart_28_dcf_sensitivity_heatmap.png", "Centered 5×5 DCF Sensitivity Heatmap (WACC × Terminal g) [CORE]", "DCF Valuation"))

    # ------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Bridge (Highlighting Chugai MV NCI)
    # ------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C44"].value) / 1000.0
    pv_tv = float(ws_dcf["C49"].value) / 1000.0
    imp_ev = float(ws_dcf["C50"].value) / 1000.0
    debt = float(ws_dcf["C53"].value) / 1000.0       # negative
    nci_mv = float(ws_dcf["C55"].value) / 1000.0     # negative
    cash_assoc = (float(ws_dcf["C56"].value) + float(ws_dcf["C57"].value)) / 1000.0
    imp_eq = float(ws_dcf["C58"].value) / 1000.0

    b_lbls = ["PV of 5Y\nUFCF", "PV of\nTerminal\nValue", "Implied\nEnterprise\nValue",
              "Less: Gross\nFinancial\nDebt", "Less: Chugai\nMV NCI &\nOther NCI", "Plus: Cash,\nMkt Sec &\nAssociates",
              "Implied\nEquity Value\n(Roche Sh.)"]
    b_heights = [pv_ufcf, pv_tv, imp_ev, abs(debt), abs(nci_mv), cash_assoc, imp_eq]
    b_bots = [0, pv_ufcf, 0, imp_ev + debt, imp_ev + debt + nci_mv, imp_ev + debt + nci_mv, 0]
    b_cols = [ROCHE_BLUE, MID_BLUE, NAVY, RED, "#991B1B", GREEN, "#14532D"]
    b_signs = [f"+{pv_ufcf:.1f}B", f"+{pv_tv:.1f}B", f"{imp_ev:.1f}B",
               f"{debt:.1f}B", f"{nci_mv:.1f}B", f"+{cash_assoc:.1f}B", f"{imp_eq:.1f}B\n(CHF 501.42/sh)"]

    fig, ax = plt.subplots(figsize=(10.5, 5.6))
    fig.subplots_adjust(top=0.82, bottom=0.16, left=0.09, right=0.96)
    add_header_footer(
        fig,
        "DCF Perpetuity Enterprise-to-Equity Value Bridge (Chugai Market-Value NCI Adjusted)",
        "Deducting Chugai's 38.9% Tokyo public float (CHF 24.5B) vs. IFRS book NCI (CHF 4.0B) reduces implied value by CHF 25.28/share",
        "Roche DCF Valuation Model (DCF Tab Rows 44–63); Chugai 4519.T Close JPY 7,371 @ JPY/CHF 0.005240"
    )
    xbr = np.arange(len(b_lbls))
    for i in range(len(b_lbls)):
        ax.bar(xbr[i], b_heights[i], bottom=b_bots[i], width=0.58, color=b_cols[i], edgecolor="#FFFFFF", lw=0.6, zorder=3)
        y_top = b_bots[i] + b_heights[i]
        ax.text(xbr[i], y_top + 7, b_signs[i], ha="center", va="bottom", fontsize=8.2, fontweight="bold", color="#1E293B")
    ax.annotate("Chugai MV NCI Nuance:\nIFRS Book NCI = CHF 4.0B\nMarket-Value NCI = CHF 24.6B\nImpact = -CHF 25.28 / share",
                xy=(4, imp_ev + debt + nci_mv * 0.5), xytext=(3.6, 155),
                fontsize=8.2, color="#991B1B", fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.4", facecolor="#FEF2F2", edgecolor="#991B1B", lw=0.9),
                arrowprops=dict(arrowstyle="->", color="#991B1B", lw=1.1))
    ax.set_xticks(xbr); ax.set_xticklabels(b_lbls, fontsize=8.3)
    ax.set_ylabel("CHF Billions")
    ax.set_ylim(0, 520)
    style_axes(ax)
    save_fig(fig, "chart_29_dcf_ev_to_equity_bridge.png")
    chart_meta.append(("chart_29_dcf_ev_to_equity_bridge.png", "DCF Enterprise-to-Equity Bridge & Chugai Market-Value NCI Impact", "DCF Valuation & NCI Nuance"))

    # ------------------------------------------------------------------
    # CHART 30: Global Peers — EBITDA Margin vs. EV/LTM EBITDA Scatter
    # ------------------------------------------------------------------
    peer_rows = list(range(6, 16))
    p_tickers, p_ebitda_m, p_ev_eb, p_sub = [], [], [], []
    for r in peer_rows:
        nm = ws_comps.cell(r, 1).value
        tkr = nm.split("(")[-1].replace(")", "")
        p_tickers.append(tkr)
        p_sub.append(ws_comps.cell(r, 2).value)
        p_ebitda_m.append(float(ws_comps.cell(r, 9).value) * 100.0)
        p_ev_eb.append(float(ws_comps.cell(r, 11).value))

    roche_m = float(ws_comps.cell(25, 9).value) * 100.0
    roche_mult = float(ws_comps.cell(25, 11).value)

    fig, ax = plt.subplots(figsize=(10.2, 5.5))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.09, right=0.95)
    add_header_footer(
        fig,
        "Comparable Companies — LTM EBITDA Margin vs. EV / LTM EBITDA Multiple",
        "Roche (38.8% Core EBITDA margin, 15.7x EV/EBITDA) trades modestly below the 10-peer median (16.5x) despite #1 IVD franchise",
        "Yahoo Finance Market Data (2026-11-27); Roche Comparable Companies Model (USD Equivalent Basis)"
    )
    for tkr, m, mult, sub in zip(p_tickers, p_ebitda_m, p_ev_eb, p_sub):
        is_diag = "Diag" in sub
        col = TEAL if is_diag else MID_BLUE
        mk = "s" if is_diag else "o"
        ax.scatter(m, mult, s=95, color=col, marker=mk, edgecolor="#FFFFFF", linewidth=0.8, zorder=4)
        dx, dy = 0.6, 0.35
        if tkr in ("MRK", "NVS"):
            dy = -1.1
        elif tkr == "AZN":
            dx, dy = -2.2, 0.6
        ax.text(m + dx, mult + dy, tkr, fontsize=8.5, fontweight="bold", color="#334155")

    ax.scatter(roche_m, roche_mult, s=210, color=RED, marker="*", edgecolor=NAVY, linewidth=0.9, zorder=6, label="Roche Holding AG (RO.SW)")
    ax.annotate("ROCHE (RO.SW)\n38.8% Margin | 15.7x EV/EBITDA", xy=(roche_m, roche_mult),
                xytext=(roche_m + 3.0, roche_mult - 4.0), fontsize=8.5, fontweight="bold", color=RED,
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#FEF2F2", edgecolor=RED, lw=0.8),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))

    # Trendline across pharma peers
    ph_m = [m for m, s in zip(p_ebitda_m, p_sub) if "Diag" not in s]
    ph_ev = [v for v, s in zip(p_ev_eb, p_sub) if "Diag" not in s]
    coef = np.polyfit(ph_m, ph_ev, 1)
    xs_l = np.linspace(24, 55, 50)
    ax.plot(xs_l, np.polyval(coef, xs_l), color=GRAY, ls="--", lw=1.2, label=f"Pharma Peer Regression (Slope = {coef[0]:.2f}x / 1% Margin)")

    handles = [
        plt.Line2D([0], [0], marker="o", color="w", markerfacecolor=MID_BLUE, markersize=8, label="Global Pharma Peers (8)"),
        plt.Line2D([0], [0], marker="s", color="w", markerfacecolor=TEAL, markersize=8, label="Diagnostics & Life Sci. Peers (2: ABT, DHR)"),
        plt.Line2D([0], [0], marker="*", color="w", markerfacecolor=RED, markeredgecolor=NAVY, markersize=12, label="Roche Holding AG (RO.SW)"),
        plt.Line2D([0], [0], color=GRAY, ls="--", lw=1.2, label="Global Pharma Linear Trend"),
    ]
    ax.legend(handles=handles, loc="upper left")
    ax.set_xlabel("LTM EBITDA Margin (%)")
    ax.set_ylabel("EV / LTM EBITDA (x)")
    ax.set_xlim(20, 58)
    ax.set_ylim(7, 30.5)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    style_axes(ax, ygrid=True, xgrid=True)
    save_fig(fig, "chart_30_comps_margin_vs_multiple.png")
    chart_meta.append(("chart_30_comps_margin_vs_multiple.png", "Global Peers EBITDA Margin vs. EV/EBITDA Valuation Scatter", "Comparable Companies"))

    # ------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison (EV/EBITDA & Fwd P/E Horizontal Bars)
    # ------------------------------------------------------------------
    p_pe = [float(ws_comps.cell(r, 12).value) for r in peer_rows]
    roche_pe = float(ws_comps.cell(25, 12).value)
    med_ev = float(ws_comps.cell(19, 11).value)
    med_pe = float(ws_comps.cell(19, 12).value)

    all_tkr = p_tickers + ["RO.SW"]
    all_ev = p_ev_eb + [roche_mult]
    all_pe = p_pe + [roche_pe]

    ord_ev = np.argsort(all_ev)
    ord_pe = np.argsort(all_pe)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.6, 5.5))
    fig.subplots_adjust(top=0.81, bottom=0.13, left=0.10, right=0.96, wspace=0.28)
    add_header_footer(
        fig,
        "Relative Valuation Multiples — Roche vs. 10 Global Biopharma & Diagnostics Peers",
        "Roche trades at 15.7x EV/Core EBITDA (-5% vs. 16.5x peer median) and 19.6x FY27E Core P/E (+15% vs. 17.1x peer median)",
        "Yahoo Finance Market Data (2026-11-27); Roche Comparable Companies Model (Comparable Companies Tab)"
    )
    y1 = np.arange(len(all_tkr))
    c1 = [RED if all_tkr[i] == "RO.SW" else (TEAL if all_tkr[i] in ("ABT", "DHR") else ROCHE_BLUE) for i in ord_ev]
    ax1.barh(y1, [all_ev[i] for i in ord_ev], color=c1, height=0.62, zorder=3)
    ax1.axvline(med_ev, color=NAVY, ls="--", lw=1.4, label=f"10-Peer Median: {med_ev:.1f}x")
    for idx, i in enumerate(ord_ev):
        ax1.text(all_ev[i] + 0.35, idx, f"{all_ev[i]:.1f}x", va="center", fontsize=8.2,
                 fontweight="bold" if all_tkr[i] == "RO.SW" else "normal",
                 color=RED if all_tkr[i] == "RO.SW" else "#334155")
    ax1.set_yticks(y1); ax1.set_yticklabels([all_tkr[i] for i in ord_ev], fontweight="bold")
    ax1.set_xlim(0, 32); ax1.set_xlabel("EV / LTM EBITDA (x)"); ax1.set_title("A. EV / LTM EBITDA", fontsize=10, color=NAVY, pad=8)
    ax1.legend(loc="lower right")
    style_axes(ax1, ygrid=False, xgrid=True)

    c2 = [RED if all_tkr[i] == "RO.SW" else (TEAL if all_tkr[i] in ("ABT", "DHR") else ROCHE_BLUE) for i in ord_pe]
    ax2.barh(y1, [all_pe[i] for i in ord_pe], color=c2, height=0.62, zorder=3)
    ax2.axvline(med_pe, color=NAVY, ls="--", lw=1.4, label=f"10-Peer Median: {med_pe:.1f}x")
    for idx, i in enumerate(ord_pe):
        ax2.text(all_pe[i] + 0.35, idx, f"{all_pe[i]:.1f}x", va="center", fontsize=8.2,
                 fontweight="bold" if all_tkr[i] == "RO.SW" else "normal",
                 color=RED if all_tkr[i] == "RO.SW" else "#334155")
    ax2.set_yticks(y1); ax2.set_yticklabels([all_tkr[i] for i in ord_pe], fontweight="bold")
    ax2.set_xlim(0, 32); ax2.set_xlabel("Forward NTM P/E (x)"); ax2.set_title("B. Forward NTM P/E", fontsize=10, color=NAVY, pad=8)
    ax2.legend(loc="lower right")
    style_axes(ax2, ygrid=False, xgrid=True)
    save_fig(fig, "chart_31_peer_multiples_comparison.png")
    chart_meta.append(("chart_31_peer_multiples_comparison.png", "Global Peer Multiples Comparison (EV/EBITDA & Forward P/E)", "Comparable Companies"))

    # ------------------------------------------------------------------
    # CHART 32: CORE PRIORITY — Valuation Football Field
    # ------------------------------------------------------------------
    methods = [
        ("DCF — Perpetuity Growth\n(35% Weight | WACC 5.37%, g 1.50%)", float(ws_vs["B16"].value), float(ws_vs["C16"].value), float(ws_vs["D16"].value), NAVY),
        ("DCF — Exit Multiple\n(15% Weight | 14.5x FY30E EBITDA)", float(ws_vs["B17"].value), float(ws_vs["C17"].value), float(ws_vs["D17"].value), ROCHE_BLUE),
        ("Trading Comparables\n(30% Weight | 50% EV/EBITDA + 50% P/E)", float(ws_vs["B18"].value), float(ws_vs["C18"].value), float(ws_vs["D18"].value), TEAL),
        ("Sum-of-the-Parts (SOTP)\n(20% Weight | Pharma 14.5x + Diag 18.5x)", float(ws_vs["B19"].value), float(ws_vs["C19"].value), float(ws_vs["D19"].value), PURPLE),
        ("Blended 12-Month Target\n(100% Weighted | Bear/Base/Bull)", 359.72, float(ws_vs["F20"].value), 537.31, GREEN),
    ]
    methods_rev = methods[::-1]

    fig, ax = plt.subplots(figsize=(10.6, 5.8))
    fig.subplots_adjust(top=0.77, bottom=0.13, left=0.31, right=0.95)
    add_header_footer(
        fig,
        "Roche Holding AG (RO.SW) — Multi-Methodology Valuation Football Field",
        "Blended 12M Price Target: CHF 442.00 (+7.1% price return; +9.5% total return incl. 2.4% yield) → HOLD Rating",
        "Roche Valuation Model (Valuation Summary Tab; Current RO.SW Close: CHF 412.80 as of 2026-11-27)"
    )
    yf = np.arange(len(methods_rev))
    for i, (lbl, lo, mid, hi, col) in enumerate(methods_rev):
        ax.barh(i, hi - lo, left=lo, height=0.46, color=col, alpha=0.82, edgecolor=NAVY, linewidth=0.7, zorder=3)
        ax.scatter([mid], [i], color="#FFFFFF", edgecolor="#111827", s=65, zorder=5, linewidth=1.4)
        ax.text(lo - 6, i, f"CHF {lo:.0f}", va="center", ha="right", fontsize=8.3, fontweight="bold", color="#334155")
        ax.text(hi + 6, i, f"CHF {hi:.0f}", va="center", ha="left", fontsize=8.3, fontweight="bold", color="#334155")
        ax.text(mid, i + 0.30, f"Base: CHF {mid:.0f}", va="bottom", ha="center", fontsize=8.1, fontweight="bold", color=col)

    ax.axvline(412.80, color=RED, ls="--", lw=1.8, zorder=4, label="Current RO.SW Price: CHF 412.80")
    ax.axvline(442.00, color=GREEN, ls="-", lw=2.0, zorder=4, label="12M Target Price: CHF 442.00 (+7.1%)")
    ax.set_yticks(yf)
    ax.set_yticklabels([m[0] for m in methods_rev], fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Equity Value per Share (CHF)")
    ax.set_xlim(275, 695)
    ax.set_ylim(-0.55, 4.75)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.13), ncol=2, fontsize=8.8)
    style_axes(ax, ygrid=False, xgrid=True)
    save_fig(fig, "chart_32_valuation_football_field.png")
    chart_meta.append(("chart_32_valuation_football_field.png", "Multi-Methodology Valuation Football Field (CHF/Share) [CORE]", "Valuation Summary"))

    # Write chart_index.txt
    idx_lines = [
        "ROCHE HOLDING AG (SIX: RO.SW / RO.S) — INITIATING COVERAGE CHART INDEX",
        "Report Date: 2026-11-30 | Resolution: 300 DPI | Currency: CHF (unless explicitly noted USD)",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        f"Total Charts Generated: {len(chart_meta)}",
        "=" * 92,
        f"{'No.':<5} {'Filename':<46} {'Section':<26} {'Description'}",
        "-" * 92,
    ]
    for i, (fn, desc, sec) in enumerate(chart_meta, 1):
        idx_lines.append(f"{i:02d}.   {fn:<46} {sec:<26} {desc}")
    idx_lines.append("=" * 92)
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Successfully generated {len(chart_meta)} charts and chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
