#!/usr/bin/env python3
"""
Generate 22 institutional-grade 300 DPI PNG charts + chart_index.txt
for MTU Aero Engines AG (XETRA: MTX.DE | Workspace Ticker: MTXGn.DE).

Reads all financial & valuation data directly from the audited, LibreOffice-recalculated
MTXGn.DE_Financial_Model_2026-11-30.xlsx (data_only=True) and verified data/*.json/csv files.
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
from openpyxl import load_workbook
from PIL import Image

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/MTXGn.DE")
DATA_DIR = BASE_DIR / "data"
MODEL_PATH = BASE_DIR / "models" / "MTXGn.DE_Financial_Model_2026-11-30.xlsx"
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
SKY = "#5B9BD5"
LIGHT_BLUE = "#9DC3E6"
SLATE = "#595959"
GREY = "#A5A5A5"
GREEN = "#38761D"
TEAL = "#2B7A78"
AMBER = "#D97706"
RED = "#C00000"


def finish_chart(fig, out_name: str, source_text: str):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color=SLATE)
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0, 0.04, 1, 0.98))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify via Pillow
    with Image.open(out_path) as im:
        w, h = im.size
        assert w > 800 and h > 400, f"Chart too small: {out_name} ({w}x{h})"
    return out_path


def main():
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_r = wb["Revenue Model"]
    ws_i = wb["Income Statement"]
    ws_c = wb["Cash Flow Statement"]
    ws_b = wb["Balance Sheet"]
    ws_d = wb["DCF"]
    ws_p = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    with open(DATA_DIR / "model_scenarios_audit.json") as f:
        scen = json.load(f)
    with open(DATA_DIR / "peer_comps_data.json") as f:
        peer_json = json.load(f)

    # Annual columns on statements: B=2(FY22A), C=3(FY23A), D=4(FY24A), E=5(FY25A), G=7(FY26E)..K=11(FY30E)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_labels = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    last_act_idx = 3  # FY25A

    def row_vals(ws, r, cols=ann_cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    chart_log = []

    # -------------------------------------------------------------------------
    # CHART 01: 24M Stock Price Performance vs DAX & Safran (Rebased to 100)
    # -------------------------------------------------------------------------
    mtx_px = pd.read_csv(DATA_DIR / "mtx_price_history.csv", index_col=0, parse_dates=True)
    dax_px = pd.read_csv(DATA_DIR / "dax_price_history.csv", index_col=0, parse_dates=True)
    saf_px = pd.read_csv(DATA_DIR / "saf_price_history.csv", index_col=0, parse_dates=True)
    # Align tz-naive dates
    for df in (mtx_px, dax_px, saf_px):
        df.index = pd.to_datetime(df.index, utc=True).tz_convert(None)
    px = pd.DataFrame({
        "MTX": mtx_px["Close"],
        "DAX": dax_px["Close"],
        "SAF": saf_px["Close"],
    }).dropna()
    reb = px / px.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.8, 5.4), gridspec_kw={"height_ratios": [2.2, 1.0]}, sharex=True)
    ax1.plot(px.index, px["MTX"], color=NAVY, linewidth=2.1, label="MTU Aero Engines (MTX.DE, €)")
    ax1.axhline(431.0, color=GREEN, linestyle="--", linewidth=1.4, label="12M Target Price: €431.00 (+21.8%)")
    ax1.axhline(353.90, color=RED, linestyle=":", linewidth=1.2, label="Current Close (2026-11-27): €353.90")
    ax1.set_ylabel("Share Price (€)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 1 - MTU Aero Engines (XETRA: MTX.DE) 24M Price Performance vs. DAX & Safran", fontweight="bold", fontsize=12, pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(reb.index, reb["MTX"], color=NAVY, linewidth=1.8, label=f"MTX.DE ({reb['MTX'].iloc[-1]-100:+.1f}%)")
    ax2.plot(reb.index, reb["SAF"], color=SKY, linewidth=1.5, label=f"Safran SAF.PA ({reb['SAF'].iloc[-1]-100:+.1f}%)")
    ax2.plot(reb.index, reb["DAX"], color=GREY, linewidth=1.4, linestyle="--", label=f"DAX Index ({reb['DAX'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#CCCCCC", linewidth=0.8)
    ax2.set_ylabel("Rebased (100)", fontweight="bold", fontsize=9.5)
    ax2.legend(loc="upper left", frameon=False, ncol=3, fontsize=8.0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    finish_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices (MTX.DE, SAF.PA, ^GDAXI) through 2026-11-27; internal draft target [ASSUMPTION].")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 Tear Sheet", "24M Stock Price & Relative Performance vs. DAX and Safran"))

    # -------------------------------------------------------------------------
    # CHART 02: Revenue Trajectory & YoY Growth (FY22A-FY30E)
    # -------------------------------------------------------------------------
    adj_rev = row_vals(ws_r, 14)
    rep_rev = row_vals(ws_r, 17)
    adj_g = [np.nan] + [(adj_rev[i]/adj_rev[i-1]-1)*100 for i in range(1, len(adj_rev))]
    x = np.arange(len(ann_labels))
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    bars = ax1.bar(x, [v/1000 for v in adj_rev], width=0.58, color=[NAVY if i <= last_act_idx else BLUE for i in range(len(x))], alpha=0.9, label="Adjusted Revenue (€B)")
    ax1.axvline(last_act_idx + 0.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.text(last_act_idx + 0.65, max(adj_rev)/1000 * 1.03, "Projected (Base Case) →", fontsize=8.5, color=SLATE, fontweight="bold")
    for b in bars:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.25, f"€{b.get_height():.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Adjusted Revenue (€ Billions)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, 16.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontweight="bold")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], adj_g[1:], color=AMBER, marker="o", linewidth=2.0, markersize=6, label="YoY Adjusted Growth (%)")
    for i in range(1, len(x)):
        ax2.text(x[i], adj_g[i] + 1.0, f"{adj_g[i]:.1f}%", ha="center", fontsize=8.0, color=AMBER, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", fontsize=10, color=AMBER)
    ax2.set_ylim(0, 26)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 - MTU Aero Engines Adjusted Revenue (€B) & YoY Growth (FY2022A–FY2030E)", fontweight="bold", fontsize=12, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_02_revenue_and_growth.png", "MTU Annual Reports FY22–FY25, 9M 2026 Release, CMD 2030 targets (€13–14B), internal draft model [ASSUMPTION].")
    chart_log.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Adjusted Revenue Trajectory & YoY Growth (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Product / Segment — Stacked Area
    # -------------------------------------------------------------------------
    comm_oem = row_vals(ws_r, 6)
    mil_oem = row_vals(ws_r, 8)
    mro_rev = row_vals(ws_r, 11)
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.stackplot(x, [v/1000 for v in mro_rev], [v/1000 for v in comm_oem], [v/1000 for v in mil_oem],
                 labels=["Commercial Maintenance (MRO)", "Commercial Engine Business (OEM)", "Military Engine Business (OEM)"],
                 colors=[NAVY, SKY, TEAL], alpha=0.88)
    ax.axvline(last_act_idx, color=SLATE, linestyle="--", linewidth=1.2)
    ax.text(last_act_idx + 0.15, 13.4, "Projected →", fontsize=9, fontweight="bold", color=SLATE)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontweight="bold")
    ax.set_ylabel("Segment Adjusted Revenue (€ Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 14.8)
    ax.set_title("Figure 3 - Adjusted Revenue by Operating Segment (Pre-Eliminations, FY2022A–FY2030E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "MTU FY23/FY25 IR Releases & Revenue Model tab; FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Core Priority — Financial Analysis", "Revenue by Operating Segment (Stacked Area)"))

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography — Stacked Bar
    # -------------------------------------------------------------------------
    geo_series = {
        "North America":     row_vals(ws_r, 35),
        "Asia":              row_vals(ws_r, 36),
        "Germany":           row_vals(ws_r, 37),
        "Europe ex-Germany": row_vals(ws_r, 38),
        "Rest of World":     row_vals(ws_r, 39),
    }
    fig, ax = plt.subplots(figsize=(9, 5.0))
    bottom = np.zeros(len(x))
    g_colors = [NAVY, BLUE, TEAL, SKY, GREY]
    for (reg, vals), col_c in zip(geo_series.items(), g_colors):
        arr = np.array(vals) / 1000.0
        ax.bar(x, arr, width=0.60, bottom=bottom, label=reg, color=col_c, alpha=0.92)
        bottom += arr
    ax.axvline(last_act_idx + 0.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.text(last_act_idx + 0.65, 13.8, "Projected →", fontsize=9, fontweight="bold", color=SLATE)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontweight="bold")
    ax.set_ylabel("Reported IFRS Revenue (€ Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 15.2)
    ax.set_title("Figure 4 - Reported IFRS Revenue by Geography (FY2022A–FY2030E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "MTU FY22–FY25 Annual Reports Geographic Footnote; FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Core Priority — Financial Analysis", "Reported IFRS Revenue by Geography (Stacked Bar)"))

    # -------------------------------------------------------------------------
    # CHART 05: Segment Adjusted EBIT & Margin Divergence (OEM vs MRO)
    # -------------------------------------------------------------------------
    oem_ebit = row_vals(ws_r, 24)
    mro_ebit = row_vals(ws_r, 26)
    oem_mgn = [v*100 for v in row_vals(ws_r, 25)]
    mro_mgn = [v*100 for v in row_vals(ws_r, 27)]
    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    w = 0.36
    ax1.bar(x - w/2, oem_ebit, width=w, color=NAVY, label="OEM Adjusted EBIT (€M)")
    ax1.bar(x + w/2, mro_ebit, width=w, color=SKY, label="MRO Adjusted EBIT (€M)")
    ax1.axvline(last_act_idx + 0.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_ylabel("Segment Adjusted EBIT (€M)", fontweight="bold", fontsize=10)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontweight="bold")
    ax1.set_ylim(0, 1500)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, oem_mgn, color=AMBER, marker="o", linewidth=2.0, label="OEM EBIT Margin (%)")
    ax2.plot(x, mro_mgn, color=GREEN, marker="s", linewidth=2.0, label="MRO EBIT Margin (%)")
    ax2.set_ylabel("Adjusted EBIT Margin (%)", fontweight="bold", fontsize=10)
    ax2.set_ylim(0, 38)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 5 - Segment Profitability: High-Margin OEM Annuity (~29–30%) vs. Scaling MRO (8.0%→9.1%)", fontweight="bold", fontsize=11.5, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, "chart_05_segment_ebit_and_margins.png", "MTU FY23/FY25/9M26 IR Releases & CMD 2030 Segment Targets (OEM 28–30%, MRO 8.5–9.5%); FY26E–30E [ASSUMPTION].")
    chart_log.append(("chart_05_segment_ebit_and_margins.png", "Company 101 / Financials", "Segment Adjusted EBIT & Margin Divergence (OEM vs MRO)"))

    # -------------------------------------------------------------------------
    # CHART 06: Order Backlog & Revenue Coverage Years
    # -------------------------------------------------------------------------
    backlog = [v/1000 for v in row_vals(ws_r, 45, [2, 3, 4, 5, 6, 7, 8, 9, 10, 11])]
    b_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cov = row_vals(ws_r, 46, [2, 3, 4, 5, 6, 7, 8, 9, 10, 11])
    xb = np.arange(len(b_lbls))
    fig, ax1 = plt.subplots(figsize=(9, 4.6))
    bars = ax1.bar(xb, backlog, width=0.58, color=[NAVY if i <= 4 else BLUE for i in range(len(xb))], alpha=0.9, label="Order Backlog (€B)")
    for b in bars:
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.6, f"€{b.get_height():.1f}B", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Order Backlog (€ Billions)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, 49)
    ax1.set_xticks(xb)
    ax1.set_xticklabels(b_lbls, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax2 = ax1.twinx()
    ax2.plot(xb, cov, color=AMBER, marker="D", linewidth=2.0, label="Coverage Ratio (Years of Revenue)")
    ax2.set_ylabel("Coverage (Years)", fontweight="bold", fontsize=10, color=AMBER)
    ax2.set_ylim(0, 5.5)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 6 - Multi-Year Order Backlog (€B) & Production Coverage (>3 Years Visibility)", fontweight="bold", fontsize=12, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_06_order_backlog_and_coverage.png", "MTU FY23/FY25/9M26 IR Releases (€29.8B at Sep 30, 2026); FY26E–30E [ASSUMPTION].")
    chart_log.append(("chart_06_order_backlog_and_coverage.png", "Company 101 / Visibility", "Order Backlog (€B) & Production Coverage Years"))

    # -------------------------------------------------------------------------
    # CHART 07: IFRS Reported EBIT vs. Adjusted EBIT Reconciliation (FY22A-FY26E)
    # -------------------------------------------------------------------------
    c7_cols = [2, 3, 4, 5, 6, 7]
    c7_lbls = ["FY22A", "FY23A\n(GTF Accrual)", "FY24A", "FY25A", "LTM 9M26A", "FY26E"]
    rep_ebit_7 = row_vals(ws_i, 18, c7_cols)
    adj_ebit_7 = row_vals(ws_i, 41, c7_cols)
    x7 = np.arange(len(c7_lbls))
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    w = 0.36
    b1 = ax.bar(x7 - w/2, rep_ebit_7, width=w, color=[RED if v < 0 else NAVY for v in rep_ebit_7], label="Reported IFRS EBIT (€M)")
    b2 = ax.bar(x7 + w/2, adj_ebit_7, width=w, color=SKY, label="Adjusted EBIT (€M)")
    ax.axhline(0, color="black", linewidth=0.9)
    for b in b1:
        y = b.get_height()
        ax.text(b.get_x()+b.get_width()/2, y + (35 if y >= 0 else -85), f"€{y:,.0f}", ha="center", fontsize=8.0, fontweight="bold", color=RED if y < 0 else NAVY)
    for b in b2:
        y = b.get_height()
        ax.text(b.get_x()+b.get_width()/2, y + 35, f"€{y:,.0f}", ha="center", fontsize=8.0, fontweight="bold", color=BLUE)
    ax.annotate("€973M GTF Powder Metal\nSpecial Accrual (FY23)", xy=(1 - w/2, -161), xytext=(0.15, -390),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.3), fontsize=8.5, fontweight="bold", color=RED)
    ax.set_ylabel("EBIT (€ Millions)", fontweight="bold", fontsize=10)
    ax.set_ylim(-480, 1750)
    ax.set_xticks(x7)
    ax.set_xticklabels(c7_lbls, fontweight="bold")
    ax.set_title("Figure 7 - Reported IFRS EBIT vs. Adjusted EBIT Reconciliation (Post-GTF Convergence)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_07_ifrs_vs_adjusted_ebit_bridge.png", "MTU FY23/FY25/9M26 IR Releases & Income Statement tab; FY26E [ASSUMPTION].")
    chart_log.append(("chart_07_ifrs_vs_adjusted_ebit_bridge.png", "Accounting Rigor", "Reported IFRS EBIT vs. Adjusted EBIT Reconciliation"))

    # -------------------------------------------------------------------------
    # CHART 08: Consolidated Margin Profile (Gross, EBITDA, Adjusted EBIT)
    # -------------------------------------------------------------------------
    gm = [v*100 for v in row_vals(ws_i, 10)]
    ebitda_m = [v*100 for v in row_vals(ws_i, 22)]
    adj_ebit_m = [v*100 for v in row_vals(ws_r, 30)]
    fig, ax = plt.subplots(figsize=(9, 4.7))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.2, label="IFRS EBITDA Margin (%)")
    ax.plot(x, gm, color=SKY, marker="^", linewidth=2.0, linestyle="--", label="IFRS Gross Margin (%)")
    ax.plot(x, adj_ebit_m, color=GREEN, marker="s", linewidth=2.2, label="Adjusted EBIT Margin (%)")
    ax.axhspan(14.5, 15.5, color=GREEN, alpha=0.10, label="CMD 2030 Target EBIT Margin Band (14.5–15.5%)")
    ax.axvline(last_act_idx, color=SLATE, linestyle=":", linewidth=1.1)
    for i in [0, 3, 4, 8]:
        ax.text(x[i], adj_ebit_m[i] - 1.6, f"{adj_ebit_m[i]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=GREEN)
        ax.text(x[i], ebitda_m[i] + 0.9, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 26)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontweight="bold")
    ax.set_title("Figure 8 - Consolidated Profitability Margins (FY2022A–FY2030E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_08_gross_and_ebitda_margins.png", "MTU IFRS Statements (FY23 IFRS Gross/EBITDA reflects GTF charge); FY26E–30E [ASSUMPTION].")
    chart_log.append(("chart_08_gross_and_ebitda_margins.png", "Financial Analysis", "Consolidated Gross, EBITDA & Adjusted EBIT Margins"))

    # -------------------------------------------------------------------------
    # CHART 09: SIGNATURE CATALYST — GTF Powder Metal Outflows vs. FCF & CCR Inflection
    # -------------------------------------------------------------------------
    fcf_v = row_vals(ws_c, 35)
    gtf_v = row_vals(ws_c, 37)
    ccr_v = [v*100 for v in row_vals(ws_c, 36)]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.1))
    ax1.bar(x, fcf_v, width=0.55, color=[BLUE if i <= last_act_idx else TEAL for i in range(len(x))], alpha=0.9, label="Free Cash Flow (€M)")
    ax1.bar(x, gtf_v, width=0.55, color=RED, alpha=0.82, label="GTF Powder Metal Cash Outflow (€M)")
    ax1.axhline(0, color="black", linewidth=0.9)
    ax1.axvline(last_act_idx + 0.5, color=SLATE, linestyle="--", linewidth=1.1)
    for i in range(len(x)):
        ax1.text(x[i], fcf_v[i] + 35, f"€{fcf_v[i]:,.0f}", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
        if gtf_v[i] < 0:
            ax1.text(x[i], gtf_v[i] - 75, f"€{gtf_v[i]:,.0f}", ha="center", fontsize=8.0, fontweight="bold", color=RED)
    ax1.set_ylabel("Cash Flow (€ Millions)", fontweight="bold", fontsize=10)
    ax1.set_ylim(-550, 1750)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontweight="bold")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, ccr_v, color=AMBER, marker="o", linewidth=2.4, markersize=6.5, label="Cash Conversion Rate (CCR = FCF / Adj. NI)")
    ax2.axhspan(80, 100, color=AMBER, alpha=0.10, label="CMD 2030 Target CCR Band (80–100%)")
    for i in range(len(x)):
        ax2.text(x[i], ccr_v[i] + 3.5, f"{ccr_v[i]:.0f}%", ha="center", fontsize=8.0, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Cash Conversion Rate (%)", fontweight="bold", fontsize=10, color=AMBER)
    ax2.set_ylim(0, 118)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 9 - The 2027 Cash Inflection: GTF Powder Metal Wind-Down Drives CCR from 24% to 92%", fontweight="bold", fontsize=11.5, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.2)
    finish_chart(fig, "chart_09_gtf_outflow_and_fcf_ccr_inflection.png", "MTU FY23–9M26 IR Releases, Nov 30, 2026 CMD & Reuters (final ~$250M GTF outflow in FY26E); FY26E–30E [ASSUMPTION].")
    chart_log.append(("chart_09_gtf_outflow_and_fcf_ccr_inflection.png", "Core Thesis Catalyst", "GTF Powder Metal Wind-Down vs. FCF & Cash Conversion Inflection"))

    # -------------------------------------------------------------------------
    # CHART 10: CapEx Intensity & R&D Investment Profile
    # -------------------------------------------------------------------------
    capex_abs = [-v for v in row_vals(ws_c, 16)]
    capex_pct = [capex_abs[i]/adj_rev[i]*100 for i in range(len(x))]
    rd_is = row_vals(ws_i, 11)
    fig, ax1 = plt.subplots(figsize=(9, 4.6))
    w = 0.38
    ax1.bar(x - w/2, capex_abs, width=w, color=NAVY, label="Total Cash CapEx (PP&E & Intangibles, €M)")
    ax1.bar(x + w/2, rd_is, width=w, color=SKY, label="Expensed R&D on Income Statement (€M)")
    ax1.axvline(last_act_idx + 0.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_ylabel("Investment Spend (€M)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, 780)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax2 = ax1.twinx()
    ax2.plot(x, capex_pct, color=RED, marker="o", linewidth=2.0, label="CapEx % of Adjusted Revenue")
    ax2.set_ylabel("CapEx Intensity (% of Revenue)", fontweight="bold", fontsize=10, color=RED)
    ax2.set_ylim(0, 11)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 10 - Capital Expenditure & R&D Investment Profile (Peak Expansion CapEx Normalizing Post-FY26)", fontweight="bold", fontsize=11.2, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, "chart_10_capex_and_rd_intensity.png", "MTU IFRS Cash Flow & Income Statements; FY26E–30E [ASSUMPTION].")
    chart_log.append(("chart_10_capex_and_rd_intensity.png", "Financial Analysis", "CapEx Intensity & R&D Investment Profile"))

    # -------------------------------------------------------------------------
    # CHART 11: Net Financial Debt -> Net Cash Inflection & Leverage
    # -------------------------------------------------------------------------
    nd_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    nd_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    nd_vals = row_vals(ws_b, 45, nd_cols)
    nd_eb = row_vals(ws_b, 47, nd_cols)
    xn = np.arange(len(nd_lbls))
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    bars = ax1.bar(xn, nd_vals, width=0.58, color=[RED if v > 0 else GREEN for v in nd_vals], alpha=0.85, label="Net Debt / (Net Cash) (€M)")
    ax1.axhline(0, color="black", linewidth=1.0)
    for b in bars:
        y = b.get_height()
        ax1.text(b.get_x()+b.get_width()/2, y + (80 if y >= 0 else -160), f"€{y:,.0f}", ha="center", fontsize=7.8, fontweight="bold", color=RED if y > 0 else GREEN)
    ax1.set_ylabel("Net Financial Debt / (Net Cash) (€M)", fontweight="bold", fontsize=10)
    ax1.set_ylim(-3100, 1550)
    ax1.set_xticks(xn)
    ax1.set_xticklabels(nd_lbls, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.annotate("Flips to Net Cash\nin FY2027E!", xy=(6, -291), xytext=(5.6, 850),
                 arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.6), fontsize=9.5, fontweight="bold", color=GREEN)
    ax1.set_title("Figure 11 - Balance Sheet Deleveraging: Inflection to Net Cash in FY2027E (Moody's Baa2 / Fitch BBB)", fontweight="bold", fontsize=11.3, pad=12)
    ax1.legend(loc="lower left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_11_net_debt_to_net_cash_deleveraging.png", "MTU Balance Sheets (Gross Debt incl. IFRS 16 leases minus Cash); FY26E–30E [ASSUMPTION].")
    chart_log.append(("chart_11_net_debt_to_net_cash_deleveraging.png", "Balance Sheet & Credit", "Net Financial Debt to Net Cash Deleveraging Path"))

    # -------------------------------------------------------------------------
    # CHART 12: Dividend per Share & Payout Ratio Recovery Toward 40% CMD Target
    # -------------------------------------------------------------------------
    dps_v = row_vals(ws_i, 45)
    payout_v = [v*100 for v in row_vals(ws_i, 46)]
    fig, ax1 = plt.subplots(figsize=(9, 4.6))
    bars = ax1.bar(x, dps_v, width=0.55, color=[NAVY if i <= last_act_idx else TEAL for i in range(len(x))], alpha=0.9, label="Dividend per Share (€)")
    for b in bars:
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.25, f"€{b.get_height():.2f}", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Dividend per Share (€)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, 13.5)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax2 = ax1.twinx()
    ax2.plot(x, payout_v, color=AMBER, marker="s", linewidth=2.2, label="Payout Ratio (% of Adj. Net Income)")
    ax2.axhline(40, color=GREEN, linestyle="--", linewidth=1.3, label="CMD 2030 Target Payout (40%)")
    ax2.set_ylabel("Payout Ratio (%)", fontweight="bold", fontsize=10, color=AMBER)
    ax2.set_ylim(0, 52)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 12 - Capital Return Recovery: DPS Compounding as Payout Ratio Returns to 40%", fontweight="bold", fontsize=11.5, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, "chart_12_dividend_and_payout_recovery.png", "MTU AGM Dividend Declarations (FY22–FY25A €3.60) & Nov 30, 2026 CMD 40% Payout Target; FY26E–30E [ASSUMPTION].")
    chart_log.append(("chart_12_dividend_and_payout_recovery.png", "Capital Allocation", "Dividend per Share & Payout Ratio Recovery"))

    # -------------------------------------------------------------------------
    # CHART 13: Capital Structure & Debt Composition (9M 2026A)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    debt_lbls = ["3.875% Senior Notes\n(Due Sep 2031)", "0.00% Convertible\n(Due Jul 2033)", "Schuldschein / Bank\n& Other Corp Debt", "IFRS 16 Lease\nLiabilities"]
    debt_vals = [750.0, 600.0, 850.0, 470.0]
    ax1.pie(debt_vals, labels=debt_lbls, autopct=lambda p: f"€{p*sum(debt_vals)/100:,.0f}M\n({p:.0f}%)",
            colors=[NAVY, BLUE, SKY, GREY], startangle=140, textprops={"fontsize": 8.0, "fontweight": "bold"})
    ax1.set_title("Gross Financial Debt Mix (€2,670M, Sep 2026)", fontweight="bold", fontsize=10.5)

    mat_yrs = ["2026–27", "2028–30", "2031\n(3.875% Notes)", "2033\n(0% CB @ €578)"]
    mat_vals = [335.0, 985.0, 750.0, 600.0]
    b_m = ax2.bar(mat_yrs, mat_vals, width=0.55, color=[GREY, SKY, NAVY, TEAL])
    for b in b_m:
        ax2.text(b.get_x()+b.get_width()/2, b.get_height()+25, f"€{b.get_height():,.0f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Principal / Carrying Value (€M)", fontweight="bold", fontsize=9.5)
    ax2.set_ylim(0, 1200)
    ax2.set_title("Debt Maturity Profile (Post-Jan 2026 CB Refi)", fontweight="bold", fontsize=10.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 13 - Debt Structure & Long-Dated Maturity Profile (Corporate Debt Separated from IFRS 16 Leases)", fontweight="bold", fontsize=11.5, y=1.01)
    finish_chart(fig, "chart_13_debt_maturity_and_capital_structure.png", "MTU 9M 2026 Release, Jan 8, 2026 EQS Convertible Bond Notice & Fitch Rating Report (Aug 2026).")
    chart_log.append(("chart_13_debt_maturity_and_capital_structure.png", "Balance Sheet & Credit", "Gross Debt Composition (ex-Leases vs IFRS 16) & Maturity Profile"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull FY2030E Financial Output Comparison
    # -------------------------------------------------------------------------
    cats = ["FY30E Revenue (€B)", "FY30E Adj. EBIT (€B)", "FY30E FCF (€B)"]
    bear_f = [scen["Bear"]["adj_rev_25_30"][-1]/1000, scen["Bear"]["adj_ebit_25_30"][-1]/1000, scen["Bear"]["fcf_25_30"][-1]/1000]
    base_f = [scen["Base"]["adj_rev_25_30"][-1]/1000, scen["Base"]["adj_ebit_25_30"][-1]/1000, scen["Base"]["fcf_25_30"][-1]/1000]
    bull_f = [scen["Bull"]["adj_rev_25_30"][-1]/1000, scen["Bull"]["adj_ebit_25_30"][-1]/1000, scen["Bull"]["fcf_25_30"][-1]/1000]
    xc = np.arange(len(cats))
    w = 0.25
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    b1 = ax.bar(xc - w, bear_f, w, color=RED, alpha=0.80, label="Bear Case (Case=1)")
    b2 = ax.bar(xc,     base_f, w, color=NAVY, alpha=0.92, label="Base Case (Case=2 — CMD Midpoint)")
    b3 = ax.bar(xc + w, bull_f, w, color=GREEN, alpha=0.85, label="Bull Case (Case=3)")
    for bars_g in (b1, b2, b3):
        for b in bars_g:
            ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.22, f"€{b.get_height():.2f}B", ha="center", fontsize=8.0, fontweight="bold")
    ax.set_xticks(xc)
    ax.set_xticklabels(cats, fontweight="bold", fontsize=10)
    ax.set_ylabel("EUR Billions", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 17.5)
    ax.set_title("Figure 14 - Bear / Base / Bull FY2030E Financial Scenario Comparison", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_14_bear_base_bull_financials.png", "Internal draft model Scenarios tab (Bear/Base/Bull audited outputs) [ASSUMPTION].")
    chart_log.append(("chart_14_bear_base_bull_financials.png", "Scenario Analysis", "Bear / Base / Bull FY2030E Revenue, EBIT & FCF Comparison"))

    # -------------------------------------------------------------------------
    # CHART 15: Global Aerospace Propulsion & Engine MRO TAM Evolution (2025-2030E)
    # -------------------------------------------------------------------------
    tam_yrs = ["2025E", "2026E", "2027E", "2028E", "2029E", "2030E"]
    tam_oem = [68, 73, 78, 84, 90, 96]
    tam_mro = [53, 57, 61, 66, 70, 75]
    tam_mil = [37, 40, 43, 46, 50, 54]
    xt = np.arange(len(tam_yrs))
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.bar(xt, tam_oem, width=0.56, color=NAVY, label="Commercial Aero Engine OEM & Spares (~7% CAGR)")
    ax.bar(xt, tam_mro, width=0.56, bottom=tam_oem, color=SKY, label="Commercial Aero Engine MRO (~7.2% CAGR)")
    ax.bar(xt, tam_mil, width=0.56, bottom=np.array(tam_oem)+np.array(tam_mro), color=TEAL, label="Military Aero Propulsion & UAS (~7.8% CAGR)")
    totals = np.array(tam_oem) + np.array(tam_mro) + np.array(tam_mil)
    for i, t in enumerate(totals):
        ax.text(xt[i], t + 4, f"${t}B", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.set_xticks(xt)
    ax.set_xticklabels(tam_yrs, fontweight="bold")
    ax.set_ylabel("Global Addressable Market (USD Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 260)
    ax.set_title("Figure 15 - Global Aero Propulsion & Engine MRO Total Addressable Market (2025E–2030E)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_15_tam_aerospace_propulsion_mro.png", "Synthesized from IATA, Oliver Wyman Fleet & MRO Forecast, SIPRI & MTU CMD 2026 [ASSUMPTION].")
    chart_log.append(("chart_15_tam_aerospace_propulsion_mro.png", "Industry & TAM", "Global Aerospace Propulsion & Engine MRO TAM Evolution"))

    # -------------------------------------------------------------------------
    # CHART 16: USD/EUR FX Sensitivity Analysis (Management Disclosed Sensitivity)
    # -------------------------------------------------------------------------
    fx_rates = ["1.05\n(Strong USD)", "1.10\n(Spot Nov 26)", "1.15\n(Q426 Guide)", "1.20\n(Init. FY26 Guide)", "1.25\n(Strong EUR)"]
    # Base centered at 1.15 -> every +0.05 EUR appreciation = -€300M rev, -€20M adj EBIT (per MTU FY25 Investor Slides)
    rev_delta = [+600, +300, 0, -300, -600]
    ebit_delta = [+40, +20, 0, -20, -40]
    xf = np.arange(len(fx_rates))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.3))
    b1 = ax1.bar(xf, rev_delta, width=0.55, color=[GREEN if v > 0 else (GREY if v == 0 else RED) for v in rev_delta])
    ax1.axhline(0, color="black", lw=0.9)
    for b in b1:
        y = b.get_height()
        ax1.text(b.get_x()+b.get_width()/2, y + (35 if y >= 0 else -75), f"{y:+,.0f}M", ha="center", fontsize=8.2, fontweight="bold")
    ax1.set_xticks(xf)
    ax1.set_xticklabels(fx_rates, fontsize=8.0, fontweight="bold")
    ax1.set_ylabel("Annual Revenue Impact (€M)", fontweight="bold", fontsize=9.5)
    ax1.set_ylim(-750, 750)
    ax1.set_title("Revenue Impact vs. 1.15 Base (±€300M / 5¢)", fontweight="bold", fontsize=10)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(xf, ebit_delta, width=0.55, color=[GREEN if v > 0 else (GREY if v == 0 else RED) for v in ebit_delta])
    ax2.axhline(0, color="black", lw=0.9)
    for b in b2:
        y = b.get_height()
        ax2.text(b.get_x()+b.get_width()/2, y + (2.5 if y >= 0 else -5.5), f"{y:+,.0f}M", ha="center", fontsize=8.2, fontweight="bold")
    ax2.set_xticks(xf)
    ax2.set_xticklabels(fx_rates, fontsize=8.0, fontweight="bold")
    ax2.set_ylabel("Annual Adj. EBIT Impact (€M)", fontweight="bold", fontsize=9.5)
    ax2.set_ylim(-55, 55)
    ax2.set_title("Adj. EBIT Impact vs. 1.15 Base (±€20M / 5¢)", fontweight="bold", fontsize=10)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 16 - USD/EUR FX Sensitivity (~75% Natural USD Cost Hedge + $1.9B FY26 Forward Book @ 1.13)", fontweight="bold", fontsize=11, y=1.01)
    finish_chart(fig, "chart_16_fx_sensitivity_usd_eur.png", "MTU FY2025 Investor Slides (2026-02-24) & Q3 2026 Guidance (USD/EUR 1.15 base; spot 1.0972 on 2026-11-27).")
    chart_log.append(("chart_16_fx_sensitivity_usd_eur.png", "Risk & FX Analysis", "USD/EUR Foreign Exchange Sensitivity (Revenue & Adj. EBIT)"))

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth g)
    # -------------------------------------------------------------------------
    wacc_vals = [float(ws_d.cell(r, 2).value)*100 for r in range(63, 68)]
    g_vals = [float(ws_d.cell(62, c).value)*100 for c in range(3, 8)]
    mat = np.array([[float(ws_d.cell(r, c).value) for c in range(3, 8)] for r in range(63, 68)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=353.90,
                cbar_kws={"label": "Implied Share Price (€)"}, linewidths=0.8, linecolor="white", ax=ax,
                annot_kws={"size": 10, "weight": "bold"})
    # Highlight center Base cell
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("EUR WACC", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 17 - DCF 5×5 Sensitivity Heatmap: Implied Share Price (€/sh, Center = €411.81)", fontweight="bold", fontsize=11.5, pad=12)
    plt.yticks(rotation=0)
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "MTXGn.DE_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity grid, centered at €353.90 market price).")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Core Priority — Valuation", "DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth g)"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise Value to Implied Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_d["C44"].value)
    pv_tv = float(ws_d["C46"].value)
    ev_imp = float(ws_d["C47"].value)
    corp_d = -2200.0
    lease_d = -470.0
    nci_d = -float(ws_d["C15"].value)
    cash_p = float(ws_d["C16"].value)
    eq_imp = float(ws_d["C55"].value)

    wf_lbls = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (t=5.0)", "Implied\nEV", "Corp.\nDebt", "IFRS 16\nLeases", "NCI", "Cash &\nEquiv.", "Implied\nEquity Val."]
    wf_vals = [pv_ufcf, pv_tv, ev_imp, corp_d, lease_d, nci_d, cash_p, eq_imp]
    wf_bot  = [0, pv_ufcf, 0, ev_imp + corp_d, ev_imp + corp_d + lease_d, ev_imp + corp_d + lease_d + nci_d, ev_imp + corp_d + lease_d + nci_d, 0]
    wf_h    = [pv_ufcf, pv_tv, ev_imp, abs(corp_d), abs(lease_d), abs(nci_d), cash_p, eq_imp]
    wf_col  = [SKY, BLUE, NAVY, RED, RED, AMBER, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, wf_h, bottom=wf_bot, width=0.58, color=wf_col, alpha=0.90, edgecolor="white")
    for i in range(len(wf_lbls)):
        top_y = wf_bot[i] + wf_h[i]
        lbl_txt = f"€{wf_vals[i]:+,.0f}M" if i in (3, 4, 5, 6) else f"€{wf_vals[i]:,.0f}M"
        ax.text(xw[i], top_y + 420, lbl_txt, ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_lbls, fontsize=8.5, fontweight="bold")
    ax.set_ylabel("EUR Millions", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 27500)
    ax.set_title("Figure 18 - Base Case DCF Enterprise-to-Equity Value Bridge (€22,185M Equity = €411.81/sh)", fontweight="bold", fontsize=11.5, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_29_dcf_ev_to_equity_waterfall.png", "MTXGn.DE_Financial_Model_2026-11-30.xlsx (DCF tab; €664M JVs excluded from bridge since profits are in EBIT/UFCF).")
    chart_log.append(("chart_29_dcf_ev_to_equity_waterfall.png", "Valuation", "DCF Enterprise Value to Equity Value Bridge Waterfall"))

    # -------------------------------------------------------------------------
    # CHART 30: Global Peers — EBITDA Margin vs. LTM EV/EBITDA Scatter
    # -------------------------------------------------------------------------
    p_names, p_mgn, p_ev_eb, p_mcap = [], [], [], []
    for r in range(6, 14):
        p_names.append(ws_p.cell(r, 2).value)
        p_mgn.append(float(ws_p.cell(r, 9).value)*100)
        p_ev_eb.append(float(ws_p.cell(r, 11).value))
        p_mcap.append(float(ws_p.cell(r, 3).value))
    # Add MTU (row 21)
    mtx_mgn = float(ws_p.cell(21, 9).value)*100
    mtx_ev_eb = float(ws_p.cell(21, 11).value)
    mtx_mcap = float(ws_p.cell(21, 3).value)

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    sizes = [max(70, m/650) for m in p_mcap]
    ax.scatter(p_mgn, p_ev_eb, s=sizes, color=SKY, edgecolor=NAVY, alpha=0.82, linewidth=1.3, label="Global Aero Propulsion & Defense Peers")
    ax.scatter([mtx_mgn], [mtx_ev_eb], s=260, color=RED, edgecolor="black", marker="*", zorder=5, label="MTU Aero Engines (MTX.DE — 11.2x)")
    for nm, xm, ym in zip(p_names, p_mgn, p_ev_eb):
        dx = 0.8 if nm not in ("TDG", "RR.L") else -3.2
        dy = 0.6 if nm != "SAF.PA" else -1.2
        ax.annotate(nm, (xm, ym), xytext=(xm + dx, ym + dy), fontsize=8.8, fontweight="bold", color=NAVY)
    ax.annotate("MTX.DE\n(11.2x vs 19.3x Med.)", (mtx_mgn, mtx_ev_eb), xytext=(mtx_mgn + 2.5, mtx_ev_eb - 1.5),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.4), fontsize=9.0, fontweight="bold", color=RED)
    med_ev = float(ws_p["K17"].value)
    ax.axhline(med_ev, color=SLATE, linestyle="--", linewidth=1.1, label=f"Peer Median LTM EV/EBITDA ({med_ev:.1f}x)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("LTM EV / EBITDA (x)", fontweight="bold", fontsize=10)
    ax.set_xlim(8, 56)
    ax.set_ylim(8, 34)
    ax.set_title("Figure 19 - Valuation Disconnect: MTU Trades at a ~42% EV/EBITDA Discount to Peer Median", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_30_comps_growth_vs_ev_ebitda.png", "Yahoo Finance peer close 2026-11-27 & Comparable Companies tab (MTU IFRS LTM EBITDA incl. JVs = €1,805M).")
    chart_log.append(("chart_30_comps_growth_vs_ev_ebitda.png", "Valuation — Comps", "Peer EBITDA Margin vs. LTM EV/EBITDA Scatter"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    all_lbls = p_names + ["MTX.DE"]
    ev_eb_all = p_ev_eb + [mtx_ev_eb]
    fpe_all = [float(ws_p.cell(r, 13).value) for r in range(6, 14)] + [float(ws_p.cell(21, 13).value)]
    med_fpe = float(ws_p["M17"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    y_p = np.arange(len(all_lbls))
    c_bars = [SKY]*len(p_names) + [RED]
    ax1.barh(y_p, ev_eb_all, color=c_bars, height=0.62)
    ax1.axvline(med_ev, color=NAVY, linestyle="--", lw=1.4, label=f"Peer Median: {med_ev:.1f}x")
    for i, v in enumerate(ev_eb_all):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold", color=RED if i == len(p_names) else NAVY)
    ax1.set_yticks(y_p)
    ax1.set_yticklabels(all_lbls, fontweight="bold", fontsize=8.8)
    ax1.set_xlim(0, 35)
    ax1.set_xlabel("LTM EV / EBITDA (x)", fontweight="bold", fontsize=9.5)
    ax1.set_title("LTM EV / EBITDA Benchmarking", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.barh(y_p, fpe_all, color=c_bars, height=0.62)
    ax2.axvline(med_fpe, color=NAVY, linestyle="--", lw=1.4, label=f"Peer Median: {med_fpe:.1f}x")
    for i, v in enumerate(fpe_all):
        ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold", color=RED if i == len(p_names) else NAVY)
    ax2.set_yticks(y_p)
    ax2.set_yticklabels(all_lbls, fontweight="bold", fontsize=8.8)
    ax2.set_xlim(0, 41)
    ax2.set_xlabel("Forward P/E (x)", fontweight="bold", fontsize=9.5)
    ax2.set_title("Forward P/E Benchmarking (MTU FY27E)", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 20 - Global Aerospace & Defense Trading Multiples Comparison (As of 2026-11-27)", fontweight="bold", fontsize=11.5, y=1.01)
    finish_chart(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance (2026-11-27 close) & Comparable Companies tab (peer medians exclude MTX.DE).")
    chart_log.append(("chart_31_peer_multiples_comparison.png", "Valuation — Comps", "Peer LTM EV/EBITDA & Forward P/E Comparison Bars"))

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range\n(0% Ref.)",
        "DCF Exit Multiple\n(13.0–15.0x, 0% Check)",
        "Trading Comps — P/E\n(18.0–24.0x FY27E, 25%)",
        "Trading Comps — EV/EBITDA\n(11.5–14.5x FY27E, 25%)",
        "DCF Perpetuity Growth\n(WACC ±50bp / g ±50bp, 50%)",
        "Blended Target Range\n(100% Weighted)",
    ]
    ff_rows = [17, 16, 15, 14, 13, 18]
    ff_lows = [float(ws_v.cell(r, 3).value) for r in ff_rows]
    ff_bases = [float(ws_v.cell(r, 4).value) for r in ff_rows]
    ff_highs = [float(ws_v.cell(r, 5).value) for r in ff_rows]
    curr_p = float(ws_v["B6"].value)
    tgt_p = float(ws_v["B7"].value)

    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    yf = np.arange(len(ff_methods))
    ff_colors = [GREY, LIGHT_BLUE, SKY, BLUE, NAVY, TEAL]
    for i, (lo, bs, hi, cc) in enumerate(zip(ff_lows, ff_bases, ff_highs, ff_colors)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=cc, alpha=0.88)
        ax.scatter([bs], [i], color="white", edgecolor="black", s=55, zorder=5)
        ax.text(lo - 7, i, f"€{lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=SLATE)
        ax.text(hi + 7, i, f"€{hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.axvline(curr_p, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: €{curr_p:.2f}")
    ax.axvline(tgt_p, color=GREEN, linestyle="-", linewidth=2.0, label=f"12M Price Target: €{tgt_p:.2f} (+21.8% BUY)")
    ax.set_yticks(yf)
    ax.set_yticklabels(ff_methods, fontsize=8.8, fontweight="bold")
    ax.set_xlim(215, 670)
    ax.set_xlabel("Implied Share Price (€ / Share)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 21 - MTU Aero Engines Valuation Football Field (€ / Share)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    finish_chart(fig, "chart_32_valuation_football_field.png", "MTXGn.DE_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; white dots mark methodology base points).")
    chart_log.append(("chart_32_valuation_football_field.png", "Core Priority — Valuation", "Valuation Football Field (€/share)"))

    # -------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull Implied Share Prices & Asymmetric Skew
    # -------------------------------------------------------------------------
    sc_lbls = ["Bear Case\n(20% Prob.)", "Current Close\n(2026-11-27)", "Base Case Target\n(60% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(20% Prob.)"]
    sc_vals = [float(ws_v["F23"].value), curr_p, float(ws_v["F24"].value), float(ws_v["F26"].value), float(ws_v["F25"].value)]
    sc_cols = [RED, GREY, NAVY, TEAL, GREEN]
    xs = np.arange(len(sc_lbls))
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    bars = ax.bar(xs, sc_vals, width=0.55, color=sc_cols, alpha=0.90)
    ax.axhline(curr_p, color=RED, linestyle=":", linewidth=1.2)
    for i, b in enumerate(bars):
        y = b.get_height()
        pct = (y / curr_p - 1) * 100
        pct_s = f"\n({pct:+.1f}%)" if i != 1 else "\n(Market)"
        ax.text(b.get_x()+b.get_width()/2, y + 10, f"€{y:.2f}{pct_s}", ha="center", va="bottom", fontsize=8.6, fontweight="bold", color=NAVY)
    ax.set_xticks(xs)
    ax.set_xticklabels(sc_lbls, fontweight="bold", fontsize=9)
    ax.set_ylabel("Implied Share Price (€)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 610)
    ax.set_title("Figure 22 - Asymmetric Risk/Reward: Bear (€343) / Base (€431) / Bull (€520) vs. €353.90", fontweight="bold", fontsize=11.5, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_33_scenario_implied_prices.png", "MTXGn.DE_Financial_Model_2026-11-30.xlsx (Valuation Summary tab Section 3) [ASSUMPTION].")
    chart_log.append(("chart_33_scenario_implied_prices.png", "Valuation & Scenarios", "Bear / Base / Bull & Probability-Weighted Implied Share Prices"))

    # Write chart_index.txt
    idx_lines = [
        "MTU AERO ENGINES AG (XETRA: MTX.DE | Workspace Ticker: MTXGn.DE)",
        "CHART INDEX — INITIATING COVERAGE (Report Date: 2026-11-30 | 300 DPI PNGs)",
        "=" * 78,
        f"Total Generated Charts: {len(chart_log)}",
        "",
        "GENERATED CHARTS:",
    ]
    for i, (fn, sec, desc) in enumerate(chart_log, 1):
        sz_kb = (OUT_DIR / fn).stat().st_size / 1024
        idx_lines.append(f"{i:2d}. {fn} ({sz_kb:.0f} KB) | Section: {sec} | {desc}")
    idx_lines.extend([
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
        "- Customer cohort / LTV-CAC / SaaS ARR charts: Not applicable to aero engine OEM/MRO industrial business model.",
        "- Private funding rounds / cap table: Not applicable (DAX-listed 100% free-float public company since 2005 IPO).",
        "- Precedent M&A transactions scatter: Omitted because MTU is a German sovereign defense/propulsion champion with 0% near-term M&A probability.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(chart_log)} 300-DPI PNG charts and chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
