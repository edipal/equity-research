#!/usr/bin/env python3
"""
Task 4 — SAP SE Institutional Chart Generation (20 Publication-Grade 300 DPI PNGs)
Reads verified cached values directly from SAP_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified market CSVs under research/companies/SAP/data/.
Saves all charts + chart_index.txt into research/companies/SAP/reports/charts/.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/SAP/data"
MODEL_PATH = REPO_ROOT / "research/companies/SAP/models/SAP_Financial_Model_2026-11-28.xlsx"
OUT_DIR = REPO_ROOT / "research/companies/SAP/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LBLUE = "#5B9BD5"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
rm = wb["Revenue Model"]
is_s = wb["Income Statement"]
cf = wb["Cash Flow Statement"]
bs = wb["Balance Sheet"]
wacc_s = wb["WACC"]
dcf = wb["DCF"]
cc = wb["Comparable Companies"]
vs = wb["Valuation Summary"]

COLS = ["C", "D", "E", "F", "G", "H", "I", "J", "K"]
PERIODS = [rm[f"{c}6"].value for c in COLS]
# Annual columns only (skip LTM col F when plotting continuous annual series FY23A-FY30E)
ANN_COLS = ["C", "D", "E", "G", "H", "I", "J", "K"]
ANN_LABELS = [rm[f"{c}6"].value for c in ANN_COLS]
FX = float(dcf["C7"].value)

def get_row(ws, row, cols=ANN_COLS):
    return [float(ws[f"{c}{row}"].value) for c in cols]

def finish_fig(fig, filename, source_text):
    fig.text(0.01, 0.008, f"Source: {source_text}", fontsize=7.8, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify readable PNG
    with Image.open(out) as im:
        w, h = im.size
    return out, w, h

catalog = []

# ---------------------------------------------------------------------------
# Chart 01: Stock Price Performance (24M SAP.DE vs DAX & S&P 500, Rebased = 100)
# ---------------------------------------------------------------------------
def make_chart_01():
    sap_de = pd.read_csv(DATA_DIR / "hist_SAP.DE.csv", index_col=0)
    dax = pd.read_csv(DATA_DIR / "hist_GDAXI.csv", index_col=0)
    spx = pd.read_csv(DATA_DIR / "hist_GSPC.csv", index_col=0)
    for df in (sap_de, dax, spx):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None).normalize()
    merged = pd.DataFrame({
        "SAP_DE": sap_de["Close"],
        "DAX": dax["Close"],
        "SPX": spx["Close"],
    }).dropna()
    merged = merged[merged.index >= merged.index[-1] - pd.Timedelta(days=730)]
    reb = merged / merged.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.4), gridspec_kw={"height_ratios": [2.2, 1.0]}, sharex=True)
    ax1.plot(merged.index, merged["SAP_DE"], color=NAVY, lw=2.2, label=f"SAP.DE (Last: €{merged['SAP_DE'].iloc[-1]:.2f})")
    ax1.axhline(float(vs["C7"].value), color=GREEN, ls="--", lw=1.4, label=f"12M Target: €{float(vs['C7'].value):.2f} (+14.5%)")
    ax1.fill_between(merged.index, merged["SAP_DE"].min() * 0.95, merged["SAP_DE"], color=LBLUE, alpha=0.14)
    ax1.set_ylabel("SAP.DE Price (€)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 1 - SAP SE (XETRA: SAP.DE) 24-Month Price & Relative Performance vs. DAX / S&P 500", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(reb.index, reb["SAP_DE"], color=NAVY, lw=1.8, label=f"SAP.DE ({reb['SAP_DE'].iloc[-1]-100:+.1f}%)")
    ax2.plot(reb.index, reb["DAX"], color=ORANGE, lw=1.4, label=f"DAX 40 ({reb['DAX'].iloc[-1]-100:+.1f}%)")
    ax2.plot(reb.index, reb["SPX"], color=GREY, lw=1.3, ls="--", label=f"S&P 500 ({reb['SPX'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#999999", lw=0.8, ls=":")
    ax2.set_ylabel("Rebased (100)", fontweight="bold", fontsize=9.5)
    ax2.legend(loc="upper left", ncol=3, frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    out, w, h = finish_fig(fig, "chart_01_stock_price_performance.png",
                           "Yahoo Finance (SAP.DE, ^GDAXI, ^GSPC) as of Nov 27, 2026; internal draft target price.")
    catalog.append(("chart_01_stock_price_performance.png", "Page 1 — Stock Price Performance vs. DAX & S&P 500", "Yahoo Finance (Nov 27, 2026)", w, h))

# ---------------------------------------------------------------------------
# Chart 02: Total Revenue & YoY Growth Trajectory (FY23A–FY30E)
# ---------------------------------------------------------------------------
def make_chart_02():
    rev = [v / 1000.0 for v in get_row(is_s, 13)]
    yoy = [None] + [(rev[i] / rev[i-1] - 1) * 100 for i in range(1, len(rev))]
    x = np.arange(len(ANN_LABELS))
    colors = [NAVY if i < 3 else BLUE for i in range(len(x))]

    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    bars = ax1.bar(x, rev, width=0.58, color=colors, alpha=0.9, label="Total Revenue (€B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.8, f"€{rev[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax1.text(2.6, max(rev) * 1.05, "Projected (Base Case [ASSUMPTION]) →", fontsize=8.5, color="#595959")
    ax1.set_ylim(0, max(rev) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax1.set_ylabel("Total Revenue (€ Billions)", fontweight="bold", fontsize=10)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=ORANGE, marker="o", lw=2.2, markersize=6, label="YoY Growth (%)")
    for i in range(1, len(x)):
        ax2.text(x[i], yoy[i] + 0.5, f"{yoy[i]:.1f}%", ha="center", va="bottom", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 18)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.set_title("Figure 2 - SAP SE Total Revenue (€B) & YoY Growth Trajectory (FY23A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    out, w, h = finish_fig(fig, "chart_02_revenue_and_growth.png",
                           "SAP FY2025 Form 20-F (filed Feb 26, 2026), Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")
    catalog.append(("chart_02_revenue_and_growth.png", "Financial Analysis — Total Revenue & YoY Growth", "SAP Form 20-F & Draft Model", w, h))

# ---------------------------------------------------------------------------
# Chart 03 (CORE PRIORITY): Revenue by Product/Segment Stacked Area
# ---------------------------------------------------------------------------
def make_chart_03():
    series = {
        "Cloud ERP Suite": [v/1000 for v in get_row(rm, 7)],
        "Extension Suite": [v/1000 for v in get_row(rm, 8)],
        "IaaS (Wind-down)": [v/1000 for v in get_row(rm, 9)],
        "Software Support": [v/1000 for v in get_row(rm, 12)],
        "Software Licenses": [v/1000 for v in get_row(rm, 11)],
        "Services": [v/1000 for v in get_row(rm, 15)],
    }
    x = np.arange(len(ANN_LABELS))
    palette = [NAVY, BLUE, "#8FAADC", GREEN, ORANGE, GREY]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, *series.values(), labels=list(series.keys()), colors=palette, alpha=0.88)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.2)
    ax.text(2.6, 58, "Projected [ASSUMPTION] →", fontsize=9, color="#333333", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax.set_ylabel("Revenue (€ Billions)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 3 - SAP SE Revenue Mix by Product Line (FY23A–FY30E, Stacked Area)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_03_revenue_by_product_stacked_area.png",
                           "SAP FY2024–FY2025 Form 20-F Note A.1, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")
    catalog.append(("chart_03_revenue_by_product_stacked_area.png", "CORE — Revenue by Product/Segment (Stacked Area)", "Revenue Model Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 04 (CORE PRIORITY): Revenue by Geography Stacked Bar
# ---------------------------------------------------------------------------
def make_chart_04():
    emea = [v/1000 for v in get_row(rm, 35)]
    amer = [v/1000 for v in get_row(rm, 38)]
    apj = [v/1000 for v in get_row(rm, 41)]
    x = np.arange(len(ANN_LABELS))
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    w_bar = 0.58
    ax.bar(x, emea, w_bar, label="EMEA (incl. Germany ~16%)", color=NAVY)
    ax.bar(x, amer, w_bar, bottom=emea, label="Americas (incl. US ~31%)", color=BLUE)
    b2 = [e + a for e, a in zip(emea, amer)]
    ax.bar(x, apj, w_bar, bottom=b2, label="APJ (incl. Japan ~4%)", color=GREEN)
    totals = [e + a + p for e, a, p in zip(emea, amer, apj)]
    for i, t in enumerate(totals):
        ax.text(x[i], t + 0.9, f"€{t:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax.set_ylim(0, max(totals) * 1.15)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax.set_ylabel("Revenue (€ Billions)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 4 - SAP SE Revenue by Geographic Region (FY23A–FY30E, Stacked Bar)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png",
                           "SAP FY2025 Form 20-F Note A.1, Q3 2026 Form 6-K Table I, internal draft model [ASSUMPTION].")
    catalog.append(("chart_04_revenue_by_geography_stacked_bar.png", "CORE — Revenue by Geography (Stacked Bar)", "Revenue Model Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 05: Quarterly Current Cloud Backlog (CCB) Progression (Q4 23 – Q3 26)
# ---------------------------------------------------------------------------
def make_chart_05():
    q_labels = ["Q4 23", "Q1 24", "Q2 24", "Q3 24", "Q4 24", "Q1 25", "Q2 25", "Q3 25", "Q4 25", "Q1 26", "Q2 26", "Q3 26"]
    ccb = [13.75, 14.18, 14.81, 15.38, 18.08, 18.20, 18.05, 18.84, 21.05, 21.93, 22.93, 24.14]
    cc_gr = [27, 28, 28, 29, 29, 29, 28, 27, 25, 25, 26, 26]
    x = np.arange(len(q_labels))

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    bars = ax1.bar(x, ccb, width=0.62, color=[NAVY if i < 9 else GREEN for i in range(len(x))], alpha=0.88, label="Current Cloud Backlog (€B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.35, f"€{ccb[i]:.1f}", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, 29)
    ax1.set_xticks(x)
    ax1.set_xticklabels(q_labels, fontsize=8.8)
    ax1.set_ylabel("Current Cloud Backlog (€ Billions)", fontweight="bold", fontsize=10)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, cc_gr, color=ORANGE, marker="s", lw=2.2, markersize=5.5, label="Constant-Currency YoY Growth (%)")
    for i, g in enumerate(cc_gr):
        ax2.text(x[i], g + 0.6, f"{g}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(15, 34)
    ax2.set_ylabel("Constant Currency YoY Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.set_title("Figure 5 - Current Cloud Backlog (CCB) Quarterly Momentum (Q4 2023 – Q3 2026)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    out, w, h = finish_fig(fig, "chart_05_ccb_quarterly_trajectory.png",
                           "SAP Q4 2025 & Q1–Q3 2026 Quarterly Statements (SEC Form 6-K filings).")
    catalog.append(("chart_05_ccb_quarterly_trajectory.png", "Company 101 / KPIs — Quarterly Current Cloud Backlog", "SEC Form 6-K Filings", w, h))

# ---------------------------------------------------------------------------
# Chart 06: Cloud Mix % & Share of More Predictable Revenue
# ---------------------------------------------------------------------------
def make_chart_06():
    cloud_mix = [v * 100 for v in get_row(rm, 18)]
    pred_share = [v * 100 for v in get_row(rm, 19)]
    x = np.arange(len(ANN_LABELS))
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, pred_share, color=NAVY, marker="o", lw=2.4, label="Share of More Predictable Revenue (Cloud + Support %)")
    ax.plot(x, cloud_mix, color=GREEN, marker="s", lw=2.4, label="Cloud Revenue % of Total Revenue")
    for i in range(len(x)):
        ax.text(x[i], pred_share[i] + 1.5, f"{pred_share[i]:.1f}%", ha="center", fontsize=8.5, color=NAVY, fontweight="bold")
        ax.text(x[i], cloud_mix[i] - 4.0, f"{cloud_mix[i]:.1f}%", ha="center", fontsize=8.5, color=GREEN, fontweight="bold")
    ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax.set_ylim(30, 102)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Share of Total Revenue (%)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 6 - Structural Mix Shift: Cloud Revenue & More Predictable Revenue Share", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_06_predictable_revenue_cloud_mix.png",
                           "SAP FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")
    catalog.append(("chart_06_predictable_revenue_cloud_mix.png", "Financial Analysis — Cloud & Predictable Revenue Mix", "Revenue Model Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 07: Consolidated Gross Margin vs. Cloud Gross Margin
# ---------------------------------------------------------------------------
def make_chart_07():
    gm = [v * 100 for v in get_row(is_s, 22)]
    cgm = [v * 100 for v in get_row(is_s, 23)]
    x = np.arange(len(ANN_LABELS))
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.4, label="Consolidated IFRS Gross Margin (%)")
    ax.plot(x, cgm, color=BLUE, marker="s", lw=2.4, ls="--", label="Cloud IFRS Gross Margin (%)")
    for i in range(len(x)):
        ax.text(x[i], gm[i] - 1.1, f"{gm[i]:.1f}%", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
        ax.text(x[i], cgm[i] + 0.6, f"{cgm[i]:.1f}%", ha="center", fontsize=8.3, color=BLUE, fontweight="bold")
    ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax.set_ylim(68, 81)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Gross Margin (%)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 7 - Consolidated vs. Cloud IFRS Gross Margin Progression (FY23A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_07_gross_margin_evolution.png",
                           "SAP FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")
    catalog.append(("chart_07_gross_margin_evolution.png", "Financial Analysis — Gross & Cloud Gross Margin", "Income Statement Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 08: Operating Expense Ratios (% of Revenue) — Operating Leverage
# ---------------------------------------------------------------------------
def make_chart_08():
    rev = get_row(is_s, 13)
    rd = [a/b*100 for a, b in zip(get_row(is_s, 25), rev)]
    sm = [a/b*100 for a, b in zip(get_row(is_s, 26), rev)]
    ga = [a/b*100 for a, b in zip(get_row(is_s, 27), rev)]
    x = np.arange(len(ANN_LABELS))
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, sm, color=NAVY, marker="o", lw=2.2, label="Sales & Marketing (% of Rev)")
    ax.plot(x, rd, color=BLUE, marker="s", lw=2.2, label="Research & Development (% of Rev)")
    ax.plot(x, ga, color=GREEN, marker="^", lw=2.2, label="General & Administration (% of Rev)")
    for i in (0, 2, 3, 7):
        ax.text(x[i], sm[i] + 0.8, f"{sm[i]:.1f}%", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
        ax.text(x[i], rd[i] - 1.6, f"{rd[i]:.1f}%", ha="center", fontsize=8.3, color=BLUE, fontweight="bold")
        ax.text(x[i], ga[i] + 0.7, f"{ga[i]:.1f}%", ha="center", fontsize=8.3, color=GREEN, fontweight="bold")
    ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax.set_ylim(0, 33)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("% of Total Revenue", fontweight="bold", fontsize=10)
    ax.set_title("Figure 8 - Operating Leverage: R&D, S&M, and G&A as % of Revenue (FY23A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_08_operating_expense_leverage.png",
                           "SAP FY2025 Form 20-F (inclusive of D&A and SBC), internal draft model [ASSUMPTION].")
    catalog.append(("chart_08_operating_expense_leverage.png", "Financial Analysis — OpEx Operating Leverage", "Income Statement Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 09: IFRS EBIT, Non-IFRS EBIT & IFRS EBITDA Margins
# ---------------------------------------------------------------------------
def make_chart_09():
    ebit_m = [v * 100 for v in get_row(is_s, 31)]
    nonifrs_m = [v * 100 for v in get_row(is_s, 39)]
    ebitda_m = [v * 100 for v in get_row(is_s, 36)]
    x = np.arange(len(ANN_LABELS))
    w_bar = 0.26
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x - w_bar, ebit_m, w_bar, label="IFRS EBIT Margin (%)", color=NAVY)
    ax.bar(x, nonifrs_m, w_bar, label="Non-IFRS EBIT Margin (SBC Incl.)", color=BLUE)
    ax.bar(x + w_bar, ebitda_m, w_bar, label="IFRS EBITDA Margin (%)", color=GREEN)
    for i in range(len(x)):
        ax.text(x[i] - w_bar, ebit_m[i] + 0.6, f"{ebit_m[i]:.1f}", ha="center", fontsize=7.3, color=NAVY, fontweight="bold")
        ax.text(x[i] + w_bar, ebitda_m[i] + 0.6, f"{ebitda_m[i]:.1f}", ha="center", fontsize=7.3, color=GREEN, fontweight="bold")
    ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax.annotate("FY24 €3.14B\nRestructuring", xy=(1 - w_bar, 14.0), xytext=(0.4, 29),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.1), fontsize=8.2, color=RED, fontweight="bold")
    ax.set_ylim(0, 46)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 9 - Profitability Inflection: IFRS EBIT, Non-IFRS EBIT & EBITDA Margins", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_09_ebit_ebitda_margin_inflection.png",
                           "SAP FY2025 Form 20-F (Non-IFRS includes SBC from 2024), internal draft model [ASSUMPTION].")
    catalog.append(("chart_09_ebit_ebitda_margin_inflection.png", "Financial Analysis — EBIT & EBITDA Margin Expansion", "Income Statement Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 10: SAP Free Cash Flow (€B), FCF Margin & Capital Returns
# ---------------------------------------------------------------------------
def make_chart_10():
    fcf = [v/1000 for v in get_row(cf, 39)]
    fcf_m = [v*100 for v in get_row(cf, 40)]
    cap_ret = [(-d - b)/1000 for d, b in zip(get_row(cf, 25), get_row(cf, 27))]
    x = np.arange(len(ANN_LABELS))

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    w_bar = 0.36
    b1 = ax1.bar(x - w_bar/2, fcf, w_bar, color=NAVY, label="SAP Free Cash Flow (€B)")
    b2 = ax1.bar(x + w_bar/2, cap_ret, w_bar, color=LBLUE, label="Dividends + Share Buybacks (€B)")
    for i, b in enumerate(b1):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.35, f"€{fcf[i]:.1f}", ha="center", fontsize=8, color=NAVY, fontweight="bold")
    ax1.axvline(2.5, color="#595959", ls="--", lw=1.1)
    ax1.set_ylim(0, max(fcf) * 1.25)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS)
    ax1.set_ylabel("EUR Billions", fontweight="bold", fontsize=10)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", lw=2.2, label="FCF Margin (%)")
    for i, m in enumerate(fcf_m):
        ax2.text(x[i], m + 0.9, f"{m:.1f}%", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(5, 36)
    ax2.set_ylabel("FCF Margin (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.set_title("Figure 10 - Free Cash Flow Trajectory, FCF Margin & Shareholder Returns (FY23A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    out, w, h = finish_fig(fig, "chart_10_fcf_and_conversion.png",
                           "SAP FY2025 Form 20-F, Q3 2026 Form 6-K (€10B 2026-27 buyback), internal draft model [ASSUMPTION].")
    catalog.append(("chart_10_fcf_and_conversion.png", "Financial Analysis — Free Cash Flow & Shareholder Returns", "Cash Flow Statement Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 11: Balance Sheet Fortress — Cash/Investments vs. Financial Liabilities
# ---------------------------------------------------------------------------
def make_chart_11():
    hist_cols = ["C", "D", "E", "F"]
    labels = ["FY2023A", "FY2024A", "FY2025A", "Q3 2026A"]
    cash_st = [(float(bs[f"{c}7"].value) + float(bs[f"{c}8"].value))/1000 for c in hist_cols]
    lt_fin = [float(bs[f"{c}16"].value)/1000 for c in hist_cols]
    fin_liab = [(float(bs[f"{c}23"].value) + float(bs[f"{c}28"].value))/1000 for c in hist_cols]
    x = np.arange(len(labels))
    w_bar = 0.25

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.bar(x - w_bar, cash_st, w_bar, label="Cash & Short-Term Investments (€B)", color=NAVY)
    ax.bar(x, lt_fin, w_bar, label="Non-Current Financial Assets / Sapphire VC (€B)", color=GREEN)
    ax.bar(x + w_bar, fin_liab, w_bar, label="Total Financial Liabilities incl. Leases (€B)", color=ORANGE)
    for i in range(len(x)):
        ax.text(x[i] - w_bar, cash_st[i] + 0.25, f"€{cash_st[i]:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(x[i], lt_fin[i] + 0.25, f"€{lt_fin[i]:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=GREEN)
        ax.text(x[i] + w_bar, fin_liab[i] + 0.25, f"€{fin_liab[i]:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=ORANGE)
    ax.set_ylim(0, 14.5)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=10)
    ax.set_ylabel("EUR Billions", fontweight="bold", fontsize=10)
    ax.set_title("Figure 11 - Balance Sheet Liquidity, Venture Equity Portfolio & Total Financial Liabilities", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_11_balance_sheet_liquidity_leverage.png",
                           "SAP FY2024–FY2025 Form 20-F & Q3 2026 Form 6-K Consolidated Balance Sheets.")
    catalog.append(("chart_11_balance_sheet_liquidity_leverage.png", "Financial Analysis — Balance Sheet Liquidity & Debt", "Balance Sheet Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 12: Bear / Base / Bull Revenue & Margin Trajectories (FY25A–FY30E)
# ---------------------------------------------------------------------------
def make_chart_12():
    yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    # Base directly from workbook; Bear & Bull verified from Case 1 & Case 3 runs
    base_rev = [float(is_s[f"{c}13"].value)/1000 for c in ["E","G","H","I","J","K"]]
    bear_rev = [36.80, 39.60, 41.95, 44.10, 46.12, 48.11]
    bull_rev = [36.80, 41.05, 46.65, 52.85, 59.45, 66.45]
    x = np.arange(len(yrs))

    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.plot(x, bull_rev, color=GREEN, marker="^", lw=2.3, label=f"Bull Case (5Y CAGR 12.6%, FY30E €{bull_rev[-1]:.1f}B)")
    ax.plot(x, base_rev, color=NAVY, marker="o", lw=2.6, label=f"Base Case (5Y CAGR 10.1%, FY30E €{base_rev[-1]:.1f}B)")
    ax.plot(x, bear_rev, color=RED, marker="v", lw=2.2, ls="--", label=f"Bear Case (5Y CAGR 5.5%, FY30E €{bear_rev[-1]:.1f}B)")
    ax.fill_between(x, bear_rev, bull_rev, color=LBLUE, alpha=0.14)
    for arr, col, dy in [(bull_rev, GREEN, 1.3), (base_rev, NAVY, -2.5), (bear_rev, RED, -2.5)]:
        ax.text(x[-1], arr[-1] + dy, f"€{arr[-1]:.1f}B", ha="center", fontsize=9, fontweight="bold", color=col)
    ax.set_ylim(30, 74)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs)
    ax.set_ylabel("Total Revenue (€ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 12 - Bear / Base / Bull Revenue Trajectories (FY25A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_12_bear_base_bull_scenarios.png",
                           "SAP FY2025 Form 20-F & internal draft scenario model (Scenarios tab [ASSUMPTION]).")
    catalog.append(("chart_12_bear_base_bull_scenarios.png", "Scenario Analysis — Bear/Base/Bull Revenue", "Scenarios Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 13: TAM / SAM Market Opportunity Evolution (2026E–2030E [ASSUMPTION])
# ---------------------------------------------------------------------------
def make_chart_13():
    yrs = ["2026E", "2027E", "2028E", "2029E", "2030E"]
    core_erp = [130, 148, 169, 192, 217]
    lob_saas = [245, 270, 297, 326, 358]
    data_paas = [120, 138, 159, 182, 208]
    biz_ai = [55, 78, 108, 145, 185]
    x = np.arange(len(yrs))
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.bar(x, core_erp, 0.55, label="Enterprise ERP Software ($B)", color=NAVY)
    ax.bar(x, lob_saas, 0.55, bottom=core_erp, label="LoB Applications: SCM, HCM, Spend, CX ($B)", color=BLUE)
    b2 = [a+b for a,b in zip(core_erp, lob_saas)]
    ax.bar(x, data_paas, 0.55, bottom=b2, label="Enterprise Data Fabric & PaaS ($B)", color=LBLUE)
    b3 = [a+b for a,b in zip(b2, data_paas)]
    ax.bar(x, biz_ai, 0.55, bottom=b3, label="Enterprise Business AI & Agentic Software ($B)", color=GREEN)
    tots = [a+b for a,b in zip(b3, biz_ai)]
    for i, t in enumerate(tots):
        ax.text(x[i], t + 14, f"${t}B", ha="center", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 1120)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs)
    ax.set_ylabel("Global Addressable Market ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 13 - Global Enterprise Application, Data & Business AI TAM (2026E–2030E [ASSUMPTION])", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_13_tam_sam_opportunity.png",
                           "Internal draft TAM estimates [ASSUMPTION] synthesized from Gartner/IDC benchmarks & SAP IR disclosures.")
    catalog.append(("chart_13_tam_sam_opportunity.png", "Company 101 / Market Opportunity — TAM Evolution", "Task 1 Research [ASSUMPTION]", w, h))

# ---------------------------------------------------------------------------
# Chart 14: Peer Operating Benchmarks (Growth, EBITDA Margin, FCF Margin)
# ---------------------------------------------------------------------------
def make_chart_14():
    names, gr, ebitdam, fcfm = [], [], [], []
    for r in list(range(7, 14)) + [21]:
        nm = str(cc[f"B{r}"].value).split("(")[0].strip()
        if "SAP" in nm:
            nm = "SAP SE"
        names.append(nm)
        gr.append(float(cc[f"D{r}"].value) * 100)
        ebitdam.append(float(cc[f"H{r}"].value) * 100)
        fcfm.append(max(float(cc[f"J{r}"].value) * 100, -20))  # Cap visual bar at -20% for ORCL (-63.9%) with annotation
    x = np.arange(len(names))
    w_bar = 0.26
    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    ax.bar(x - w_bar, gr, w_bar, label="YoY Revenue Growth (%)", color=NAVY)
    ax.bar(x, ebitdam, w_bar, label="LTM EBITDA Margin (%)", color=BLUE)
    ax.bar(x + w_bar, fcfm, w_bar, label="LTM FCF Margin (%)*", color=GREEN)
    ax.axhline(0, color="#333333", lw=0.8)
    ax.annotate("ORCL FCF: -63.9%\n(AI Data Center CapEx)", xy=(0 + w_bar, -19.5), xytext=(0.45, -16),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.0), fontsize=7.8, color=RED, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(names, fontsize=9, fontweight="bold")
    ax.set_ylabel("Percentage (%)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 14 - Enterprise Software Operating Benchmarks: Growth, EBITDA & FCF Margin", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_14_peer_operating_benchmarks.png",
                           "Yahoo Finance peer LTM financials (Nov 27, 2026) & SAP Q3 2026 Form 6-K (*ORCL bar capped at -20%).")
    catalog.append(("chart_14_peer_operating_benchmarks.png", "Competitive / Comps — Peer Operating Benchmarks", "Comparable Companies Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (Float Format!)
# ---------------------------------------------------------------------------
def make_chart_28():
    waccs = [float(dcf[f"B{r}"].value) * 100 for r in range(65, 70)]
    gs = [float(dcf.cell(64, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(dcf.cell(r, c).value) for c in range(3, 8)] for r in range(65, 70)], dtype=float)
    df = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in waccs], columns=[f"{g:.2f}%" for g in gs])

    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(
        df, annot=True, fmt=".2f", cmap="RdYlGn", center=float(dcf["C6"].value),
        cbar_kws={"label": "Implied SAP.DE Share Price (€)"},
        linewidths=0.8, linecolor="white", annot_kws={"size": 10, "weight": "bold"}, ax=ax
    )
    # Highlight Base Center cell
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#000000", lw=2.5))
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 28 - DCF 5x5 Sensitivity Heatmap: Implied SAP.DE Share Price (€/sh)", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    out, w, h = finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png",
                           "SAP_Financial_Model_2026-11-28.xlsx (DCF tab live SUMPRODUCT sensitivity; Current €195.64, Base €228.98).")
    catalog.append(("chart_28_dcf_sensitivity_heatmap.png", "CORE — DCF 5x5 Sensitivity Heatmap (WACC x g)", "DCF Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 29: DCF Enterprise-to-Equity Value Bridge Waterfall (€B)
# ---------------------------------------------------------------------------
def make_chart_29():
    pv_ufcf = float(dcf["C41"].value) / 1000
    pv_tv = float(dcf["C43"].value) / 1000
    ev = float(dcf["C44"].value) / 1000
    cash = float(dcf["C16"].value) / 1000
    eq_inv = float(dcf["C17"].value) / 1000
    debt_nci = -(float(dcf["C13"].value) + float(dcf["C15"].value)) / 1000
    eq_val = float(dcf["C47"].value) / 1000

    labels = ["PV of 5Y\nUFCF", "PV of\nTerminal Val.", "Implied\nEV", "+ Cash &\nST Inv.", "+ Equity\nInv. (VC)", "- Gross Debt\n& NCI", "Implied\nEquity Val."]
    vals = [pv_ufcf, pv_tv, ev, cash, eq_inv, debt_nci, eq_val]
    bottoms = [0, pv_ufcf, 0, ev, ev + cash, ev + cash + eq_inv + debt_nci, 0]
    heights = [pv_ufcf, pv_tv, ev, cash, eq_inv, abs(debt_nci), eq_val]
    colors = [BLUE, LBLUE, NAVY, GREEN, GREEN, RED, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(labels))
    bars = ax.bar(x, heights, bottom=bottoms, width=0.55, color=colors, alpha=0.9)
    for i, (h_v, bot, v) in enumerate(zip(heights, bottoms, vals)):
        y_pos = bot + h_v + 4.5
        sign = "+" if i in (3, 4) else ("-" if i == 5 else "")
        ax.text(x[i], y_pos, f"{sign}€{abs(v):.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold",
                color=RED if i == 5 else NAVY)
    ax.set_ylim(0, 305)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9)
    ax.set_ylabel("EUR Billions", fontweight="bold", fontsize=10)
    ax.set_title("Figure 29 - DCF Perpetuity Valuation Bridge: Enterprise Value to Equity Value (€B)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_29_dcf_value_bridge_waterfall.png",
                           "SAP_Financial_Model_2026-11-28.xlsx (DCF tab: Base Case €263.9B Equity / 1,152.3M shares = €228.98/sh).")
    catalog.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation — DCF Enterprise-to-Equity Waterfall", "DCF Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 30: Comps Scatter — YoY Growth vs. NTM EV/EBITDA
# ---------------------------------------------------------------------------
def make_chart_30():
    pts = []
    for r_op, r_v in list(zip(range(7, 14), range(25, 32))) + [(21, 39)]:
        nm = str(cc[f"B{r_op}"].value)
        tkr = "SAP" if "SAP" in nm else nm.split("(")[1].replace(")", "")
        gr = float(cc[f"D{r_op}"].value) * 100
        mult = float(cc[f"I{r_v}"].value)
        ebitdam = float(cc[f"H{r_op}"].value) * 100
        pts.append((tkr, gr, mult, ebitdam))

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for tkr, gr, mult, em in pts:
        is_sap = (tkr == "SAP")
        ax.scatter(gr, mult, s=260 if is_sap else 140, color=RED if is_sap else NAVY,
                   edgecolors="black", linewidth=1.2 if is_sap else 0.7, zorder=5 if is_sap else 3)
        dx = 0.5 if tkr != "ORCL" else -2.2
        dy = 0.7 if tkr not in ("ADBE", "INTU") else -1.5
        ax.text(gr + dx, mult + dy, f"{tkr} ({mult:.1f}x)", fontsize=9, fontweight="bold" if is_sap else "normal",
                color=RED if is_sap else "#222222")
    med_m = float(cc["I35"].value)
    ax.axhline(med_m, color=GREY, ls="--", lw=1.2, label=f"Peer Median NTM EV/EBITDA ({med_m:.1f}x)")
    ax.set_xlabel("YoY Revenue Growth (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("NTM EV / EBITDA (x)", fontweight="bold", fontsize=10)
    ax.set_ylim(5, 31)
    ax.set_xlim(7, 33)
    ax.set_title("Figure 30 - Relative Valuation Positioning: NTM EV/EBITDA vs. Revenue Growth", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_30_comps_growth_vs_multiple.png",
                           "Yahoo Finance peer data (Nov 27, 2026) & SAP_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).")
    catalog.append(("chart_30_comps_growth_vs_multiple.png", "Valuation — Peer Growth vs. NTM EV/EBITDA Scatter", "Comparable Companies Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 31: Peer Multiples Bar Comparison (NTM EV/EBITDA & NTM EV/Rev)
# ---------------------------------------------------------------------------
def make_chart_31():
    rows_v = list(range(25, 32)) + [39]
    tkrs, ev_ebitda, ev_rev = [], [], []
    for r in rows_v:
        nm = str(cc[f"B{r}"].value)
        tkrs.append("SAP" if "SAP" in nm else nm.split("(")[1].replace(")", ""))
        ev_ebitda.append(float(cc[f"I{r}"].value))
        ev_rev.append(float(cc[f"G{r}"].value))
    med_e = float(cc["I35"].value)
    med_r = float(cc["G35"].value)
    x = np.arange(len(tkrs))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    c1 = [RED if t == "SAP" else NAVY for t in tkrs]
    ax1.bar(x, ev_ebitda, color=c1, width=0.58)
    ax1.axhline(med_e, color=ORANGE, ls="--", lw=1.5, label=f"Peer Median: {med_e:.1f}x")
    for i, v in enumerate(ev_ebitda):
        ax1.text(x[i], v + 0.5, f"{v:.1f}x", ha="center", fontsize=8.3, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(tkrs, fontsize=9, fontweight="bold")
    ax1.set_ylabel("Multiple (x)", fontweight="bold")
    ax1.set_title("NTM EV / EBITDA (x)", fontweight="bold", fontsize=11)
    ax1.set_ylim(0, 31)
    ax1.legend(loc="upper right", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    c2 = [RED if t == "SAP" else BLUE for t in tkrs]
    ax2.bar(x, ev_rev, color=c2, width=0.58)
    ax2.axhline(med_r, color=ORANGE, ls="--", lw=1.5, label=f"Peer Median: {med_r:.1f}x")
    for i, v in enumerate(ev_rev):
        ax2.text(x[i], v + 0.2, f"{v:.1f}x", ha="center", fontsize=8.3, fontweight="bold")
    ax2.set_xticks(x)
    ax2.set_xticklabels(tkrs, fontsize=9, fontweight="bold")
    ax2.set_title("NTM EV / Revenue (x)", fontweight="bold", fontsize=11)
    ax2.set_ylim(0, 10.5)
    ax2.legend(loc="upper right", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 31 - Enterprise Software Peer Trading Multiples (As of Nov 27, 2026)", fontsize=12, fontweight="bold", y=1.01)
    out, w, h = finish_fig(fig, "chart_31_peer_valuation_multiples.png",
                           "Yahoo Finance & SAP_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).")
    catalog.append(("chart_31_peer_valuation_multiples.png", "Valuation — Peer Trading Multiples Bar Chart", "Comparable Companies Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 32 (CORE PRIORITY): Valuation Football Field (EUR SAP.DE)
# ---------------------------------------------------------------------------
def make_chart_32():
    methods = [
        "52-Week Trading Range\n(SAP.DE Market Ref.)",
        "Trading Comps\n(NTM EV/Rev, 25th–75th)",
        "Trading Comps\n(NTM EV/EBITDA, 25th–75th)",
        "DCF — Exit Multiple\n(14x–16x, ±50bp WACC)",
        "DCF — Perpetuity Growth\n(±50bp WACC & g)",
        "Blended Target Range\n(50/25/25 Weighted)",
    ]
    rows_vs = [17, 16, 15, 14, 13, 18]
    lows = [float(vs[f"C{r}"].value) for r in rows_vs]
    highs = [float(vs[f"E{r}"].value) for r in rows_vs]
    cur = float(vs["C6"].value)
    tgt = float(vs["C7"].value)
    colors = [GREY, LBLUE, BLUE, "#3B82A6", NAVY, GREEN]

    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    y = np.arange(len(methods))
    for i, (lo, hi, col) in enumerate(zip(lows, highs, colors)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.85, edgecolor="white")
        ax.text(lo - 3.5, i, f"€{lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold")
        ax.text(hi + 3.5, i, f"€{hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold")

    ax.axvline(cur, color=RED, ls="--", lw=1.9, label=f"Current SAP.DE: €{cur:.2f} ($213.65 ADR)")
    ax.axvline(tgt, color="#000000", ls="-", lw=2.0, label=f"12M Target: €{tgt:.2f} (${tgt*FX:.2f} ADR, +14.5%)")
    ax.set_xlim(95, 320)
    ax.set_yticks(y)
    ax.set_yticklabels(methods, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Implied Share Price — XETRA SAP.DE (€)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 32 - SAP SE Valuation Football Field (EUR SAP.DE & USD ADR Equivalents)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    ax.grid(axis="y", visible=False)
    out, w, h = finish_fig(fig, "chart_32_valuation_football_field.png",
                           "SAP_Financial_Model_2026-11-28.xlsx (Valuation Summary tab; FX = 1.0972 USD/EUR as of Nov 27, 2026).")
    catalog.append(("chart_32_valuation_football_field.png", "CORE — Valuation Football Field", "Valuation Summary Tab", w, h))

# ---------------------------------------------------------------------------
# Chart 33: Bear / Base / Bull Implied Share Prices & Expected Value
# ---------------------------------------------------------------------------
def make_chart_33():
    labels = ["Bear Case\n(20% Prob.)", "Current Price\n(Nov 27, 2026)", "Prob.-Weighted\nExpected Val.", "Base Target\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    vals_eur = [float(vs["G23"].value), float(vs["C6"].value), float(vs["G26"].value), float(vs["C7"].value), float(vs["G25"].value)]
    colors = [RED, GREY, BLUE, NAVY, GREEN]
    x = np.arange(len(labels))

    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    bars = ax.bar(x, vals_eur, width=0.52, color=colors, alpha=0.9)
    for i, (b, v) in enumerate(zip(bars, vals_eur)):
        ret = (v / vals_eur[1] - 1) * 100
        ret_str = "Current" if i == 1 else f"{ret:+.1f}%"
        ax.text(b.get_x() + b.get_width()/2, v + 5, f"€{v:.2f}\n(${v*FX:.0f} ADR)\n[{ret_str}]",
                ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axhline(vals_eur[1], color=RED, ls=":", lw=1.2)
    ax.set_ylim(0, 355)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9.2, fontweight="bold")
    ax.set_ylabel("Implied Share Price — SAP.DE (€)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 33 - Scenario Valuation Summary: Bear, Base, Bull & Probability-Weighted Target", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    out, w, h = finish_fig(fig, "chart_33_scenario_implied_prices.png",
                           "SAP_Financial_Model_2026-11-28.xlsx (Valuation Summary tab; FX = 1.0972 USD/EUR).")
    catalog.append(("chart_33_scenario_implied_prices.png", "Valuation — Scenario Implied Share Prices", "Valuation Summary Tab", w, h))


def main():
    make_chart_01()
    make_chart_02()
    make_chart_03()
    make_chart_04()
    make_chart_05()
    make_chart_06()
    make_chart_07()
    make_chart_08()
    make_chart_09()
    make_chart_10()
    make_chart_11()
    make_chart_12()
    make_chart_13()
    make_chart_14()
    make_chart_28()
    make_chart_29()
    make_chart_30()
    make_chart_31()
    make_chart_32()
    make_chart_33()

    idx_lines = [
        "SAP SE (NYSE: SAP | XETRA: SAP.DE) — INITIATING COVERAGE CHART INDEX",
        "Generated: 2026-11-28 | Resolution: 300 DPI PNG | Model: SAP_Financial_Model_2026-11-28.xlsx",
        "=" * 95,
        f"Total Generated Charts: {len(catalog)}",
        "",
    ]
    for i, (fn, desc, src, w, h) in enumerate(catalog, 1):
        sz_kb = (OUT_DIR / fn).stat().st_size / 1024
        idx_lines.append(f"{i:2d}. {fn:46s} | {w}x{h}px ({sz_kb:5.1f} KB) | {desc} | Source: {src}")

    idx_lines += [
        "",
        "Omitted Optional Catalog Charts (Per No-Fabrication Rule — Undisclosed in Primary Form 20-F/6-K Filings):",
        "- Customer cohort retention / NDR / CAC payback charts: SAP does not formally disclose Net Dollar Retention, GRR, or SaaS CAC payback in Form 20-F.",
        "- Precedent M&A multiples chart: Omitted as SAP (€225B market cap) is not an active M&A target (0% valuation weight).",
        "- Sell-side target price distribution chart: Omitted to avoid relying on unverified aggregated Street distribution feeds.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(catalog)} charts at 300 DPI + chart_index.txt in {OUT_DIR}")
    for line in idx_lines[4:4 + len(catalog)]:
        print(" ", line)

if __name__ == "__main__":
    main()
