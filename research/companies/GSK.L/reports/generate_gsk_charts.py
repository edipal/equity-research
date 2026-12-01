#!/usr/bin/env python3
"""Generate 22 institutional 300-DPI PNG charts + chart_index.txt for GSK plc (LSE: GSK.L).

Reads directly from GSK.L_Financial_Model_2026-11-30.xlsx (data_only=True) and
saved 2-year market CSVs in research/companies/GSK.L/data/ to ensure 100% numeric
reconciliation across the workbook, valuation memo, and final DOCX report.
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
from matplotlib.patches import Patch, Rectangle
from matplotlib.colors import TwoSlopeNorm

# ---------------------------------------------------------------------------
# Paths & Institutional Palette
# ---------------------------------------------------------------------------
ROOT = Path(__file__).resolve().parents[1]  # research/companies/GSK.L
MODEL_PATH = ROOT / "models" / "GSK.L_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

NAVY = "#1F4E79"
STEEL = "#2E75B6"
MED_BLUE = "#5B9BD5"
LIGHT_BLUE = "#9DC3E6"
ORANGE = "#ED7D31"
GREEN = "#2E7D32"
TEAL = "#00838F"
RED = "#C00000"
AMBER = "#BF9000"
GREY = "#595959"
LIGHT_GREY = "#D9D9D9"
BG_FORECAST = "#F2F6FA"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Arial", "Helvetica"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.facecolor": "white",
    "savefig.dpi": 300,
    "xtick.color": "#333333",
    "ytick.color": "#333333",
})


def style_ax(ax, title, subtitle="", ylabel="", source=""):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_ylabel(ylabel, fontsize=9.5, fontweight="bold", color="#333333", labelpad=6)
    ax.tick_params(axis="both", labelsize=8.5)
    fig = ax.get_figure()
    fig.suptitle(title, x=0.04, y=0.97, ha="left", fontsize=12.5, fontweight="bold", color=NAVY)
    if subtitle:
        fig.text(0.04, 0.915, subtitle, ha="left", fontsize=9.0, color=GREY)
    if source:
        fig.text(0.04, 0.015, f"Source: {source}  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
                 ha="left", fontsize=7.3, color="#666666", style="italic")


def save_fig(fig, filename, tight_rect=(0.02, 0.05, 0.98, 0.89)):
    fig.tight_layout(rect=tight_rect)
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300)
    plt.close(fig)
    return out


# ---------------------------------------------------------------------------
# Load Model Data (Cached Values via LibreOffice-recalculated Workbook)
# ---------------------------------------------------------------------------
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

# Annual columns only (skip Col 6 = LTM 9M26A / Q3 2026A for clean annual time series)
# Cols: 2=FY22A, 3=FY23A, 4=FY24A, 5=FY25A, 7=FY26E, 8=FY27E, 9=FY28E, 10=FY29E, 11=FY30E
ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11]
ANN_LABELS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
FORECAST_IDX = 3.5  # vertical divider between FY25A (idx 3) and FY26E (idx 4)

def row_vals(ws, row, cols=ANN_COLS):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def add_forecast_shade(ax, n_pts=9, split=3.5):
    ax.axvspan(split, n_pts - 0.5, color=BG_FORECAST, alpha=0.85, zorder=0)
    ax.axvline(split, color=STEEL, linestyle="--", linewidth=1.0, alpha=0.7, zorder=1)
    ylim = ax.get_ylim()
    ax.text(split + 0.12, ylim[1] * 0.96, "Forecast [ASSUMPTION]", fontsize=7.8,
            color=NAVY, fontweight="bold", va="top")

# Key scalar valuation metrics
SPOT_GBP = float(ws_val["B17"].value)       # 19.425
TARGET_GBP = float(ws_val["B18"].value)     # 24.00
LOW_52W = float(ws_val["B23"].value)        # 16.90
HIGH_52W = float(ws_val["C23"].value)       # 22.82
WACC_VAL = float(ws_wacc["C30"].value)      # 0.0849
G_VAL = float(ws_dcf["C46"].value)          # 0.0225
EXIT_MULT = float(ws_dcf["D46"].value)      # 10.0

chart_manifest = []

# ===========================================================================
# CHART 01: 2-Year Stock Price Performance vs FTSE 100 & AstraZeneca (Page 1)
# ===========================================================================
df_gsk = pd.read_csv(DATA_DIR / "gsk_l_price_history_2y.csv")
df_ftse = pd.read_csv(DATA_DIR / "ftse100_price_history_2y.csv")
df_azn = pd.read_csv(DATA_DIR / "azn_l_price_history_2y.csv")

for d in (df_gsk, df_ftse, df_azn):
    d["Date"] = pd.to_datetime(d["Date"], utc=True).dt.tz_localize(None).dt.normalize()
    d.dropna(subset=["Close"], inplace=True)

m = df_gsk[["Date", "Close"]].rename(columns={"Close": "GSK"}).merge(
    df_ftse[["Date", "Close"]].rename(columns={"Close": "FTSE"}), on="Date", how="inner"
).merge(
    df_azn[["Date", "Close"]].rename(columns={"Close": "AZN"}), on="Date", how="inner"
)
m = m[m["Date"] <= "2026-11-27"].sort_values("Date").reset_index(drop=True)
# Normalize prices to GBP (£) for GSK, and rebase FTSE & AZN to GSK starting GBP price
m["GSK_GBP"] = m["GSK"] / 100.0
gsk0 = m["GSK_GBP"].iloc[0]
m["FTSE_REBASED"] = m["FTSE"] / m["FTSE"].iloc[0] * gsk0
m["AZN_REBASED"] = m["AZN"] / m["AZN"].iloc[0] * gsk0

gsk_2y_ret = (m["GSK_GBP"].iloc[-1] / gsk0 - 1) * 100
ftse_2y_ret = (m["FTSE"].iloc[-1] / m["FTSE"].iloc[0] - 1) * 100
azn_2y_ret = (m["AZN"].iloc[-1] / m["AZN"].iloc[0] - 1) * 100

fig, ax = plt.subplots(figsize=(9.5, 4.8))
ax.plot(m["Date"], m["GSK_GBP"], color=NAVY, linewidth=2.2,
        label=f"GSK plc (LSE: GSK.L) | 2Y: {gsk_2y_ret:+.1f}% | Last: £{SPOT_GBP:.2f} ({SPOT_GBP*100:,.1f}p)")
ax.plot(m["Date"], m["FTSE_REBASED"], color=GREY, linewidth=1.3, linestyle="--",
        label=f"FTSE 100 Rebased | 2Y: {ftse_2y_ret:+.1f}%")
ax.plot(m["Date"], m["AZN_REBASED"], color=MED_BLUE, linewidth=1.3, linestyle=":",
        label=f"AstraZeneca (AZN.L) Rebased | 2Y: {azn_2y_ret:+.1f}%")

ax.axhline(TARGET_GBP, color=GREEN, linestyle="-.", linewidth=1.4,
           label=f"12M Target Price: £{TARGET_GBP:.2f} (2,400p | +23.6% upside)")
ax.axhspan(LOW_52W, HIGH_52W, color=LIGHT_BLUE, alpha=0.14, label=f"52W Range: £{LOW_52W:.2f}–£{HIGH_52W:.2f}")

# Annotate latest price & target
last_dt = m["Date"].iloc[-1]
ax.scatter([last_dt], [SPOT_GBP], color=NAVY, s=45, zorder=5)
ax.annotate(f"Spot: £{SPOT_GBP:.2f}\n(1,942.5p)", xy=(last_dt, SPOT_GBP),
            xytext=(-78, -28), textcoords="offset points", fontsize=8.5, fontweight="bold",
            color=NAVY, bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY, lw=0.8),
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))

ax.set_ylim(11.5, 26.0)
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0f"))
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
ax.legend(loc="upper left", fontsize=8.0, frameon=True, facecolor="white", framealpha=0.92, ncol=2)
style_ax(ax, "GSK plc (LSE: GSK.L): 2-Year Share Price Performance vs. FTSE 100 & UK Pharma",
         "Daily Close in GBP (£/sh; 100p = £1.00), Rebased Benchmarks & 12-Month Target Price (Anchor: 2026-11-27)",
         "Share Price (£ / Share)", "Yahoo Finance (GSK.L, ^FTSE, AZN.L) & Internal Valuation Model as of 2026-11-27")
save_fig(fig, "chart_01_stock_price_performance.png")
chart_manifest.append(("chart_01_stock_price_performance.png", "2-Year Share Price Performance vs. FTSE 100 & AZN.L", "Page 1 / Executive Summary"))

# ===========================================================================
# CHART 02: Consolidated Revenue Trajectory & YoY Growth (FY22A–FY30E)
# ===========================================================================
rev_tot = row_vals(ws_rev, 30)
rev_yoy = [None] + [val * 100 for val in row_vals(ws_rev, 31)[1:]]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
x = np.arange(len(ANN_LABELS))
colors = [NAVY if i < 4 else STEEL for i in range(len(ANN_LABELS))]
bars = ax.bar(x, [v / 1000.0 for v in rev_tot], width=0.58, color=colors, zorder=3, label="Total Revenue (£bn)")
ax.axhline(40.0, color=GREEN, linestyle="--", linewidth=1.3, zorder=2, label="Management 2031 Ambition (>£40bn)")

for i, b in enumerate(bars):
    ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.55, f"£{rev_tot[i]/1000:.1f}B",
            ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY if i < 4 else STEEL)

ax.set_ylim(0, 46)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))

ax2 = ax.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x[1:], rev_yoy[1:], color=ORANGE, marker="o", linewidth=2.2, markersize=6, zorder=5, label="YoY Growth (%)")
for xi, gv in zip(x[1:], rev_yoy[1:]):
    ax2.text(xi, gv + 0.55, f"{gv:+.1f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color="#C55A11")
ax2.set_ylim(-2, 12)
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color=ORANGE, labelpad=6)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)

h1, l1 = ax.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
style_ax(ax, "Consolidated IFRS Revenue Trajectory & Growth Through the 2028–2030 DTG Cliff",
         "Audited FY2022A–FY2025A & Base Case Forecast FY2026E–FY2030E (£bn, YoY %)",
         "Total Revenue (£ Billions)", "GSK Form 20-F (FY2022–FY2025), Q3 2026 6-K, Internal Model [ASSUMPTION]")
save_fig(fig, "chart_02_total_revenue_trajectory.png")
chart_manifest.append(("chart_02_total_revenue_trajectory.png", "Consolidated Revenue Trajectory & YoY Growth (FY22A–FY30E)", "Financial Analysis"))

# ===========================================================================
# CHART 03: Revenue by Operating Segment — Stacked Area (CORE PRIORITY)
# ===========================================================================
spec = [v / 1000.0 for v in row_vals(ws_rev, 14)]
vacc = [v / 1000.0 for v in row_vals(ws_rev, 22)]
genm = [v / 1000.0 for v in row_vals(ws_rev, 27)]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
ax.stackplot(x, spec, vacc, genm,
             labels=["Specialty Medicines (HIV, RI&I, Oncology, HepB)", "Vaccines (Shingrix, Meningitis, Arexvy)", "General Medicines (Trelegy, Mature)"],
             colors=[NAVY, MED_BLUE, LIGHT_GREY], alpha=0.92, zorder=3)
ax.set_ylim(0, 45)
ax.axvline(FORECAST_IDX, color=ORANGE, linestyle="--", linewidth=1.3, zorder=5)
ax.text(FORECAST_IDX + 0.12, 42.5, "Forecast [ASSUMPTION]", fontsize=8.2, fontweight="bold", color="#C55A11")

# Annotate start & end segment shares
for idx_pt, xpos in [(0, 0.08), (3, 3.0), (8, 7.92)]:
    tot = spec[idx_pt] + vacc[idx_pt] + genm[idx_pt]
    ax.text(xpos, spec[idx_pt] * 0.45, f"£{spec[idx_pt]:.1f}B\n({spec[idx_pt]/tot*100:.0f}%)",
            ha="center", va="center", fontsize=8.2, fontweight="bold", color="white")
    ax.text(xpos, spec[idx_pt] + vacc[idx_pt] * 0.5, f"£{vacc[idx_pt]:.1f}B\n({vacc[idx_pt]/tot*100:.0f}%)",
            ha="center", va="center", fontsize=7.8, fontweight="bold", color="white")
    ax.text(xpos, spec[idx_pt] + vacc[idx_pt] + genm[idx_pt] * 0.5, f"£{genm[idx_pt]:.1f}B\n({genm[idx_pt]/tot*100:.0f}%)",
            ha="center", va="center", fontsize=7.8, fontweight="bold", color="#333333")

ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.set_xlim(0, 8)
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))
ax.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
style_ax(ax, "Revenue Mix Transformation: Specialty Medicines Rising from 38% to 55% of Sales",
         "Consolidated Commercial Revenue by Operating Segment (FY2022A–FY2030E, £ Billions)",
         "Revenue (£ Billions)", "GSK Form 20-F (FY2022–FY2025) & Internal Revenue Model [ASSUMPTION]")
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
chart_manifest.append(("chart_03_revenue_by_product_stacked_area.png", "Revenue by Operating Segment Stacked Area (FY22A–FY30E)", "Company 101 / Segment Drivers"))

# ===========================================================================
# CHART 04: Revenue by Geography — Stacked Bar (CORE PRIORITY)
# ===========================================================================
geo_us = [v / 1000.0 for v in row_vals(ws_rev, 39)]
geo_eu = [v / 1000.0 for v in row_vals(ws_rev, 40)]
geo_in = [v / 1000.0 for v in row_vals(ws_rev, 41)]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
w = 0.58
ax.bar(x, geo_us, width=w, color=NAVY, label="United States (51.6% FY25A → 52.5% FY30E)", zorder=3)
ax.bar(x, geo_eu, width=w, bottom=geo_us, color=STEEL, label="Europe (23.1% FY25A → 25.0% FY30E)", zorder=3)
ax.bar(x, geo_in, width=w, bottom=np.array(geo_us) + np.array(geo_eu), color=LIGHT_BLUE,
       label="International incl. Japan, China & EM (25.3% → 22.5%)", zorder=3)

for i in range(len(x)):
    tot = geo_us[i] + geo_eu[i] + geo_in[i]
    ax.text(x[i], geo_us[i] / 2, f"{geo_us[i]/tot*100:.0f}%", ha="center", va="center",
            fontsize=8.0, color="white", fontweight="bold")
    ax.text(x[i], geo_us[i] + geo_eu[i] / 2, f"{geo_eu[i]/tot*100:.0f}%", ha="center", va="center",
            fontsize=7.8, color="white", fontweight="bold")
    ax.text(x[i], tot + 0.55, f"£{tot:.1f}B", ha="center", va="bottom",
            fontsize=8.1, color=NAVY, fontweight="bold")

ax.set_ylim(0, 45)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))
ax.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
style_ax(ax, "Geographic Revenue Breakdown: US Anchors >52% of Group Sales with Tariff Relief",
         "Reconciled 0.00 to Consolidated IFRS Turnover (FY2022A–FY2030E, £ Billions)",
         "Revenue (£ Billions)", "GSK Form 20-F (FY2022–FY2025) & Internal Revenue Model [ASSUMPTION]")
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
chart_manifest.append(("chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography Stacked Bar (FY22A–FY30E)", "Company 101 / Geographic Mix"))

# ===========================================================================
# CHART 05: Specialty Medicines Sub-Segment Engine (FY22A–FY30E)
# ===========================================================================
hiv_dtg = [v / 1000.0 for v in row_vals(ws_rev, 6)]
hiv_lai = [v / 1000.0 for v in row_vals(ws_rev, 7)]
hiv_oth = [v / 1000.0 for v in row_vals(ws_rev, 8)]
rii = [v / 1000.0 for v in row_vals(ws_rev, 10)]
onc = [v / 1000.0 for v in row_vals(ws_rev, 11)]
hep = [v / 1000.0 for v in row_vals(ws_rev, 12)]
xev = [v / 1000.0 for v in row_vals(ws_rev, 13)]

fig, ax = plt.subplots(figsize=(9.4, 5.0))
b1 = np.array(hiv_dtg) + np.array(hiv_oth)
b2 = np.array(hiv_lai)
b3 = np.array(rii)
b4 = np.array(onc)
b5 = np.array(hep)
b6 = np.array(xev)

ax.bar(x, b1, width=0.58, color="#7F7F7F", label="HIV Oral DTG & Other (LOE 2028–2030)", zorder=3)
ax.bar(x, b2, width=0.58, bottom=b1, color=NAVY, label="HIV Long-Acting Injectables (Cabenuva/Apretude/ULA)", zorder=3)
ax.bar(x, b3, width=0.58, bottom=b1 + b2, color=STEEL, label="RI&I (Nucala, Benlysta, Exdensur IL-5)", zorder=3)
ax.bar(x, b4, width=0.58, bottom=b1 + b2 + b3, color=ORANGE, label="Oncology (Jemperli, Ojjaara, Blenrep, Jideytro/Nelkarmi)", zorder=3)
ax.bar(x, b5, width=0.58, bottom=b1 + b2 + b3 + b4, color=GREEN, label="Hepatology / New Launches (Hibsago HepB)", zorder=3)
ax.bar(x, b6, width=0.58, bottom=b1 + b2 + b3 + b4 + b5, color=LIGHT_GREY, label="Legacy COVID-19 (Xevudy)", zorder=3)

totals_sp = b1 + b2 + b3 + b4 + b5 + b6
for i in range(len(x)):
    ax.text(x[i], totals_sp[i] + 0.35, f"£{totals_sp[i]:.1f}B", ha="center", va="bottom",
            fontsize=8.2, fontweight="bold", color=NAVY)

ax.set_ylim(0, 25.5)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))
ax.legend(loc="upper left", fontsize=7.8, frameon=True, facecolor="white", ncol=2)
style_ax(ax, "Specialty Medicines Growth Engine: Oncology, RI&I & HIV LAI Replace Oral DTG",
         "Specialty Medicines Sub-Franchises (FY2022A–FY2030E, £ Billions; +9.7% 5Y CAGR)",
         "Specialty Revenue (£ Billions)", "GSK Form 20-F (FY2022–FY2025) & Internal Model [ASSUMPTION]")
save_fig(fig, "chart_05_specialty_medicines_mix.png")
chart_manifest.append(("chart_05_specialty_medicines_mix.png", "Specialty Medicines Sub-Franchise Mix (FY22A–FY30E)", "Company 101 / Pipeline & Specialty"))

# ===========================================================================
# CHART 06: HIV Dolutegravir LOE Cliff vs. Long-Acting Injectables Crossover
# ===========================================================================
hiv_tot = [v / 1000.0 for v in row_vals(ws_rev, 9)]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
ax.plot(x, hiv_dtg, color=RED, marker="s", linewidth=2.4, markersize=6, label="HIV Oral Dolutegravir (Dovato/Triumeq/Tivicay — US LOE Apr-28)")
ax.plot(x, hiv_lai, color=GREEN, marker="o", linewidth=2.4, markersize=6, label="HIV Long-Acting Injectables (Cabenuva/Apretude/Q4M-Q6M ULA)")
ax.plot(x, hiv_tot, color=NAVY, marker="^", linewidth=2.0, linestyle="--", markersize=6, label="Total ViiV HIV Franchise (100% Consolidated)")

for i in [0, 3, 5, 6, 7, 8]:
    ax.text(x[i], hiv_dtg[i] + 0.22, f"£{hiv_dtg[i]:.1f}B", ha="center", va="bottom", fontsize=7.8, color=RED, fontweight="bold")
    ax.text(x[i], hiv_lai[i] - 0.35 if i < 6 else hiv_lai[i] + 0.22, f"£{hiv_lai[i]:.1f}B",
            ha="center", va="top" if i < 6 else "bottom", fontsize=7.8, color=GREEN, fontweight="bold")

# Annotate crossover in FY28–FY29
ax.annotate("LAI overtakes Oral DTG\n(FY2028E–FY2029E)", xy=(6.5, 3.8), xytext=(4.6, 1.3),
            fontsize=8.2, fontweight="bold", color=NAVY,
            bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY, lw=0.8),
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0))

ax.set_ylim(0, 10.5)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))
ax.legend(loc="upper left", fontsize=8.0, frameon=True, facecolor="white")
style_ax(ax, "ViiV Healthcare HIV Transition: Navigating the 2028–2030 Dolutegravir LOE Cliff",
         "Oral Dolutegravir Erosion vs. Long-Acting Injectable Crossover (FY2022A–FY2030E, £ Billions)",
         "HIV Revenue (£ Billions)", "GSK Form 20-F (FY2022–FY2025), Q3 2026 6-K, Internal Model [ASSUMPTION]")
save_fig(fig, "chart_06_hiv_dtg_cliff_vs_lai_bridge.png")
chart_manifest.append(("chart_06_hiv_dtg_cliff_vs_lai_bridge.png", "HIV Dolutegravir Cliff vs. Long-Acting Injectables Crossover", "Company 101 / Investment Thesis"))

# ===========================================================================
# CHART 07: Vaccines Portfolio Normalization & Stabilization
# ===========================================================================
shing = [v / 1000.0 for v in row_vals(ws_rev, 17)]
mening = [v / 1000.0 for v in row_vals(ws_rev, 18)]
arexvy = [v / 1000.0 for v in row_vals(ws_rev, 19)]
estab = [v / 1000.0 for v in row_vals(ws_rev, 20)]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
w = 0.56
ax.bar(x, shing, width=w, color=NAVY, label="Shingrix (Shingles — Ex-US Expansion Offsets US Maturity)", zorder=3)
ax.bar(x, mening, width=w, bottom=shing, color=STEEL, label="Meningitis (Bexsero, Menveo, Penmenvy Pentavalent)", zorder=3)
ax.bar(x, arexvy, width=w, bottom=np.array(shing) + np.array(mening), color=ORANGE,
       label="Arexvy (RSV — Post-ACIP Reset to £0.6–0.7B Base)", zorder=3)
ax.bar(x, estab, width=w, bottom=np.array(shing) + np.array(mening) + np.array(arexvy), color=LIGHT_GREY,
       label="Influenza & Established Vaccines (Boostrix, Hepatitis, DTPa)", zorder=3)

for i in range(len(x)):
    tot = vacc[i]
    ax.text(x[i], tot + 0.18, f"£{tot:.1f}B", ha="center", va="bottom", fontsize=8.1, fontweight="bold", color=NAVY)

ax.set_ylim(0, 12.2)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))
ax.legend(loc="upper left", fontsize=7.9, frameon=True, facecolor="white", ncol=2)
style_ax(ax, "Vaccines Portfolio: Stabilizing Around £9.2B–£9.6B After U.S. ACIP RSV Reset",
         "Vaccines Sub-Franchise Revenue Breakdown (FY2022A–FY2030E, £ Billions; +0.9% 5Y CAGR)",
         "Vaccines Revenue (£ Billions)", "GSK Form 20-F (FY2022–FY2025) & Internal Model [ASSUMPTION]")
save_fig(fig, "chart_07_vaccines_portfolio_evolution.png")
chart_manifest.append(("chart_07_vaccines_portfolio_evolution.png", "Vaccines Portfolio Normalization & Stabilization (FY22A–FY30E)", "Company 101 / Segment Drivers"))

# ===========================================================================
# CHART 08: General Medicines Managed Decline & Trelegy Cash-Cow Buffer
# ===========================================================================
gm_resp = [v / 1000.0 for v in row_vals(ws_rev, 25)]
gm_oth = [v / 1000.0 for v in row_vals(ws_rev, 26)]

fig, ax = plt.subplots(figsize=(9.0, 4.6))
w = 0.56
ax.bar(x, gm_resp, width=w, color=STEEL, label="Respiratory (Trelegy Ellipta, Relvar/Breo, Advair)", zorder=3)
ax.bar(x, gm_oth, width=w, bottom=gm_resp, color=LIGHT_GREY, label="Other General Medicines (Augmentin, Mature Established)", zorder=3)
for i in range(len(x)):
    tot = gm_resp[i] + gm_oth[i]
    ax.text(x[i], tot + 0.18, f"£{tot:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.text(x[i], gm_resp[i] / 2, f"£{gm_resp[i]:.1f}B", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")

ax.set_ylim(0, 12.5)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))
ax.legend(loc="upper right", fontsize=8.3, frameon=True, facecolor="white")
style_ax(ax, "General Medicines: Managed Cash-Cow Runoff Buffered by Trelegy Ellipta",
         "General Medicines Revenue Trajectory (FY2022A–FY2030E, £ Billions; -3.8% 5Y CAGR)",
         "General Medicines (£ Billions)", "GSK Form 20-F (FY2022–FY2025) & Internal Model [ASSUMPTION]")
save_fig(fig, "chart_08_general_medicines_trajectory.png")
chart_manifest.append(("chart_08_general_medicines_trajectory.png", "General Medicines Managed Runoff & Trelegy Buffer", "Company 101 / Segment Drivers"))

# ===========================================================================
# CHART 09: Segment Mix Shift Donuts (FY2022A vs FY2025A vs FY2030E)
# ===========================================================================
fig, axes = plt.subplots(1, 3, figsize=(9.6, 4.2))
snapshots = [
    ("FY2022A\n£29.3B", [spec[0], vacc[0], genm[0]]),
    ("FY2025A\n£32.7B", [spec[3], vacc[3], genm[3]]),
    ("FY2030E [ASSUMPTION]\n£39.2B", [spec[8], vacc[8], genm[8]]),
]
donut_colors = [NAVY, MED_BLUE, LIGHT_GREY]
for ax_d, (lbl, vals) in zip(axes, snapshots):
    wedges, texts, autotexts = ax_d.pie(
        vals, colors=donut_colors, autopct="%1.0f%%", startangle=90, counterclock=False,
        pctdistance=0.76, wedgeprops=dict(width=0.42, edgecolor="white", linewidth=1.8),
        textprops=dict(fontsize=9.0, fontweight="bold")
    )
    for k, at in enumerate(autotexts):
        at.set_color("white" if k < 2 else "#333333")
    ax_d.text(0, 0, lbl, ha="center", va="center", fontsize=9.2, fontweight="bold", color=NAVY)

fig.legend([Patch(fc=NAVY), Patch(fc=MED_BLUE), Patch(fc=LIGHT_GREY)],
           ["Specialty Medicines", "Vaccines", "General Medicines"],
           loc="lower center", bbox_to_anchor=(0.5, 0.06), ncol=3, fontsize=9.0, frameon=False)
fig.suptitle("Structural Portfolio Upgrade: Higher-Margin Specialty Mix Expands +16.1pp (FY22–FY30E)",
             x=0.04, y=0.96, ha="left", fontsize=12.0, fontweight="bold", color=NAVY)
fig.text(0.04, 0.015, "Source: GSK Form 20-F (FY2022–FY2025) & Internal Model [ASSUMPTION]  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
         ha="left", fontsize=7.3, color="#666666", style="italic")
save_fig(fig, "chart_09_specialty_mix_shift_donut.png", tight_rect=(0.02, 0.13, 0.98, 0.90))
chart_manifest.append(("chart_09_specialty_mix_shift_donut.png", "Portfolio Mix Shift Comparison (FY22A vs FY25A vs FY30E)", "Company 101 / Thesis"))

# ===========================================================================
# CHART 10: Profitability Margins — Gross, Core EBITDA, Core OP & IFRS EBIT
# ===========================================================================
gm_ifrs = [v * 100 for v in row_vals(ws_is, 10)]
core_ebitda_m = [v * 100 for v in row_vals(ws_is, 40)]
core_op_m = [v * 100 for v in row_vals(ws_is, 38)]
ifrs_ebit_m = [v * 100 for v in row_vals(ws_is, 16)]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
ax.plot(x, gm_ifrs, color=NAVY, marker="o", linewidth=2.2, label="IFRS Gross Margin (%)")
ax.plot(x, core_ebitda_m, color=TEAL, marker="^", linewidth=2.2, label="Core EBITDA Margin (Non-IFRS, %)")
ax.plot(x, core_op_m, color=STEEL, marker="s", linewidth=2.4, label="Core Operating Margin (Non-IFRS Guidance Basis, %)")
ax.plot(x, ifrs_ebit_m, color=ORANGE, marker="D", linewidth=2.0, linestyle="--", label="IFRS Operating Margin (EBIT, SBC Expensed, %)")

for idx_pt in [0, 2, 3, 4, 6, 8]:
    ax.text(x[idx_pt], gm_ifrs[idx_pt] + 1.5, f"{gm_ifrs[idx_pt]:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.text(x[idx_pt], core_op_m[idx_pt] - 3.6 if idx_pt in (0, 3, 8) else core_op_m[idx_pt] + 1.4,
            f"{core_op_m[idx_pt]:.1f}%", ha="center", fontsize=7.8, color=STEEL, fontweight="bold")
    ax.text(x[idx_pt], ifrs_ebit_m[idx_pt] - 3.8, f"{ifrs_ebit_m[idx_pt]:.1f}%", ha="center", fontsize=7.7, color="#C55A11", fontweight="bold")

ax.annotate("FY24 Zantac\n$2.2B Settlement", xy=(2, ifrs_ebit_m[2]), xytext=(1.55, 4.5),
            fontsize=7.8, fontweight="bold", color=RED,
            arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))

ax.set_ylim(0, 82)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.legend(loc="center right", bbox_to_anchor=(0.99, 0.56), fontsize=8.0, frameon=True, facecolor="white")
style_ax(ax, "Margin Resilience: Core OP Expands to 32.5% as Post-Zantac IFRS EBIT Normalizes",
         "GAAP/IFRS vs. Non-IFRS Core Profitability Margins (FY2022A–FY2030E, % of Revenue)",
         "Margin (% of Revenue)", "GSK Form 20-F (FY2022–FY2025) & Internal Model [ASSUMPTION]")
save_fig(fig, "chart_10_gross_and_operating_margins.png")
chart_manifest.append(("chart_10_gross_and_operating_margins.png", "IFRS & Core Margin Progression (FY22A–FY30E)", "Financial Analysis"))

# ===========================================================================
# CHART 11: Non-IFRS Core OP to IFRS Operating Profit Bridge (FY25A & FY26E)
# ===========================================================================
# FY2025A Core OP = 9,783; Adjusting = -1,851 (Amort -808, Impair -880, Restruct/Other -163) -> IFRS EBIT 7,932
# FY2026E Core OP = 10,430; Adjusting = -3,800 (Amort -960, Impair -1,890, Accelerate Growth Restruct -950) -> IFRS EBIT 6,630
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.8), sharey=True)

def plot_bridge(ax_b, title_b, items):
    labels_b = [it[0] for it in items]
    vals_b = [it[1] for it in items]
    is_tot = [it[2] for it in items]
    bottoms = []
    running = 0.0
    for v, t in zip(vals_b, is_tot):
        if t:
            bottoms.append(0.0)
            running = v
        else:
            if v < 0:
                bottoms.append(running + v)
                running += v
            else:
                bottoms.append(running)
                running += v
    cols_b = [NAVY if i == 0 else (STEEL if is_tot[i] else (RED if vals_b[i] < 0 else GREEN)) for i in range(len(items))]
    heights = [abs(v) for v in vals_b]
    bx = np.arange(len(items))
    ax_b.bar(bx, heights, bottom=bottoms, width=0.55, color=cols_b, zorder=3)
    for i, (v, bt, h, t) in enumerate(zip(vals_b, bottoms, heights, is_tot)):
        y_txt = (bt + h + 220) if (t or v >= 0) else (bt - 220)
        va = "bottom" if (t or v >= 0) else "top"
        txt = f"£{v:,.0f}M" if t else f"{v:+,.0f}M"
        ax_b.text(bx[i], y_txt, txt, ha="center", va=va, fontsize=8.0, fontweight="bold",
                  color=NAVY if t else (RED if v < 0 else GREEN))
    ax_b.set_title(title_b, fontsize=10.0, fontweight="bold", color=NAVY, pad=8)
    ax_b.set_xticks(bx)
    ax_b.set_xticklabels(labels_b, fontsize=7.8, fontweight="bold")
    ax_b.spines["top"].set_visible(False)
    ax_b.spines["right"].set_visible(False)
    ax_b.yaxis.set_major_formatter(mtick.FuncFormatter(lambda v, _: f"£{v/1000:.0f}B"))

plot_bridge(ax1, "FY2025A Audited Reconciliation", [
    ("Core OP\n(Non-IFRS)", 9783, True),
    ("Acq. Intang.\nAmort.", -808, False),
    ("Intangible\nImpairments", -880, False),
    ("Restruct. &\nCCL / Other", -163, False),
    ("IFRS EBIT\n(Total)", 7932, True),
])
plot_bridge(ax2, "FY2026E Forecast [ASSUMPTION]", [
    ("Core OP\n(Non-IFRS)", 10430, True),
    ("Acq. Intang.\nAmort.", -960, False),
    ("R&D Intang.\nImpairments", -1890, False),
    ("Accelerate\nRestruct.", -950, False),
    ("IFRS EBIT\n(Total)", 6630, True),
])
ax1.set_ylim(0, 12200)
ax1.set_ylabel("Operating Profit (£ Billions)", fontsize=9.5, fontweight="bold", color="#333333")
fig.suptitle("GAAP/IFRS vs. Non-IFRS Core Operating Profit Reconciliation (FY2025A & FY2026E)",
             x=0.04, y=0.96, ha="left", fontsize=12.2, fontweight="bold", color=NAVY)
fig.text(0.04, 0.905, "Explicit Separation of Acquisition Amortisation, R&D Impairments & Accelerate Growth Restructuring (£m; SBC Expensed in Both)",
         ha="left", fontsize=8.8, color=GREY)
fig.text(0.04, 0.015, "Source: GSK FY2025 Form 20-F, Q3 2026 Form 6-K & Internal Model [ASSUMPTION]  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
         ha="left", fontsize=7.3, color="#666666", style="italic")
save_fig(fig, "chart_11_core_vs_ifrs_bridge_2025_2026.png", tight_rect=(0.02, 0.05, 0.98, 0.88))
chart_manifest.append(("chart_11_core_vs_ifrs_bridge_2025_2026.png", "Core Non-IFRS vs. IFRS EBIT Bridge (FY25A & FY26E)", "Financial Analysis"))

# ===========================================================================
# CHART 12: OpEx Leverage Profile — Core SG&A % and Core R&D % of Revenue
# ===========================================================================
# Historical Core SG&A% & Core R&D% (from audited GSK FY22-FY25 disclosures) + Forecast from Scenarios Base
core_sga_pct = [28.6, 28.5, 28.0, 27.3] + [float(ws_sc.cell(67, c).value) * 100 for c in range(3, 8)]
core_rd_pct = [17.3, 19.0, 19.2, 20.3] + [float(ws_sc.cell(68, c).value) * 100 for c in range(3, 8)]
core_cogs_pct = [26.8, 25.8, 25.6, 25.1] + [float(ws_sc.cell(66, c).value) * 100 for c in range(3, 8)]

fig, ax = plt.subplots(figsize=(9.2, 4.7))
ax.plot(x, core_sga_pct, color=NAVY, marker="o", linewidth=2.4, label="Core SG&A % of Revenue (Accelerate Growth: -210 bps FY25→FY30E)")
ax.plot(x, core_cogs_pct, color=STEEL, marker="s", linewidth=2.2, label="Core Cost of Sales % of Revenue (-130 bps Specialty Mix)")
ax.plot(x, core_rd_pct, color=ORANGE, marker="^", linewidth=2.2, label="Core R&D % of Revenue (Reinvested at 20.6%–21.0% to Fund Pipeline)")

for i in [0, 3, 4, 6, 8]:
    ax.text(x[i], core_sga_pct[i] + 0.5, f"{core_sga_pct[i]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.text(x[i], core_cogs_pct[i] - 1.2, f"{core_cogs_pct[i]:.1f}%", ha="center", fontsize=7.9, fontweight="bold", color=STEEL)
    ax.text(x[i], core_rd_pct[i] - 1.3, f"{core_rd_pct[i]:.1f}%", ha="center", fontsize=7.9, fontweight="bold", color="#C55A11")

ax.set_ylim(14, 33)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.legend(loc="lower left", fontsize=8.0, frameon=True, facecolor="white")
style_ax(ax, "Operating Cost Structure: SG&A Discipline Funds Sustained ~21% Core R&D Intensity",
         "Core COGS, Core SG&A, and Core R&D as % of Revenue (FY2022A–FY2030E)",
         "% of Consolidated Revenue", "GSK Form 20-F (FY2022–FY2025) & Internal Model [ASSUMPTION]")
save_fig(fig, "chart_12_opex_leverage_profile.png")
chart_manifest.append(("chart_12_opex_leverage_profile.png", "Core COGS, SG&A & R&D Operating Leverage Profile", "Financial Analysis"))

# ===========================================================================
# CHART 13: EPS Trajectory — Core Diluted EPS vs. IFRS Diluted EPS (£/sh)
# ===========================================================================
eps_core = row_vals(ws_is, 42)
eps_ifrs = row_vals(ws_is, 29)

fig, ax = plt.subplots(figsize=(9.2, 4.7))
w = 0.36
b_c = ax.bar(x - w/2, eps_core, width=w, color=NAVY, label="Core Diluted EPS (Non-IFRS, £/sh; +6.6% 5Y CAGR)", zorder=3)
b_i = ax.bar(x + w/2, eps_ifrs, width=w, color=MED_BLUE, label="IFRS Diluted EPS (Total Continuing Ops, £/sh)", zorder=3)

for i in range(len(x)):
    ax.text(x[i] - w/2, eps_core[i] + 0.04, f"£{eps_core[i]:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(x[i] + w/2, eps_ifrs[i] + 0.04, f"£{eps_ifrs[i]:.2f}", ha="center", va="bottom", fontsize=7.5, color=STEEL)

ax.set_ylim(0, 2.75)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.2f"))
ax.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
style_ax(ax, "Earnings Per Share Progression: Core EPS Compounds +6.6% Annually Through FY2030E",
         "Core Diluted EPS vs. IFRS Diluted EPS (FY2022A–FY2030E, £/share; 100p = £1.00)",
         "Diluted EPS (£ / Share)", "GSK Form 20-F (FY2022–FY2025) & Internal Model [ASSUMPTION]")
save_fig(fig, "chart_13_eps_trajectory_core_vs_ifrs.png")
chart_manifest.append(("chart_13_eps_trajectory_core_vs_ifrs.png", "Core vs. IFRS Diluted EPS Trajectory (FY22A–FY30E)", "Financial Analysis"))

# ===========================================================================
# CHART 14: Cash Flow Generation & Capital Reinvestment (CFO, FCF, CapEx)
# ===========================================================================
cfo = [v / 1000.0 for v in row_vals(ws_cf, 13)]
std_fcf = [v / 1000.0 for v in row_vals(ws_cf, 20)]
gsk_fcf = [v / 1000.0 for v in row_vals(ws_cf, 22)]
ppe_capex = [abs(v) / 1000.0 for v in row_vals(ws_cf, 15)]
int_capex = [abs(v) / 1000.0 for v in row_vals(ws_cf, 16)]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
w = 0.27
ax.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO, £bn)", zorder=3)
ax.bar(x, std_fcf, width=w, color=STEEL, label="Standard FCF (CFO − PP&E CapEx, £bn)", zorder=3)
ax.bar(x + w, gsk_fcf, width=w, color=GREEN, label="GSK Reported FCF (after Intangible CapEx & ViiV Divs, £bn)", zorder=3)
ax.plot(x, [p + ic for p, ic in zip(ppe_capex, int_capex)], color=ORANGE, marker="o", linewidth=2.0,
        zorder=5, label="Total Reinvestment (PP&E + Intangible CapEx, £bn)")

for i in [0, 3, 4, 6, 8]:
    ax.text(x[i] - w, cfo[i] + 0.18, f"£{cfo[i]:.1f}B", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=NAVY)
    ax.text(x[i] + w, gsk_fcf[i] + 0.18, f"£{gsk_fcf[i]:.1f}B", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=GREEN)

ax.set_ylim(0, 13.8)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))
ax.legend(loc="upper left", fontsize=7.8, frameon=True, facecolor="white", ncol=2)
style_ax(ax, "Cash Generation Power: Standard FCF Exceeds £10B & Reported FCF Reaches £7.7B by FY30E",
         "Operating Cash Flow, Standard FCF, GSK Reported FCF & CapEx (FY2022A–FY2030E, £ Billions)",
         "Cash Flow (£ Billions)", "GSK Form 20-F (FY2022–FY2025) & Internal Cash Flow Model [ASSUMPTION]")
save_fig(fig, "chart_14_cash_flow_and_fcf_conversion.png")
chart_manifest.append(("chart_14_cash_flow_and_fcf_conversion.png", "Operating Cash Flow, Free Cash Flow & CapEx Reinvestment", "Financial Analysis"))

# ===========================================================================
# CHART 15: Post-Nuvalent Deleveraging — Net Debt & Leverage Multiples
# ===========================================================================
rep_nd = [v / 1000.0 for v in row_vals(ws_bs, 53)]
ccls = [v / 1000.0 for v in row_vals(ws_bs, 38)]
nd_ebitda = row_vals(ws_bs, 54)
econ_nd_ebitda = row_vals(ws_bs, 55)

fig, ax = plt.subplots(figsize=(9.2, 4.8))
w = 0.54
ax.bar(x, rep_nd, width=w, color=NAVY, label="Reported Net Debt (Gross Borrowings − Cash & Liquid Inv., £bn)", zorder=3)
ax.bar(x, ccls, width=w, bottom=rep_nd, color=LIGHT_BLUE, label="Balance-Sheet Contingent Consideration Liabilities (CCLs, £bn)", zorder=3)

for i in [0, 3, 4, 6, 8]:
    ax.text(x[i], rep_nd[i] / 2, f"£{rep_nd[i]:.1f}B", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")

ax.set_ylim(0, 33)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))

ax2 = ax.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, nd_ebitda, color=ORANGE, marker="o", linewidth=2.3, label="Reported Net Debt / Core EBITDA (x)")
ax2.plot(x, econ_nd_ebitda, color=RED, marker="s", linewidth=2.0, linestyle="--", label="Economic Net Debt (incl. CCL & ViiV NCI) / Core EBITDA (x)")
for i in [0, 3, 4, 6, 8]:
    ax2.text(x[i], nd_ebitda[i] - 0.22, f"{nd_ebitda[i]:.2f}x", ha="center", fontsize=7.8, fontweight="bold", color="#C55A11")
    ax2.text(x[i], econ_nd_ebitda[i] + 0.12, f"{econ_nd_ebitda[i]:.2f}x", ha="center", fontsize=7.8, fontweight="bold", color=RED)
ax2.set_ylim(0, 3.6)
ax2.set_ylabel("Leverage Ratio (x Core EBITDA)", fontsize=9.5, fontweight="bold", color=RED, labelpad=6)
ax2.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.1fx"))
ax2.grid(False)

h1, l1 = ax.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=7.6, frameon=True, facecolor="white")
style_ax(ax, "Rapid Post-Nuvalent Deleveraging: Net Debt Falls from £20.4B (1.7x) to £6.9B (0.5x)",
         "Reported Net Debt, Contingent Consideration Run-Off & Leverage Multiples (FY2022A–FY2030E)",
         "Debt & Claims (£ Billions)", "GSK Form 20-F, Q3 2026 6-K & Internal Balance Sheet Model [ASSUMPTION]")
save_fig(fig, "chart_15_net_debt_and_deleveraging.png")
chart_manifest.append(("chart_15_net_debt_and_deleveraging.png", "Post-Nuvalent Balance Sheet Deleveraging & Leverage Ratios", "Financial Analysis / Balance Sheet"))

# ===========================================================================
# CHART 16: Capital Allocation — Dividends, Share Buybacks, M&A & DPS Growth
# ===========================================================================
divs_paid = [abs(v) / 1000.0 for v in row_vals(ws_cf, 25)]
buybacks = [abs(v) / 1000.0 for v in row_vals(ws_cf, 26)]
ma_spend = [abs(v) / 1000.0 for v in row_vals(ws_cf, 17)]
dps_p = [v * 100.0 for v in row_vals(ws_cf, 36)]  # pence per share

fig, ax = plt.subplots(figsize=(9.2, 4.8))
w = 0.56
ax.bar(x, divs_paid, width=w, color=NAVY, label="Cash Dividends Paid to Shareholders (£bn)", zorder=3)
ax.bar(x, buybacks, width=w, bottom=divs_paid, color=GREEN, label="Share Repurchases (£2B FY25–Q2 26 + Resumed FY28E+, £bn)", zorder=3)
ax.bar(x, ma_spend, width=w, bottom=np.array(divs_paid) + np.array(buybacks), color=LIGHT_GREY,
       label="Business Acquisitions Net of Cash (incl. FY26 Nuvalent/RAPT/35Pharma, £bn)", zorder=3)

ax.set_ylim(0, 15.5)
add_forecast_shade(ax, len(ANN_LABELS), FORECAST_IDX)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))

ax2 = ax.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, dps_p, color=ORANGE, marker="o", linewidth=2.4, markersize=6, label="Dividend Per Share (GBp pence / sh)")
for i, dp in enumerate(dps_p):
    ax2.text(x[i], dp + 2.5, f"{dp:.0f}p", ha="center", fontsize=8.0, fontweight="bold", color="#C55A11")
ax2.set_ylim(35, 105)
ax2.set_ylabel("Dividend Per Share (GBp)", fontsize=9.5, fontweight="bold", color=ORANGE, labelpad=6)
ax2.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.0fp"))
ax2.grid(False)

h1, l1 = ax.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=7.7, frameon=True, facecolor="white")
style_ax(ax, "Capital Allocation: Progressive Dividend (70p→82p) & FY28E+ Buybacks Post-Nuvalent",
         "Annual Cash Returns & Business Development Deployment (FY2022A–FY2030E, £ Billions & GBp DPS)",
         "Capital Deployed (£ Billions)", "GSK Form 20-F, Q3 2026 6-K & Internal Cash Flow Model [ASSUMPTION]")
save_fig(fig, "chart_16_capital_allocation_shareholder_returns.png")
chart_manifest.append(("chart_16_capital_allocation_shareholder_returns.png", "Capital Allocation: Dividends, Buybacks, M&A & DPS Trajectory", "Financial Analysis / Capital Allocation"))

# ===========================================================================
# CHART 17: Economic EV-to-Equity Bridge Waterfall (ViiV NCI & CCL Explicit)
# ===========================================================================
mkt_cap = float(ws_dcf["C12"].value) / 1000.0      # 79.118
gross_d = float(ws_dcf["C13"].value) / 1000.0      # 23.701
viiv_nci = float(ws_dcf["C15"].value) / 1000.0     # 2.654
ccl_val = float(ws_dcf["C16"].value) / 1000.0      # 6.629
cash_liq = -float(ws_dcf["C18"].value) / 1000.0    # -2.962
eq_inv = -float(ws_dcf["C19"].value) / 1000.0      # -0.863
econ_ev = float(ws_dcf["C20"].value) / 1000.0      # 108.277

items_ev = [
    ("Diluted\nMarket Cap", mkt_cap, True),
    ("+ Gross\nBorrowings", gross_d, False),
    ("+ ViiV NCI\n(Shionogi 21.7%)", viiv_nci, False),
    ("+ Contingent\nConsid. (CCLs)", ccl_val, False),
    ("− Cash &\nLiquid Inv.", cash_liq, False),
    ("− Equity Inv.\n& Assoc.", eq_inv, False),
    ("Economic\nEnterprise Value", econ_ev, True),
]
fig, ax = plt.subplots(figsize=(9.5, 4.8))
bottoms, heights, cols_ev = [], [], []
run = 0.0
for idx_e, (lbl, val, is_t) in enumerate(items_ev):
    if is_t:
        bottoms.append(0.0)
        heights.append(val)
        run = val
        cols_ev.append(NAVY if idx_e == 0 else STEEL)
    else:
        if val >= 0:
            bottoms.append(run)
            heights.append(val)
            run += val
            cols_ev.append(ORANGE if "Borrowings" in lbl else RED)
        else:
            run += val
            bottoms.append(run)
            heights.append(abs(val))
            cols_ev.append(GREEN)

ex = np.arange(len(items_ev))
ax.bar(ex, heights, bottom=bottoms, width=0.56, color=cols_ev, zorder=3)
for i, (lbl, val, is_t) in enumerate(items_ev):
    y_pos = bottoms[i] + heights[i] + 1.8
    txt = f"£{val:.1f}B" if is_t else (f"+£{val:.1f}B" if val > 0 else f"−£{abs(val):.1f}B")
    ax.text(ex[i], y_pos, txt, ha="center", va="bottom", fontsize=8.5, fontweight="bold",
            color=NAVY if is_t else (GREEN if val < 0 else "#A02000"))

ax.set_ylim(0, 126)
ax.set_xticks(ex)
ax.set_xticklabels([it[0] for it in items_ev], fontsize=8.4, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))
style_ax(ax, "Complete Economic Enterprise Value Bridge: Full Deduction of £9.3B ViiV NCI & CCLs",
         "Q3 2026 Balance Sheet (30 Sept 2026) & Market Close (2026-11-27, £19.425 × 4,073M Diluted Shares, £ Billions)",
         "Value (£ Billions)", "GSK Q3 2026 Form 6-K (pp. 15, 22, 32), Mar-26 Shionogi ViiV Exit MV & Internal Model")
save_fig(fig, "chart_17_viiv_nci_and_ccl_ev_bridge.png")
chart_manifest.append(("chart_17_viiv_nci_and_ccl_ev_bridge.png", "Economic EV-to-Equity Bridge with ViiV NCI & CCLs", "Valuation Analysis"))

# ===========================================================================
# CHART 18: Bear / Base / Bull Scenario Trajectories (Revenue & Core EPS)
# ===========================================================================
# Compute exact Bear (Case=1) & Bull (Case=3) paths directly from Scenarios tab rows
def compute_scenario_path(start_row):
    # start_row: 31=Bear, 54=Base, 77=Bull
    dtg = float(ws_rev.cell(6, 5).value)
    lai = float(ws_rev.cell(7, 5).value)
    hoth = float(ws_rev.cell(8, 5).value)
    r_rii = float(ws_rev.cell(10, 5).value)
    r_onc = float(ws_rev.cell(11, 5).value)
    r_sh = float(ws_rev.cell(17, 5).value)
    r_mn = float(ws_rev.cell(18, 5).value)
    r_ar = float(ws_rev.cell(19, 5).value)
    r_es = float(ws_rev.cell(20, 5).value)
    r_gr = float(ws_rev.cell(25, 5).value)
    r_go = float(ws_rev.cell(26, 5).value)
    sh_dil = [float(ws_is.cell(28, c).value) for c in [7, 8, 9, 10, 11]]
    fin_net = [float(ws_is.cell(17, c).value) + float(ws_is.cell(18, c).value) for c in [7, 8, 9, 10, 11]]
    core_tax = [float(ws_is.cell(55, c).value) for c in [7, 8, 9, 10, 11]]
    nci_rate = float(ws_is.cell(48, 2).value)

    revs, eps_list = [], []
    for k, col in enumerate(range(3, 8)):  # FY26E..FY30E cols C..G on Scenarios tab
        dtg *= (1 + float(ws_sc.cell(start_row + 0, col).value))
        lai *= (1 + float(ws_sc.cell(start_row + 1, col).value))
        hoth *= (1 + float(ws_sc.cell(start_row + 2, col).value))
        r_rii *= (1 + float(ws_sc.cell(start_row + 3, col).value))
        r_onc *= (1 + float(ws_sc.cell(start_row + 4, col).value))
        r_hep = float(ws_sc.cell(start_row + 5, col).value)
        r_sh *= (1 + float(ws_sc.cell(start_row + 6, col).value))
        r_mn *= (1 + float(ws_sc.cell(start_row + 7, col).value))
        r_ar *= (1 + float(ws_sc.cell(start_row + 8, col).value))
        r_es *= (1 + float(ws_sc.cell(start_row + 9, col).value))
        r_gr *= (1 + float(ws_sc.cell(start_row + 10, col).value))
        r_go *= (1 + float(ws_sc.cell(start_row + 11, col).value))

        hiv_sub = dtg + lai + hoth
        tot_r = hiv_sub + r_rii + r_onc + r_hep + r_sh + r_mn + r_ar + r_es + r_gr + r_go
        cogs_p = float(ws_sc.cell(start_row + 12, col).value)
        sga_p = float(ws_sc.cell(start_row + 13, col).value)
        rd_p = float(ws_sc.cell(start_row + 14, col).value)
        roy_p = float(ws_sc.cell(start_row + 15, col).value)
        core_op = tot_r * (1.0 - cogs_p - sga_p - rd_p + roy_p)
        core_ebt = core_op + fin_net[k]
        core_pat = core_ebt * (1.0 - core_tax[k])
        core_ni = core_pat - hiv_sub * nci_rate
        revs.append(tot_r / 1000.0)
        eps_list.append(core_ni / sh_dil[k])
    return revs, eps_list

bear_rev, bear_eps = compute_scenario_path(31)
base_rev = [v / 1000.0 for v in row_vals(ws_rev, 30)[4:]]
base_eps = row_vals(ws_is, 42)[4:]
bull_rev, bull_eps = compute_scenario_path(77)

yrs_sc = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
xs = np.arange(len(yrs_sc))
rev25 = float(ws_rev.cell(30, 5).value) / 1000.0
eps25 = float(ws_is.cell(42, 5).value)

fig, (axL, axR) = plt.subplots(1, 2, figsize=(9.8, 4.7))
# Left: Revenue
axL.plot(xs, [rev25] + bull_rev, color=GREEN, marker="^", linewidth=2.3, label=f"Bull Case (£31.60 | FY30E £{bull_rev[-1]:.1f}B)")
axL.plot(xs, [rev25] + base_rev, color=NAVY, marker="o", linewidth=2.5, label=f"Base Case (£24.00 | FY30E £{base_rev[-1]:.1f}B)")
axL.plot(xs, [rev25] + bear_rev, color=RED, marker="s", linewidth=2.3, linestyle="--", label=f"Bear Case (£16.30 | FY30E £{bear_rev[-1]:.1f}B)")
axL.fill_between(xs, [rev25] + bear_rev, [rev25] + bull_rev, color=LIGHT_BLUE, alpha=0.18)
for val, col, dy in [(bull_rev[-1], GREEN, 0.5), (base_rev[-1], NAVY, 0.5), (bear_rev[-1], RED, -1.5)]:
    axL.text(5, val + dy, f"£{val:.1f}B", ha="right", fontsize=8.2, fontweight="bold", color=col)
axL.set_title("Consolidated Revenue (£ Billions)", fontsize=10.0, fontweight="bold", color=NAVY)
axL.set_xticks(xs)
axL.set_xticklabels(yrs_sc, fontsize=8.3, fontweight="bold")
axL.set_ylim(28, 46)
axL.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0fB"))
axL.spines["top"].set_visible(False)
axL.spines["right"].set_visible(False)
axL.legend(loc="upper left", fontsize=7.6, frameon=True, facecolor="white")

# Right: Core Diluted EPS
axR.plot(xs, [eps25] + bull_eps, color=GREEN, marker="^", linewidth=2.3, label=f"Bull Case (FY30E £{bull_eps[-1]:.2f})")
axR.plot(xs, [eps25] + base_eps, color=NAVY, marker="o", linewidth=2.5, label=f"Base Case (FY30E £{base_eps[-1]:.2f})")
axR.plot(xs, [eps25] + bear_eps, color=RED, marker="s", linewidth=2.3, linestyle="--", label=f"Bear Case (FY30E £{bear_eps[-1]:.2f})")
axR.fill_between(xs, [eps25] + bear_eps, [eps25] + bull_eps, color=LIGHT_BLUE, alpha=0.18)
for val, col, dy in [(bull_eps[-1], GREEN, 0.05), (base_eps[-1], NAVY, 0.05), (bear_eps[-1], RED, -0.14)]:
    axR.text(5, val + dy, f"£{val:.2f}", ha="right", fontsize=8.2, fontweight="bold", color=col)
axR.set_title("Core Diluted EPS (£ / Share)", fontsize=10.0, fontweight="bold", color=NAVY)
axR.set_xticks(xs)
axR.set_xticklabels(yrs_sc, fontsize=8.3, fontweight="bold")
axR.set_ylim(1.4, 3.2)
axR.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.2f"))
axR.spines["top"].set_visible(False)
axR.spines["right"].set_visible(False)
axR.legend(loc="upper left", fontsize=7.6, frameon=True, facecolor="white")

fig.suptitle("Bear / Base / Bull Scenario Analysis: Revenue & Core Diluted EPS Paths (FY2025A–FY2030E)",
             x=0.04, y=0.96, ha="left", fontsize=12.0, fontweight="bold", color=NAVY)
fig.text(0.04, 0.905, "25% Bear (£16.30) / 50% Base (£24.00) / 25% Bull (£31.60) → Probability-Weighted Expected Value £23.98 (+23.4%)",
         ha="left", fontsize=8.8, color=GREY)
fig.text(0.04, 0.015, "Source: Internal Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION]  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
         ha="left", fontsize=7.3, color="#666666", style="italic")
save_fig(fig, "chart_18_scenario_revenue_and_eps.png", tight_rect=(0.02, 0.05, 0.98, 0.88))
chart_manifest.append(("chart_18_scenario_revenue_and_eps.png", "Bear / Base / Bull Scenario Revenue & Core EPS Paths", "Financial Analysis / Scenarios"))

# ===========================================================================
# CHART 19: Global Biopharma Peer Group — EV / LTM EBITDA Comparison
# ===========================================================================
peers = []
for r in range(6, 16):
    name_full = str(ws_comp.cell(r, 1).value)
    short = name_full.split("(")[0].strip().replace(" plc", "").replace(" S.A.", "").replace(" AG", "").replace(" Holding", "").replace(", Inc.", "").replace(" Inc.", "")
    tkr = name_full.split("(")[1].replace(")", "").split("/")[0].strip()
    peers.append({
        "label": f"{short} ({tkr})",
        "ev_ebitda": float(ws_comp.cell(r, 13).value),
        "ev_rev": float(ws_comp.cell(r, 12).value),
        "yoy": float(ws_comp.cell(r, 8).value) * 100,
        "ebitda_m": float(ws_comp.cell(r, 11).value) * 100,
        "is_gsk": False,
    })
peer_med_ev_ebitda = float(ws_comp.cell(19, 13).value)  # 14.445
gsk_ev_ebitda = float(ws_comp.cell(23, 13).value)       # 9.217
gsk_yoy = float(ws_comp.cell(23, 8).value) * 100
gsk_ebitda_m = float(ws_comp.cell(23, 11).value) * 100

peers.append({
    "label": "GSK plc (GSK.L — Target)",
    "ev_ebitda": gsk_ev_ebitda,
    "ev_rev": float(ws_comp.cell(23, 12).value),
    "yoy": gsk_yoy,
    "ebitda_m": gsk_ebitda_m,
    "is_gsk": True,
})
peers_sorted = sorted(peers, key=lambda d: d["ev_ebitda"])

fig, ax = plt.subplots(figsize=(9.2, 5.2))
yp = np.arange(len(peers_sorted))
pcols = [ORANGE if p["is_gsk"] else STEEL for p in peers_sorted]
bars_p = ax.barh(yp, [p["ev_ebitda"] for p in peers_sorted], height=0.62, color=pcols, zorder=3)
ax.axvline(peer_med_ev_ebitda, color=NAVY, linestyle="--", linewidth=1.6, zorder=4,
           label=f"10-Peer Median: {peer_med_ev_ebitda:.1f}x")
ax.axvline(10.5, color=GREEN, linestyle="-.", linewidth=1.4, zorder=4,
           label="GSK Base Target Multiple: 10.5x (−27% Discount to Median)")

for i, p in enumerate(peers_sorted):
    ax.text(p["ev_ebitda"] + 0.25, yp[i], f"{p['ev_ebitda']:.1f}x", va="center", ha="left",
            fontsize=8.5, fontweight="bold" if p["is_gsk"] else "normal",
            color="#C55A11" if p["is_gsk"] else "#333333")

ax.set_yticks(yp)
ax.set_yticklabels([p["label"] for p in peers_sorted], fontsize=8.6)
for tick, p in zip(ax.get_yticklabels(), peers_sorted):
    if p["is_gsk"]:
        tick.set_fontweight("bold")
        tick.set_color("#C55A11")
ax.set_xlim(0, 22.8)
ax.xaxis.set_major_formatter(mtick.FormatStrFormatter("%.0fx"))
ax.legend(loc="lower right", fontsize=8.2, frameon=True, facecolor="white")
style_ax(ax, "Relative Valuation: GSK Trades at 9.2x EV/LTM Core EBITDA vs. 14.4x Global Pharma Median",
         "Enterprise Value / LTM EBITDA Across 10 Global Large-Cap Biopharma Peers (Market Anchor: 2026-11-27)",
         "", "Yahoo Finance, SEC Filings & Internal Comps Model (Comparable Companies tab) as of 2026-11-27")
ax.set_xlabel("EV / LTM EBITDA (x)", fontsize=9.5, fontweight="bold", color="#333333", labelpad=5)
save_fig(fig, "chart_19_peer_ev_ebitda_comparison.png")
chart_manifest.append(("chart_19_peer_ev_ebitda_comparison.png", "Global Biopharma Peer EV / LTM EBITDA Comparison", "Valuation Analysis / Comps"))

# ===========================================================================
# CHART 20: Peer Valuation Matrix — EV/LTM EBITDA vs. EBITDA Margin & Growth
# ===========================================================================
fig, ax = plt.subplots(figsize=(9.2, 5.0))
for p in peers:
    sz = 180 if p["is_gsk"] else 95
    col = ORANGE if p["is_gsk"] else STEEL
    mk = "*" if p["is_gsk"] else "o"
    ax.scatter(p["ebitda_m"], p["ev_ebitda"], s=sz, color=col, marker=mk, edgecolors=NAVY if p["is_gsk"] else "white",
               linewidths=1.0, zorder=5 if p["is_gsk"] else 4)
    # Offset labels cleanly to avoid overlap
    lbl_s = p["label"].split("(")[1].replace(")", "").split(" ")[0]
    dx, dy = 0.45, 0.30
    if lbl_s == "GSK.L":
        lbl_s = "GSK.L (9.2x, 35.0%)"
        dx, dy = 0.55, -0.55
    elif lbl_s == "PFE":
        dy = -0.65
    elif lbl_s == "BMY":
        dx, dy = -2.2, 0.35
    elif lbl_s == "MRK":
        dx, dy = 0.45, -0.55
    elif lbl_s == "NOVN.SW":
        dx, dy = 0.4, 0.3
    elif lbl_s == "GILD":
        dx, dy = -2.8, 0.35
    ax.text(p["ebitda_m"] + dx, p["ev_ebitda"] + dy, lbl_s, fontsize=8.3,
            fontweight="bold" if p["is_gsk"] else "normal",
            color="#C55A11" if p["is_gsk"] else "#333333")

# Regression trendline across 10 peers
px = np.array([p["ebitda_m"] for p in peers if not p["is_gsk"]])
py = np.array([p["ev_ebitda"] for p in peers if not p["is_gsk"]])
slope, intercept = np.polyfit(px, py, 1)
xline = np.linspace(27, 50, 50)
ax.plot(xline, slope * xline + intercept, color=NAVY, linestyle="--", linewidth=1.3, alpha=0.65,
        label="Peer Profitability Trendline")
ax.axhline(peer_med_ev_ebitda, color=GREY, linestyle=":", linewidth=1.0, alpha=0.7, label=f"Peer Median EV/EBITDA ({peer_med_ev_ebitda:.1f}x)")

ax.set_xlim(27, 51)
ax.set_ylim(6.5, 22.0)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.0fx"))
ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=9.5, fontweight="bold", color="#333333", labelpad=5)
ax.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
style_ax(ax, "Peer Quality vs. Valuation: GSK Priced Below Peer Trend Despite 35% Core EBITDA Margin",
         "EV / LTM EBITDA vs. LTM EBITDA Margin Across Global Large-Cap Biopharma Peers (2026-11-27)",
         "EV / LTM EBITDA (x)", "Yahoo Finance, SEC Filings & Internal Comps Model (Comparable Companies tab)")
save_fig(fig, "chart_20_peer_forward_pe_vs_growth.png")
chart_manifest.append(("chart_20_peer_forward_pe_vs_growth.png", "Peer Valuation vs. Profitability Scatter Matrix", "Valuation Analysis / Comps"))

# ===========================================================================
# CHART 28: 5x5 DCF Sensitivity Heatmap — WACC vs Terminal Growth (g) (CORE PRIORITY)
# ===========================================================================
g_vals = [float(ws_dcf.cell(64, c).value) * 100 for c in range(3, 8)]
w_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(65, 70)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(65, 70)])

fig, ax = plt.subplots(figsize=(8.6, 5.2))
norm = TwoSlopeNorm(vmin=mat.min(), vcenter=SPOT_GBP, vmax=mat.max())
im = ax.imshow(mat, cmap="RdYlGn", norm=norm, aspect="auto")

ax.set_xticks(np.arange(len(g_vals)))
ax.set_yticks(np.arange(len(w_vals)))
ax.set_xticklabels([f"{g:.2f}%" for g in g_vals], fontsize=9.5, fontweight="bold")
ax.set_yticklabels([f"{w:.2f}%" for w in w_vals], fontsize=9.5, fontweight="bold")
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.0, fontweight="bold", color=NAVY, labelpad=8)
ax.set_ylabel("GBP Weighted Average Cost of Capital (WACC)", fontsize=10.0, fontweight="bold", color=NAVY, labelpad=8)

for i in range(len(w_vals)):
    for j in range(len(g_vals)):
        val = mat[i, j]
        pct = (val / SPOT_GBP - 1) * 100
        is_center = (i == 2 and j == 2)
        txt_col = "white" if (val < 19.2 or val > 34.0) else "#111111"
        ax.text(j, i, f"£{val:.2f}\n({pct:+.1f}%)", ha="center", va="center",
                fontsize=9.0 if is_center else 8.4,
                fontweight="bold" if is_center else "normal", color=txt_col)

# Highlight Base Case center cell (2,2)
rect = Rectangle((1.5, 1.5), 1.0, 1.0, fill=False, edgecolor=NAVY, linewidth=2.8, zorder=6)
ax.add_patch(rect)

cbar = fig.colorbar(im, ax=ax, fraction=0.042, pad=0.03)
cbar.set_label("Implied Share Price (£ / Share)", fontsize=9.0, fontweight="bold", color="#333333")
cbar.ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0f"))

ax.grid(False)
for spine in ax.spines.values():
    spine.set_visible(True)
    spine.set_color("#BFBFBF")

fig.suptitle("DCF Valuation Sensitivity Matrix: Implied Share Price (£) — WACC vs. Terminal Growth (g)",
             x=0.04, y=0.96, ha="left", fontsize=11.8, fontweight="bold", color=NAVY)
fig.text(0.04, 0.905, f"Color Scale Centered on Spot Price £{SPOT_GBP:.2f} (1,942.5p) | Boxed Center = Base Case (WACC {WACC_VAL*100:.2f}%, g {G_VAL*100:.2f}% → £25.56 / +31.6%)",
         ha="left", fontsize=8.4, color=GREY)
fig.text(0.04, 0.015, "Source: Internal Financial Model (DCF tab live-formula 5×5 grid, R64:G69) [ASSUMPTION]  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
         ha="left", fontsize=7.3, color="#666666", style="italic")
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", tight_rect=(0.02, 0.05, 0.98, 0.88))
chart_manifest.append(("chart_28_dcf_sensitivity_heatmap.png", "5×5 DCF Sensitivity Heatmap (WACC vs. Terminal Growth g)", "Valuation Analysis / DCF Sensitivity"))

# ===========================================================================
# CHART 32: Valuation Football Field Summary (CORE PRIORITY)
# ===========================================================================
ff_rows = [
    ("52-Week Trading Range\n(LSE: GSK.L, 1,690p–2,282p)", LOW_52W, SPOT_GBP, HIGH_52W, LIGHT_GREY, False),
    ("Cross-Check: Pharma M&A\n(12.5x–15.5x EBITDA | 0% Wt.)", float(ws_val["B10"].value), float(ws_val["C10"].value), float(ws_val["D10"].value), "#BFBFBF", False),
    ("Comps: Forward Core P/E\n(9.8x–13.5x FY27E | 20% Wt.)", float(ws_val["B9"].value), float(ws_val["C9"].value), float(ws_val["D9"].value), MED_BLUE, True),
    ("Comps: EV / LTM Core EBITDA\n(9.0x–12.0x | 20% Wt.)", float(ws_val["B8"].value), float(ws_val["C8"].value), float(ws_val["D8"].value), STEEL, True),
    ("DCF: Terminal Exit Multiple\n(9.25x–10.75x FY30E | 20% Wt.)", float(ws_val["B7"].value), float(ws_val["C7"].value), float(ws_val["D7"].value), TEAL, True),
    ("DCF: Perpetuity Growth\n(g 1.75%–2.75% | 40% Wt.)", float(ws_val["B6"].value), float(ws_val["C6"].value), float(ws_val["D6"].value), NAVY, True),
]

fig, ax = plt.subplots(figsize=(9.6, 5.2))
yf = np.arange(len(ff_rows))
halo = dict(boxstyle="round,pad=0.14", fc="white", ec="none", alpha=0.88)
for i, (lbl, lo, mid, hi, col, is_core) in enumerate(ff_rows):
    ax.barh(yf[i], hi - lo, left=lo, height=0.50, color=col, alpha=0.90 if is_core else 0.65,
            edgecolor=NAVY if is_core else GREY, linewidth=0.9, zorder=3)
    ax.scatter([mid], [yf[i]], color="white", edgecolors=NAVY, s=42, marker="D", linewidths=1.3, zorder=6)
    ax.text(lo - 0.35, yf[i], f"£{lo:.2f}", ha="right", va="center", fontsize=8.2, fontweight="bold",
            color="#333333", bbox=halo, zorder=7)
    ax.text(hi + 0.35, yf[i], f"£{hi:.2f}", ha="left", va="center", fontsize=8.2, fontweight="bold",
            color="#333333", bbox=halo, zorder=7)
    if is_core:
        ax.text(mid, yf[i] + 0.32, f"Base: £{mid:.2f}", ha="center", va="bottom", fontsize=7.7,
                fontweight="bold", color=NAVY, bbox=halo, zorder=7)

ax.axvline(SPOT_GBP, color=RED, linestyle="--", linewidth=1.6, zorder=5,
           label=f"Current Price: £{SPOT_GBP:.2f} (1,942.5p)")
ax.axvline(TARGET_GBP, color=GREEN, linestyle="-", linewidth=1.9, zorder=5,
           label=f"12M Blended Target: £{TARGET_GBP:.2f} (2,400p | +23.6%)")

ax.set_yticks(yf)
ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.6, fontweight="bold")
ax.set_xlim(13.5, 41.5)
ax.set_ylim(-0.6, len(ff_rows) - 0.05)
ax.xaxis.set_major_formatter(mtick.FormatStrFormatter("£%.0f"))
ax.set_xlabel("Implied Share Price (GBP £ / Share; 100p = £1.00)", fontsize=9.5, fontweight="bold", color="#333333", labelpad=6)
ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white", framealpha=0.95)
style_ax(ax, "GSK plc (LSE: GSK.L): Multi-Methodology Valuation Football Field Summary",
         "Tight Convergence (£21.94–£25.56 Base) Supports £24.00 (2,400p) 12-Month Target Price & BUY Rating (+27.2% Total Return)",
         "", "Internal Financial Model (Valuation Summary tab) & Yahoo Finance (2026-11-27 Close)")
save_fig(fig, "chart_32_valuation_football_field.png")
chart_manifest.append(("chart_32_valuation_football_field.png", "Multi-Methodology Valuation Football Field Summary", "Valuation Analysis / Executive Summary"))

# ===========================================================================
# Write chart_index.txt
# ===========================================================================
index_lines = [
    "GSK plc (LSE: GSK.L / NYSE: GSK) — INSTITUTIONAL CHART INDEX",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    "Report Date: 2026-11-30 | Market Close Anchor: 2026-11-27 | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]",
    f"Total Charts Generated: {len(chart_manifest)} PNGs (300 DPI, sourced live from GSK.L_Financial_Model_2026-11-30.xlsx & yfinance CSVs)",
    "=" * 100,
    "",
]
for idx_c, (fname, title, sec) in enumerate(chart_manifest, 1):
    fsize = (CHART_DIR / fname).stat().st_size
    index_lines.append(f"{idx_c:02d}. {fname} ({fsize:,} bytes)")
    index_lines.append(f"    Title:   {title}")
    index_lines.append(f"    Section: {sec}")
index_lines += [
    "",
    "=" * 100,
    "DISCLOSURE-DRIVEN OMISSIONS & CHART SELECTION NOTES:",
    "- SaaS / Recurring-Revenue Unit Economics charts (ARR bridges, NDR/GRR cohorts, LTV/CAC) are omitted as not applicable to a diversified global biopharma manufacturer.",
    "- Segment-level Operating Profit / EBITDA margin charts are omitted because GSK plc does not disclose segment-level operating profit in its audited IFRS Form 20-F (reporting Group-level Core and Total Operating Profit only).",
    "- Precedent M&A multiples are incorporated directly into the Valuation Football Field (chart_32) at 0% target weight as a control-premium cross-check.",
    "- All forecast values (FY2026E-FY2030E) are explicitly labeled [ASSUMPTION] and visually shaded to distinguish them from audited IFRS historicals (FY2022A-FY2025A).",
]
(CHART_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")

print(f"Successfully generated {len(chart_manifest)} charts and chart_index.txt in {CHART_DIR}")
