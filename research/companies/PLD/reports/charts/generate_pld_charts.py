#!/usr/bin/env python3
"""
Task 4 — Publication-Grade 300 DPI Chart Generator for Prologis, Inc. (NYSE: PLD)
Reads all financial & valuation data directly from the LibreOffice-recalculated
PLD_Financial_Model_2026-11-28.xlsx (data_only=True) and Yahoo Finance CSVs.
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
import seaborn as sns

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/PLD")
MODEL_PATH = ROOT / "models" / "PLD_Financial_Model_2026-11-28.xlsx"
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Global Institutional Styling
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": "#333333",
    "ytick.color": "#333333",
    "text.color": "#1A1A1A",
    "figure.dpi": 300,
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.15,
})

NAVY   = "#1F4E79"
BLUE   = "#2E75B6"
LTBLUE = "#5B9BD5"
PALE   = "#BDD7EE"
TEAL   = "#1B7A6E"
AMBER  = "#D97706"
RED    = "#C0392B"
SLATE  = "#595959"
GREY   = "#A6A6A6"
GREEN  = "#2E7D32"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_sc   = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]

def row_vals(ws, row, cols):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

# Standard annual columns (skipping LTM col 6 for clean annual trends: FY22A, FY23A, FY24A, FY25A, FY26E..FY30E)
ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11]
ANN_LABELS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
GEO_COLS = [3, 4, 5, 7, 8, 9, 10, 11]
GEO_LABELS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

CUR_PX = float(ws_wacc["B6"].value)
TGT_PX = float(ws_val["B27"].value)
WACC_VAL = float(ws_wacc["B24"].value)

def add_footer(fig, src: str):
    fig.text(0.01, -0.03, f"Source: {src}", fontsize=7.5, style="italic", color=SLATE, ha="left")

def save(fig, fname: str, title: str, src: str):
    add_footer(fig, src)
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    chart_manifest.append((fname, title, src))
    print(f"Generated {fname}")

chart_manifest = []

# ==============================================================================
# CHART 01: 2-Year Stock Price Performance vs. S&P 500
# ==============================================================================
pld_df = pd.read_csv(DATA_DIR / "pld_history_2y.csv", index_col=0)
spx_df = pd.read_csv(DATA_DIR / "sp500_history_2y.csv", index_col=0)
pld_df.index = pd.to_datetime(pld_df.index, utc=True).tz_localize(None)
spx_df.index = pd.to_datetime(spx_df.index, utc=True).tz_localize(None)
mkt = pd.DataFrame({"PLD": pld_df["Close"], "SPX": spx_df["Close"]}).dropna()
mkt["SPX_rebased"] = mkt["SPX"] / mkt["SPX"].iloc[0] * mkt["PLD"].iloc[0]

fig, ax = plt.subplots(figsize=(8.0, 4.2))
ax.plot(mkt.index, mkt["PLD"], color=NAVY, lw=2.0, label=f"Prologis (PLD) — Close ${CUR_PX:.2f}")
ax.plot(mkt.index, mkt["SPX_rebased"], color=GREY, lw=1.4, ls="--", label="S&P 500 (Rebased to PLD)")
ax.axhline(TGT_PX, color=TEAL, lw=1.3, ls=":", label=f"12M Target Price: ${TGT_PX:.2f} (+{(TGT_PX/CUR_PX-1)*100:.1f}%)")
ax.axhline(115.0, color=AMBER, lw=1.1, ls="-.", label="Target Asymmetric Entry Zone ($115.00)")
ax.fill_between(mkt.index, mkt["PLD"].min()*0.95, mkt["PLD"], color=PALE, alpha=0.22)
ax.set_title("Prologis, Inc. (NYSE: PLD) — 2-Year Share Price Performance vs. S&P 500", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax.set_ylim(mkt["PLD"].min()*0.90, max(mkt["PLD"].max(), mkt["SPX_rebased"].max(), TGT_PX)*1.08)
ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white", framealpha=0.92)
ax.annotate(f"Nov 27, 2026:\n${CUR_PX:.2f}", xy=(mkt.index[-1], CUR_PX), xytext=(-72, 18),
            textcoords="offset points", fontsize=8, fontweight="bold", color=NAVY,
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
            bbox=dict(boxstyle="round,pad=0.25", fc="#EEF4FA", ec=NAVY, lw=0.7))
save(fig, "chart_01_stock_price_performance.png", "2-Year Share Price Performance vs. S&P 500", "Yahoo Finance / NYSE daily closing prices through November 27, 2026; internal draft model.")

# ==============================================================================
# CHART 02: Consolidated Total Revenue & YoY Growth %
# ==============================================================================
rev_tot = row_vals(ws_rev, 12, ANN_COLS)
rev_g   = [0.0] + [(rev_tot[i]/rev_tot[i-1]-1)*100 for i in range(1, len(rev_tot))]

fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
colors_bar = [NAVY]*4 + [BLUE]*5
bars = ax1.bar(ANN_LABELS, rev_tot, color=colors_bar, width=0.58, zorder=3, label="Consolidated Revenue ($M)")
ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
ax1.text(3.58, max(rev_tot)*1.03, "Forecast [ASSUMPTION] →", fontsize=8, color=SLATE, style="italic")
for b, v in zip(bars, rev_tot):
    ax1.text(b.get_x()+b.get_width()/2, v+220, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
ax1.set_ylabel("Revenue ($ Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_ylim(0, max(rev_tot)*1.18)

ax2 = ax1.twinx()
ax2.plot(ANN_LABELS[1:], rev_g[1:], color=AMBER, marker="o", lw=2.0, ms=5.5, label="YoY Growth (%)", zorder=4)
for x, g in zip(ANN_LABELS[1:], rev_g[1:]):
    ax2.annotate(f"{g:.1f}%", (x, g), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=7.5, fontweight="bold", color=AMBER)
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
ax2.set_ylim(-5, max(rev_g[1:])*1.32)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)

ax1.set_title("Consolidated Total Revenue & YoY Growth Trajectory (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8, frameon=True)
save(fig, "chart_02_revenue_and_growth.png", "Consolidated Total Revenue & YoY Growth (FY22A–FY30E)", "Prologis FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

# ==============================================================================
# CHART 03 (PRIORITY): Revenue by Segment — Stacked Area
# ==============================================================================
rent_v = row_vals(ws_rev, 7, ANN_COLS)
sc_v   = row_vals(ws_rev, 11, ANN_COLS)
devm_v = row_vals(ws_rev, 8, ANN_COLS)

fig, ax = plt.subplots(figsize=(8.0, 4.2))
x_idx = np.arange(len(ANN_LABELS))
ax.stackplot(x_idx, rent_v, sc_v, devm_v,
             labels=["Rental Revenues (Real Estate)", "Strategic Capital Revenues (Fees + Promotes)", "Development Mgmt & Other (incl. Essentials)"],
             colors=[NAVY, TEAL, AMBER], alpha=0.88)
ax.axvline(3.5, color="white", ls="--", lw=1.4)
ax.text(3.6, max(rev_tot)*0.93, "Forecast →", fontsize=8, color="#222222", fontweight="bold", bbox=dict(fc="white", ec="none", alpha=0.75, pad=1.5))
ax.set_xticks(x_idx)
ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Consolidated Revenue ($ Millions)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylim(0, max(rev_tot)*1.14)
ax.set_title("Consolidated Revenue Mix by Reportable Segment (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8, frameon=True)
save(fig, "chart_03_revenue_by_product_stacked_area.png", "Consolidated Revenue by Segment (Stacked Area, FY22A–FY30E)", "Prologis FY2025 Form 10-K Note 18, Q3 2026 Form 10-Q Note 11, internal draft model [ASSUMPTION].")

# ==============================================================================
# CHART 04 (PRIORITY): Consolidated Revenue by Geography — Stacked Bar
# ==============================================================================
us_v  = row_vals(ws_rev, 19, GEO_COLS)
oa_v  = row_vals(ws_rev, 20, GEO_COLS)
eu_v  = row_vals(ws_rev, 21, GEO_COLS)
as_v  = row_vals(ws_rev, 22, GEO_COLS)

fig, ax = plt.subplots(figsize=(8.0, 4.2))
x_g = np.arange(len(GEO_LABELS))
w = 0.56
ax.bar(x_g, us_v, width=w, color=NAVY, label="United States (89%–92% Consol.)")
ax.bar(x_g, eu_v, width=w, bottom=us_v, color=TEAL, label="Europe (Standalone ex-SEGRO)")
b2 = np.array(us_v) + np.array(eu_v)
ax.bar(x_g, oa_v, width=w, bottom=b2, color=LTBLUE, label="Other Americas (Mexico/Brazil)")
b3 = b2 + np.array(oa_v)
ax.bar(x_g, as_v, width=w, bottom=b3, color=AMBER, label="Asia (Japan/China)")
ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
for i, tot in enumerate(b3 + np.array(as_v)):
    ax.text(i, tot + 200, f"${tot/1000:.2f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
ax.set_xticks(x_g)
ax.set_xticklabels(GEO_LABELS)
ax.set_ylabel("Consolidated Revenue ($ Millions)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylim(0, max(b3 + np.array(as_v))*1.16)
ax.set_title("Consolidated Revenue by Geography (FY2023A–FY2030E, Excl. Unconsolidated JVs)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8, frameon=True, ncol=2)
save(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Consolidated Revenue by Geography (Stacked Bar, FY23A–FY30E)", "Prologis FY2025 Form 10-K Note 18, Q3 2026 Form 10-Q Note 11 (FY22A not disclosed in 3Y table), draft model [ASSUMPTION].")

# ==============================================================================
# CHART 05: Unconsolidated Co-Investment Ventures Footprint & Gross Book Value
# ==============================================================================
ventures = ["PELF\n(Europe)", "USLF\n(U.S.)", "PELP\n(Europe)", "NPR\n(Japan)", "FIBRA\n(Mexico)", "China\nFunds/REIT", "Brazil &\nOther"]
gbv_b    = [22.12, 16.21, 8.21, 6.20, 5.37, 3.00, 1.57]
msf_v    = [174, 139, 64, 45, 66, 53, 23]
own_pct  = ["26.4%", "31.9%", "50.0%", "15.3%", "34.6%", "15–21%", "20.0%"]

fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
bars = ax1.bar(ventures, gbv_b, color=NAVY, width=0.55, label="Gross Book Value ($B)")
for b, v, op in zip(bars, gbv_b, own_pct):
    ax1.text(b.get_x()+b.get_width()/2, v+0.45, f"${v:.1f}B\n({op})", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
ax1.set_ylabel("Gross Book Value ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 26.5)

ax2 = ax1.twinx()
ax2.plot(ventures, msf_v, color=TEAL, marker="s", lw=2.0, ms=6, label="Operating Area (MSF)")
ax2.set_ylabel("Operating Square Feet (MSF)", fontsize=9.5, fontweight="bold", color=TEAL)
ax2.set_ylim(0, 210)
ax2.grid(False)
ax1.set_title("Unconsolidated Co-Investment Ventures: $62.7B GBV & 564 MSF Across 4 Continents (FY2025)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper right", fontsize=8, frameon=True)
save(fig, "chart_05_portfolio_footprint_by_region.png", "Unconsolidated Co-Investment Ventures Footprint & GBV (FY2025)", "Prologis FY2025 Form 10-K (filed Feb 13, 2026), Item 2 & Note 4; ownership % shown in parentheses.")

# ==============================================================================
# CHART 06: Top 10 Customers Diversification (% of NER)
# ==============================================================================
custs = ["Amazon", "Home Depot", "FedEx", "UPS", "Walmart", "GXO Logistics", "Geodis", "PepsiCo", "DHL", "Lululemon"]
c_ner = [6.3, 2.8, 1.8, 1.0, 0.8, 0.8, 0.7, 0.7, 0.7, 0.7]
om_ner= [5.3, 1.8, 1.4, 0.9, 0.7, 0.9, 1.0, 0.5, 1.2, 0.4]

fig, ax = plt.subplots(figsize=(8.0, 4.3))
y_pos = np.arange(len(custs))[::-1]
h = 0.36
ax.barh(y_pos + h/2, c_ner, height=h, color=NAVY, label="Consolidated % of NER (Top 10 = 16.3%)")
ax.barh(y_pos - h/2, om_ner, height=h, color=LTBLUE, label="Owned & Managed % of NER (Top 10 = 15.2%)")
for yp, v1, v2 in zip(y_pos, c_ner, om_ner):
    ax.text(v1+0.12, yp+h/2, f"{v1:.1f}%", va="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.text(v2+0.12, yp-h/2, f"{v2:.1f}%", va="center", fontsize=7.5, color=BLUE)
ax.set_yticks(y_pos)
ax.set_yticklabels(custs, fontsize=8.5, fontweight="bold")
ax.set_xlabel("Share of Net Effective Rent (%)", fontsize=9.5, fontweight="bold")
ax.set_xlim(0, 7.6)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Top 10 Customers: Low Tenant Concentration Across ~6,700 Global Accounts (FY2025)", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8, frameon=True)
save(fig, "chart_06_top_customers_diversification.png", "Top 10 Customers Share of Net Effective Rent (FY2025)", "Prologis FY2025 Form 10-K (filed Feb 13, 2026), Item 2. Top 25 = 23.7% Consol. / 21.6% O&M.")

# ==============================================================================
# CHART 07: Consolidated Lease Expiration Schedule & Expiring Rent Ladder
# ==============================================================================
exp_yrs = ["2026", "2027", "2028", "2029", "2030", "2031", "2032", "2033", "2034", "2035", "Thereafter"]
exp_pct = [9.6, 14.9, 14.4, 13.7, 13.3, 8.8, 5.9, 5.0, 3.1, 4.5, 6.8]
exp_psf = [7.70, 8.21, 9.17, 9.55, 10.03, 9.37, 9.05, 9.79, 10.59, 12.75, 11.97]

fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
bars = ax1.bar(exp_yrs, exp_pct, color=BLUE, width=0.58, label="% of Consolidated NER Expiring")
for b, v in zip(bars, exp_pct):
    ax1.text(b.get_x()+b.get_width()/2, v+0.3, f"{v:.1f}%", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=NAVY)
ax1.set_ylabel("% of Consolidated NER", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 18.5)
ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

ax2 = ax1.twinx()
ax2.plot(exp_yrs, exp_psf, color=AMBER, marker="o", lw=2.0, ms=5.5, label="Expiring In-Place NER ($/sq ft)")
ax2.set_ylabel("Expiring In-Place Rent ($/sq ft)", fontsize=9.5, fontweight="bold", color=AMBER)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
ax2.set_ylim(6.0, 14.5)
ax2.grid(False)
ax1.set_title("Consolidated Lease Expiration Ladder & Embedded Rent Mark-to-Market Runway", fontsize=11, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper right", fontsize=8, frameon=True)
save(fig, "chart_07_lease_expiration_ladder.png", "Consolidated Lease Expiration Schedule & Expiring Rent ($/sq ft)", "Prologis FY2025 Form 10-K (filed Feb 13, 2026); weighted avg consolidated in-place NER $9.34/sq ft.")

# ==============================================================================
# CHART 08: Data Center Power Pipeline Growth & Q3 2026 Composition
# ==============================================================================
dc_gw = row_vals(ws_rev, 36, ANN_COLS)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 4.0), gridspec_kw={"width_ratios": [2.2, 1.1]})
bar_c = [NAVY]*4 + [TEAL]*5
bars = ax1.bar(ANN_LABELS, dc_gw, color=bar_c, width=0.58)
ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
for b, v in zip(bars, dc_gw):
    ax1.text(b.get_x()+b.get_width()/2, v+0.2, f"{v:.1f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
ax1.set_title("Global Data Center Power Pipeline (GW)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylabel("Power Capacity (Gigawatts)", fontsize=9, fontweight="bold")
ax1.set_ylim(0, 10.8)
ax1.tick_params(axis="x", labelsize=8, rotation=30)

# Right panel: Q3 2026 Breakdown (1.7 GW Secured vs 4.1 GW Advanced)
sizes = [1.7, 4.1]
labels_pie = ["Secured Power\n1.7 GW (29%)", "Advanced Stages\n4.1 GW (71%)"]
ax2.pie(sizes, labels=labels_pie, colors=[NAVY, TEAL], startangle=90, textprops={"fontsize": 8, "fontweight": "bold"}, wedgeprops={"edgecolor": "white", "linewidth": 1.5})
ax2.set_title("Q3 2026: 5.8 GW Pipeline\n($2.59B Active Dev, 100% Leased)", fontsize=9.5, fontweight="bold", color=NAVY)
fig.suptitle("Prologis Digital Infrastructure: Multi-Gigawatt Data Center Conversion Engine", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
save(fig, "chart_08_data_center_pipeline.png", "Data Center Power Pipeline Growth & Q3 2026 Breakdown", "Prologis FY2025 Release (5.7 GW), Q3 2026 Supplemental (5.8 GW; 1.7 GW secured), draft projections [ASSUMPTION].")

# ==============================================================================
# CHART 10: Consolidated Real Estate NOI, Strategic Capital NOI & RE Margin
# ==============================================================================
re_noi = row_vals(ws_is, 37, ANN_COLS)
sc_noi = row_vals(ws_is, 39, ANN_COLS)
re_mgn = [v*100 for v in row_vals(ws_is, 38, ANN_COLS)]

fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
x = np.arange(len(ANN_LABELS))
ax1.bar(x, re_noi, width=0.56, color=NAVY, label="Real Estate Segment NOI ($M)")
ax1.bar(x, sc_noi, width=0.56, bottom=re_noi, color=TEAL, label="Strategic Capital Segment NOI ($M)")
ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("Segment NOI ($ Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_ylim(0, (max(re_noi)+max(sc_noi))*1.22)

ax2 = ax1.twinx()
ax2.plot(x, re_mgn, color=AMBER, marker="o", lw=2.0, ms=5.5, label="Real Estate NOI Margin (%)")
for i, m in enumerate(re_mgn):
    ax2.annotate(f"{m:.1f}%", (i, m), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=7.2, fontweight="bold", color=AMBER)
ax2.set_ylabel("Real Estate NOI Margin (%)", fontsize=9.5, fontweight="bold", color=AMBER)
ax2.set_ylim(68, 82)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("Consolidated Segment NOI & Triple-Net Operating Margin Stability (FY2022A–FY2030E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8, frameon=True)
save(fig, "chart_10_noi_and_margins.png", "Segment NOI & Real Estate NOI Margin (FY22A–FY30E)", "Prologis FY2025 Form 10-K Note 18, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

# ==============================================================================
# CHART 11: Consolidated GAAP EBITDA vs. Prologis-Share Adjusted EBITDA
# ==============================================================================
gaap_eb = row_vals(ws_is, 41, ANN_COLS)
adj_eb  = row_vals(ws_is, 45, ANN_COLS)
adj_mgn = [v*100 for v in row_vals(ws_is, 46, ANN_COLS)]

fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
x = np.arange(len(ANN_LABELS))
w = 0.36
ax1.bar(x - w/2, gaap_eb, width=w, color=LTBLUE, label="Consolidated GAAP EBITDA ex-Gains ($M)")
ax1.bar(x + w/2, adj_eb, width=w, color=NAVY, label="Prologis-Share Adjusted EBITDA (Non-GAAP, $M)")
ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
for i, v in enumerate(adj_eb):
    ax1.text(i + w/2, v + 220, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=7.0, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("EBITDA ($ Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_ylim(0, max(adj_eb)*1.20)
ax1.set_title("GAAP EBITDA (Ex-Gains) vs. Prologis-Share Adjusted EBITDA (FY2022A–FY2030E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax1.legend(loc="upper left", fontsize=8, frameon=True)
save(fig, "chart_11_ebitda_comparison.png", "Consolidated GAAP EBITDA vs. Prologis-Share Adjusted EBITDA", "Prologis FY2023–FY2025 Earnings Releases, FY2025 10-K, internal draft model [ASSUMPTION].")

# ==============================================================================
# CHART 12: Core FFO/sh, AFFO/sh, GAAP Diluted EPS & Dividends/sh + Payout Ratio
# ==============================================================================
cffo_ps = row_vals(ws_is, 53, ANN_COLS)
affo_ps = row_vals(ws_is, 57, ANN_COLS)
eps_ps  = row_vals(ws_is, 34, ANN_COLS)
div_ps  = row_vals(ws_is, 58, ANN_COLS)
payout  = [v*100 for v in row_vals(ws_is, 59, ANN_COLS)]

fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
x = np.arange(len(ANN_LABELS))
w = 0.26
ax1.bar(x - w, cffo_ps, width=w, color=NAVY, label="Core FFO / sh (Non-GAAP)")
ax1.bar(x,     affo_ps, width=w, color=TEAL, label="AFFO / sh (Non-GAAP)")
ax1.bar(x + w, div_ps,  width=w, color=LTBLUE, label="Dividends / sh")
ax1.plot(x, eps_ps, color=AMBER, marker="D", lw=1.8, ms=4.5, ls="--", label="GAAP Diluted EPS ($/sh)", zorder=5)
ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
for i, v in enumerate(cffo_ps):
    ax1.text(i - w, v + 0.14, f"${v:.2f}", ha="center", va="bottom", fontsize=6.8, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("Per Diluted Share ($/sh)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
ax1.set_ylim(0, max(cffo_ps)*1.24)
ax1.set_title("Per-Share Earnings Power: Core FFO, AFFO, GAAP EPS & Dividends (FY2022A–FY2030E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax1.legend(loc="upper left", fontsize=7.8, frameon=True, ncol=2)
save(fig, "chart_12_core_ffo_affo_dividends.png", "Core FFO, AFFO, GAAP EPS & Dividends per Share (FY22A–FY30E)", "Prologis Earnings Releases (FY22–FY25, Q3 2026 Guidance $6.25–$6.29), internal draft model [ASSUMPTION].")

# ==============================================================================
# CHART 13: 4-Panel REIT Operating KPIs Dashboard
# ==============================================================================
occ_v  = [v*100 for v in row_vals(ws_rev, 32, ANN_COLS)]
ss_v   = [v*100 for v in row_vals(ws_rev, 33, ANN_COLS)]
rc_v   = [v*100 for v in row_vals(ws_rev, 34, ANN_COLS)]
mtm_v  = [v*100 for v in row_vals(ws_rev, 35, ANN_COLS)]

fig, axes = plt.subplots(2, 2, figsize=(8.4, 5.2))
panels = [
    (axes[0,0], occ_v, "O&M Period-End Occupancy (%)", NAVY, (93, 99.5)),
    (axes[0,1], ss_v,  "Cash Same-Store NOI Growth (%)", TEAL, (0, 11.5)),
    (axes[1,0], rc_v,  "Net Effective Rent Change on Rollover (%)", BLUE, (0, 88)),
    (axes[1,1], mtm_v, "Remaining Lease Mark-to-Market (% NER)", AMBER, (0, 78)),
]
for ax, vals, title, col, ylim in panels:
    ax.plot(ANN_LABELS, vals, color=col, marker="o", lw=2.0, ms=4.5)
    ax.fill_between(range(len(ANN_LABELS)), ylim[0], vals, color=col, alpha=0.12)
    ax.axvline(3.5, color=SLATE, ls="--", lw=0.9)
    for i, v in enumerate(vals):
        if i in (0, 1, 3, 4, 6, 8):
            ax.annotate(f"{v:.1f}%", (i, v), textcoords="offset points", xytext=(0, 5), ha="center", fontsize=6.8, fontweight="bold", color=col)
    ax.set_title(title, fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(*ylim)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.tick_params(axis="x", labelsize=7.2, rotation=35)
fig.suptitle("Prologis Core Operating KPIs Dashboard (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
fig.tight_layout(rect=[0, 0.02, 1, 0.96])
save(fig, "chart_13_operating_kpis_dashboard.png", "REIT Operating KPIs Dashboard (Occupancy, SSNOI, Rent Spreads, MTM)", "Prologis FY2022–FY2025 Releases, Q3 2026 10-Q/Release, internal draft model [ASSUMPTION].")

# ==============================================================================
# CHART 14: Operating Cash Flow, Recurring CapEx & Levered Operating FCF
# ==============================================================================
cfo_v  = row_vals(ws_cf, 12, ANN_COLS)
rcap_v = [-(ws_cf.cell(16, c).value + ws_cf.cell(17, c).value) for c in ANN_COLS]
lfcf_v = row_vals(ws_cf, 22, ANN_COLS)

fig, ax = plt.subplots(figsize=(8.0, 4.2))
x = np.arange(len(ANN_LABELS))
w = 0.28
ax.bar(x - w, cfo_v,  width=w, color=NAVY, label="Cash from Operations (CFO)")
ax.bar(x,     lfcf_v, width=w, color=TEAL, label="Levered Operating FCF (CFO - Rec. CapEx)")
ax.bar(x + w, rcap_v, width=w, color=AMBER, label="Recurring CapEx (Prop Imp + Turnover)")
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
for i, v in enumerate(lfcf_v):
    ax.text(i, v + 140, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=7.0, fontweight="bold", color=TEAL)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("USD Millions", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylim(0, max(cfo_v)*1.20)
ax.set_title("Cash Flow Generation: CFO, Recurring Maintenance CapEx & Operating FCF (FY22A–FY30E)", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8, frameon=True)
save(fig, "chart_14_fcf_and_capital_deployment.png", "CFO, Recurring CapEx & Levered Operating FCF (FY22A–FY30E)", "Prologis FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

# ==============================================================================
# CHART 15: Balance Sheet Leverage & Debt Maturity Profile
# ==============================================================================
debt_v = row_vals(ws_bs, 16, ANN_COLS)
nd_v   = row_vals(ws_bs, 35, ANN_COLS)
lev_v  = row_vals(ws_bs, 36, ANN_COLS)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1), gridspec_kw={"width_ratios": [1.55, 1.0]})
x = np.arange(len(ANN_LABELS))
ax1.bar(x, nd_v, width=0.56, color=NAVY, label="Net Debt ($M)")
ax1.axvline(3.5, color=SLATE, ls="--", lw=0.9)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=7.5, rotation=35)
ax1.set_ylabel("Net Debt ($M)", fontsize=9, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_ylim(0, max(nd_v)*1.25)

ax1b = ax1.twinx()
ax1b.plot(x, lev_v, color=AMBER, marker="o", lw=2.0, ms=4.5, label="Net Debt / Adj. EBITDA (x)")
ax1b.set_ylabel("Net Debt / Adj. EBITDA (x)", fontsize=9, fontweight="bold", color=AMBER)
ax1b.set_ylim(2.5, 5.5)
ax1b.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
ax1b.grid(False)
ax1.set_title("Net Debt & Leverage Ratio (A2/A Rated)", fontsize=10, fontweight="bold", color=NAVY)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax1b.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=7.2, frameon=True)

# Right panel: Debt Maturity Schedule (FY2025 10-K XBRL exact)
mat_yrs = ["2026", "2027", "2028", "2029", "2030", "2031+"]
mat_amt = [1.91, 2.09, 2.71, 3.43, 2.88, 22.55]
bars2 = ax2.bar(mat_yrs, mat_amt, color=[AMBER, BLUE, BLUE, BLUE, BLUE, NAVY], width=0.58)
for b, v in zip(bars2, mat_amt):
    ax2.text(b.get_x()+b.get_width()/2, v+0.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.2, fontweight="bold")
ax2.set_title("Principal Debt Maturities ($B, 7.9Y WAM)", fontsize=10, fontweight="bold", color=NAVY)
ax2.set_ylabel("Principal ($ Billions)", fontsize=9, fontweight="bold")
ax2.set_ylim(0, 26.5)
ax2.tick_params(axis="x", labelsize=8)
fig.suptitle("Fortress Balance Sheet: Conservative Leverage & Well-Laddered 3.2% Debt Stack", fontsize=11.2, fontweight="bold", color=NAVY, y=1.02)
fig.tight_layout()
save(fig, "chart_15_balance_sheet_leverage.png", "Balance Sheet Leverage Trajectory & Debt Maturity Ladder", "Prologis FY2025 Form 10-K (XBRL maturities), Q3 2026 10-Q (3.2% rate, 7.9Y term), draft model [ASSUMPTION].")

# ==============================================================================
# CHART 16: Bear / Base / Bull Scenario Comparison
# ==============================================================================
sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
sc_tgt   = [float(ws_val["B24"].value), float(ws_val["C24"].value), float(ws_val["D24"].value)]
sc_ffo30 = [float(ws_sc["D35"].value), float(ws_sc["D36"].value), float(ws_sc["D37"].value)]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 4.0))
c_sc = [RED, NAVY, TEAL]
b1 = ax1.bar(sc_names, sc_tgt, color=c_sc, width=0.52)
ax1.axhline(CUR_PX, color=AMBER, ls="--", lw=1.5, label=f"Current Price (${CUR_PX:.2f})")
for b, v in zip(b1, sc_tgt):
    up = (v/CUR_PX - 1)*100
    ax1.text(b.get_x()+b.get_width()/2, v+2.5, f"${v:.2f}\n({up:+.1f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
ax1.set_title("12-Month Implied Target Price ($/sh)", fontsize=10, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax1.set_ylim(0, 178)
ax1.legend(loc="upper left", fontsize=8)

b2 = ax2.bar(sc_names, sc_ffo30, color=c_sc, width=0.52)
for b, v in zip(b2, sc_ffo30):
    ax2.text(b.get_x()+b.get_width()/2, v+0.18, f"${v:.2f}/sh", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
ax2.set_title("Projected FY2030E Core FFO per Share ($/sh)", fontsize=10, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
ax2.set_ylim(0, 10.6)
fig.suptitle("Bear / Base / Bull Scenario Analysis (Prob-Weighted Expected Value: $134.50/sh)", fontsize=11.2, fontweight="bold", color=NAVY, y=1.02)
fig.tight_layout()
save(fig, "chart_16_scenario_comparison.png", "Bear / Base / Bull Scenario Target Price & FY30E Core FFO", "Internal draft financial model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

# ==============================================================================
# CHART 24: Comparable REITs — P/NTM Core FFO & EV/NTM EBITDA Benchmarking
# ==============================================================================
comp_rows = list(range(6, 15)) # 8 peers + PLD (row 14)
tks = [ws_comp.cell(r, 2).value for r in comp_rows]
p_ffo_ntm = [float(ws_comp.cell(r, 13).value) for r in comp_rows]
ev_eb_ntm = [float(ws_comp.cell(r, 15).value) for r in comp_rows]
med_pffo = float(ws_comp.cell(19, 13).value)
med_eveb = float(ws_comp.cell(19, 15).value)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.5, 4.3))
# Sort Panel 1 by P/NTM FFO
ord1 = np.argsort(p_ffo_ntm)
t1 = [tks[i] for i in ord1]
v1 = [p_ffo_ntm[i] for i in ord1]
c1 = [AMBER if t == "PLD" else NAVY for t in t1]
ax1.barh(t1, v1, color=c1, height=0.62)
ax1.axvline(med_pffo, color=TEAL, ls="--", lw=1.4, label=f"8-Peer Median: {med_pffo:.1f}x")
for i, v in enumerate(v1):
    ax1.text(v+0.3, i, f"{v:.1f}x", va="center", fontsize=7.8, fontweight="bold")
ax1.set_xlim(0, max(v1)*1.22)
ax1.set_title("Price / NTM Core FFO (x)", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="lower right", fontsize=7.8)

ord2 = np.argsort(ev_eb_ntm)
t2 = [tks[i] for i in ord2]
v2 = [ev_eb_ntm[i] for i in ord2]
c2 = [AMBER if t == "PLD" else BLUE for t in t2]
ax2.barh(t2, v2, color=c2, height=0.62)
ax2.axvline(med_eveb, color=TEAL, ls="--", lw=1.4, label=f"8-Peer Median: {med_eveb:.1f}x")
for i, v in enumerate(v2):
    ax2.text(v+0.35, i, f"{v:.1f}x", va="center", fontsize=7.8, fontweight="bold")
ax2.set_xlim(0, max(v2)*1.22)
ax2.set_title("EV / NTM Adjusted EBITDA (x)", fontsize=10, fontweight="bold", color=NAVY)
ax2.legend(loc="lower right", fontsize=7.8)

fig.suptitle("Comparable Public REIT Valuation Multiples — PLD Highlighted in Amber (Nov 27, 2026)", fontsize=11, fontweight="bold", color=NAVY, y=1.02)
fig.tight_layout()
save(fig, "chart_24_peer_comps_multiples.png", "Peer Benchmarking: P/NTM Core FFO & EV/NTM EBITDA", "Yahoo Finance (Nov 27, 2026), Q3 2026 peer earnings releases, internal draft model [ASSUMPTION].")

# ==============================================================================
# CHART 28 (PRIORITY): 2-Way DCF Sensitivity Heatmap (Float Formatting!)
# ==============================================================================
g_axes = [float(ws_dcf.cell(43, c).value)*100 for c in range(2, 7)]
w_axes = [float(ws_dcf.cell(r, 1).value)*100 for r in range(44, 49)]
grid_px = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(44, 49)])

fig, ax = plt.subplots(figsize=(7.6, 4.4))
sns.heatmap(
    grid_px, annot=True, fmt=".2f", cmap="RdYlGn", center=CUR_PX,
    xticklabels=[f"{g:.2f}%" for g in g_axes],
    yticklabels=[f"{w:.2f}%" for w in w_axes],
    linewidths=0.8, linecolor="white",
    cbar_kws={"label": "Implied Share Price (USD)", "format": "$%.0f"},
    annot_kws={"size": 9.5, "weight": "bold"},
    ax=ax
)
# Prefix $ on annotations and highlight center Base Case cell (row 2, col 2)
for t in ax.texts:
    t.set_text("$" + t.get_text())
from matplotlib.patches import Rectangle
ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
ax.set_title(f"DCF Perpetuity Sensitivity Matrix ($/sh) — Base Case Boxed (${grid_px[2,2]:.2f} @ {WACC_VAL*100:.2f}% WACC, 3.00% g)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
save(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate)", "Internal draft model (DCF tab, live SUMPRODUCT sensitivity grid, conservative BS JV book-value bridge) [ASSUMPTION].")

# ==============================================================================
# CHART 32 (PRIORITY): Valuation Football Field
# ==============================================================================
methods = [
    "DCF — Perpetuity Growth\n(15% Weight)",
    "DCF — Exit Multiple (18.0x)\n(10% Weight)",
    "P / FY27E Core FFO (18–22x)\n(30% Weight)",
    "EV / FY27E Adj. EBITDA\n(25% Weight)",
    "Private-Market NAV (4.75–5.75%)\n(20% Weight)",
    "Memo: P / FY27E AFFO\n(0% Cross-Check)",
    "52-Week Trading Range\n(Market Reference)",
]
lows  = [float(ws_val.cell(r, 2).value) for r in range(18, 24)] + [122.15]
bases = [float(ws_val.cell(r, 3).value) for r in range(18, 24)] + [CUR_PX]
highs = [float(ws_val.cell(r, 4).value) for r in range(18, 24)] + [152.14]

fig, ax = plt.subplots(figsize=(8.2, 4.8))
y_idx = np.arange(len(methods))[::-1]
bar_colors = [BLUE, BLUE, NAVY, TEAL, GREEN, SLATE, GREY]
for yp, lo, ba, hi, col in zip(y_idx, lows, bases, highs, bar_colors):
    ax.barh(yp, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor=NAVY, lw=0.6)
    ax.plot(ba, yp, marker="D", color="white", markeredgecolor=NAVY, ms=6.5, zorder=5)
    ax.text(lo - 1.2, yp, f"${lo:.0f}", va="center", ha="right", fontsize=8, fontweight="bold", color="#333333")
    ax.text(hi + 1.2, yp, f"${hi:.0f}", va="center", ha="left", fontsize=8, fontweight="bold", color="#333333")
    ax.text(ba, yp + 0.31, f"${ba:.2f}", va="bottom", ha="center", fontsize=7.2, fontweight="bold", color=NAVY)

ax.axvline(CUR_PX, color=AMBER, ls="--", lw=1.8, label=f"Current Price: ${CUR_PX:.2f} (Nov 27, 2026)", zorder=4)
ax.axvline(TGT_PX, color=RED, ls="-", lw=2.0, label=f"12M Blended Target: ${TGT_PX:.2f} (+{(TGT_PX/CUR_PX-1)*100:.1f}% | HOLD)", zorder=4)
ax.set_yticks(y_idx)
ax.set_yticklabels(methods, fontsize=8.3, fontweight="bold")
ax.set_xlabel("Implied Equity Value per Share (USD)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax.set_xlim(90, 175)
ax.set_ylim(-0.6, len(methods) - 0.1)
ax.set_title("Prologis, Inc. (NYSE: PLD) — Valuation Football Field & 12-Month Target Price ($134.00)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8.2, frameon=True, facecolor="white")
save(fig, "chart_32_valuation_football_field.png", "Valuation Football Field (Multi-Methodology Range & Target Price)", "Internal draft model (Valuation Summary tab), Yahoo Finance 52-week range ($122.15–$152.14) [ASSUMPTION].")

# ==============================================================================
# Write chart_index.txt
# ==============================================================================
idx_lines = [
    "PROLOGIS, INC. (NYSE: PLD) — CHART INDEX (TASK 4)",
    "Generated: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    f"Total Charts Generated: {len(chart_manifest)}",
    "=" * 95,
]
for i, (fn, title, src) in enumerate(chart_manifest, 1):
    idx_lines.append(f"Figure {i:2d} | {fn}")
    idx_lines.append(f"          Title : {title}")
    idx_lines.append(f"          Source: {src}")
idx_lines += [
    "=" * 95,
    "Disclosure-Driven Omissions (Zero Fabrication Policy):",
    "- Customer cohort / LTV-CAC charts omitted: Prologis is an equity industrial REIT leasing triple-net facilities across ~6,700 customers and does not report SaaS cohort retention or CAC metrics.",
    "- Private funding rounds / cap-table history omitted: Prologis (predecessor AMB) has been publicly traded on the NYSE since November 1997.",
    "- FY2022A geographic revenue bar omitted from chart_04: FY2025 Form 10-K Note 18 discloses 3-year geographic segment detail (FY2023A–FY2025A); Q3 2026 10-Q adds 9M 2026.",
]
(CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
print(f"\nCompleted {len(chart_manifest)} charts and saved chart_index.txt!")
