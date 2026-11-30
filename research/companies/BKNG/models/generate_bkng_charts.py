#!/usr/bin/env python3
"""
Booking Holdings Inc. (NASDAQ: BKNG) — Task 4 Publication-Grade Chart Generator (18 Charts, 300 DPI)
Reads cached values directly from the LibreOffice-recalculated Excel model and verified market CSVs.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import seaborn as sns

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/BKNG")
MODEL_PATH = ROOT / "models" / "BKNG_Financial_Model_2026-11-28.xlsx"
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional visual styling
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
})

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#8FAADC"
TEAL = "#1F9D8B"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
SLATE = "#44546A"
GREEN = "#548235"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]
ws_wacc = wb["WACC"]

# Annual columns only (skip LTM col G=7): C=3(22A), D=4(23A), E=5(24A), F=6(25A), H=8(26E), I=9(27E), J=10(28E), K=11(29E), L=12(30E), M=13(31E)
ANN_COLS = [3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
ANN_LABELS = ["22A", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]
HIST_N = 4  # first 4 are actuals

def get_series(ws, row, cols=ANN_COLS):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def finish_fig(fig, filename, source_text):
    fig.text(0.01, 0.01, f"Source: {source_text}", fontsize=7.5, color="#595959", style="italic")
    plt.tight_layout(rect=[0, 0.035, 1, 0.98])
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight")
    plt.close(fig)
    return out.name

index_entries = []

def log_chart(num, fname, title, source):
    index_entries.append((num, fname, title, source))
    print(f"Generated {fname}")

# =========================================================================
# CHART 01: 24-Month Stock Price Performance vs. S&P 500 (Split-Adjusted)
# =========================================================================
bkng_df = pd.read_csv(DATA_DIR / "bkng_price_history_5y.csv")
sp_df = pd.read_csv(DATA_DIR / "sp500_price_history_5y.csv")
bkng_df["Date"] = pd.to_datetime(bkng_df["Date"], utc=True).dt.tz_localize(None)
sp_df["Date"] = pd.to_datetime(sp_df["Date"], utc=True).dt.tz_localize(None)
cutoff = bkng_df["Date"].max() - pd.DateOffset(months=24)
b24 = bkng_df[bkng_df["Date"] >= cutoff].copy()
s24 = sp_df[sp_df["Date"] >= cutoff].copy()
m24 = pd.merge(b24[["Date", "Close"]], s24[["Date", "Close"]], on="Date", suffixes=("_BKNG", "_SP"))
m24["SP_Scaled"] = m24["Close_SP"] / m24["Close_SP"].iloc[0] * m24["Close_BKNG"].iloc[0]

fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.plot(m24["Date"], m24["Close_BKNG"], color=NAVY, lw=2.2, label="Booking Holdings (BKNG, $)")
ax.plot(m24["Date"], m24["SP_Scaled"], color=GREY, lw=1.4, ls="--", label="S&P 500 (Rebased to BKNG Start)")
cur_px = float(ws_wacc["C18"].value)
tgt_px = float(ws_val["C15"].value)
ax.axhline(tgt_px, color=GREEN, lw=1.3, ls=":", label=f"12M Target Price: ${tgt_px:.0f} (+{tgt_px/cur_px-1:.1%})")
ax.scatter([m24["Date"].iloc[-1]], [cur_px], color=RED, zorder=5, s=45)
ax.annotate(f"Current: ${cur_px:.2f}\n(2026-11-27)", xy=(m24["Date"].iloc[-1], cur_px),
            xytext=(-105, -28), textcoords="offset points", fontsize=8.5, fontweight="bold", color=RED,
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
ax.set_title("Booking Holdings (BKNG) — 24-Month Split-Adjusted Stock Performance vs. S&P 500", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.set_ylabel("Split-Adjusted Share Price (USD)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white", framealpha=0.9)
ax.set_ylim(bottom=min(m24["Close_BKNG"].min(), m24["SP_Scaled"].min()) * 0.90, top=max(m24["Close_BKNG"].max(), tgt_px) * 1.08)
f1 = finish_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (25-for-1 split-adjusted prices through 2026-11-27); Draft Model Target Price.")
log_chart(1, f1, "24-Month Split-Adjusted Stock Price Performance vs. S&P 500", "Yahoo Finance as of 2026-11-27")

# =========================================================================
# CHART 02: Total GAAP & Adjusted Revenue + YoY Growth
# =========================================================================
gaap_rev = [x / 1000.0 for x in get_series(ws_rev, 25)]
adj_rev = [x / 1000.0 for x in get_series(ws_rev, 23)]
adj_g = [x * 100.0 for x in get_series(ws_rev, 27)]

fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
x = np.arange(len(ANN_LABELS))
colors_bar = [NAVY]*HIST_N + [BLUE]*(len(ANN_LABELS)-HIST_N)
bars = ax1.bar(x, gaap_rev, width=0.58, color=colors_bar, label="GAAP Revenue ($B)", zorder=3)
# Highlight Q3 26 FTC -$0.9B adjustment in 26E
ax1.bar(x[4], adj_rev[4] - gaap_rev[4], bottom=gaap_rev[4], width=0.58, color=AMBER, alpha=0.85, label="Q3 26 FTC Discrete Cut ($0.9B)", zorder=3)
for i, v in enumerate(gaap_rev):
    ax1.text(x[i], (adj_rev[i] if i == 4 else v) + 0.7, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(x[1:], adj_g[1:], color=AMBER, marker="o", lw=2.0, ms=5.5, label="Adjusted Rev YoY Growth (%)", zorder=4)
for i in range(1, len(ANN_LABELS)):
    ax2.text(x[i], adj_g[i] + 1.4, f"{adj_g[i]:.1f}%", ha="center", va="bottom", fontsize=7.5, color="#B85D19", fontweight="bold")
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=9)
ax1.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Adjusted Revenue Growth (%)", fontsize=9.5, fontweight="bold", color="#B85D19")
ax1.set_ylim(0, max(gaap_rev) * 1.22)
ax2.set_ylim(0, max(adj_g[1:]) * 1.35)
ax2.grid(False)
ax1.set_title("Booking Holdings — Total GAAP & Adjusted Revenue Trajectory (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=True)
f2 = finish_fig(fig, "chart_02_revenue_and_growth.png", "Booking Holdings FY2023–FY2025 10-Ks, Q3 2026 10-Q, Draft Financial Model [ASSUMPTION].")
log_chart(2, f2, "Total GAAP & Adjusted Revenue and Growth (FY2022A–FY2031E)", "SEC 10-K/10-Q & Draft Model")

# =========================================================================
# CHART 03 (PRIORITY): Revenue by Business Model (Stacked Area)
# =========================================================================
m_rev = [x / 1000.0 for x in get_series(ws_rev, 18)]
a_rev = [x / 1000.0 for x in get_series(ws_rev, 20)]
adv_rev = [x / 1000.0 for x in get_series(ws_rev, 22)]

fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.stackplot(x, m_rev, a_rev, adv_rev,
             labels=["Merchant Revenues", "Agency Revenues", "Advertising & Other"],
             colors=[NAVY, LTBLUE, TEAL], alpha=0.92)
ax.axvline(3.5, color=RED, ls="--", lw=1.1)
ax.text(3.62, max(adj_rev)*0.93, "Forecast [ASSUMPTION] →", fontsize=8, color=RED, fontweight="bold")
for i in (0, 3, 4, 9):
    pct_m = m_rev[i] / (m_rev[i] + a_rev[i] + adv_rev[i]) * 100
    ax.text(x[i], m_rev[i]*0.5, f"{pct_m:.0f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("Adjusted Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Revenue by Business Model — Secular Shift to Merchant Payments (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5, frameon=True)
f3 = finish_fig(fig, "chart_03_revenue_by_business_model_stacked_area.png", "FY2024–FY2025 10-Ks, Q3 2026 10-Q (Ex-FTC discrete cut), Draft Model [ASSUMPTION].")
log_chart(3, f3, "Revenue by Business Model — Merchant vs. Agency vs. Adv/Other (Stacked Area)", "SEC 10-K/10-Q & Draft Model")

# =========================================================================
# CHART 04 (PRIORITY): Revenue by Geography (Stacked Bar — ASC 280 Note 17)
# =========================================================================
nl_rev = [x / 1000.0 for x in get_series(ws_rev, 35)]
us_rev = [x / 1000.0 for x in get_series(ws_rev, 34)]
oi_rev = [x / 1000.0 for x in get_series(ws_rev, 36)]

fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.bar(x, nl_rev, width=0.58, color=NAVY, label="The Netherlands (Booking.com Global Entity)")
ax.bar(x, oi_rev, bottom=nl_rev, width=0.58, color=TEAL, label="Other International (Agoda APAC & Non-US)")
ax.bar(x, us_rev, bottom=np.array(nl_rev)+np.array(oi_rev), width=0.58, color=AMBER, label="United States (Priceline, US KAYAK/OpenTable)")
ax.axvline(3.5, color=RED, ls="--", lw=1.0)
for i in range(len(ANN_LABELS)):
    tot = nl_rev[i] + oi_rev[i] + us_rev[i]
    ax.text(x[i], tot + 0.6, f"${tot:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("GAAP Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylim(0, max(gaap_rev)*1.18)
ax.set_title("Revenue by Geography — Entity Domicile Basis per 10-K Note 17 (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
f4 = finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2024–FY2025 Form 10-Ks (Note 17 Geographic Information), Draft Model [ASSUMPTION].")
log_chart(4, f4, "Revenue by Geography — Entity Domicile Basis (Stacked Bar)", "FY2024-FY2025 10-K Note 17 & Draft Model")

# =========================================================================
# CHART 05: Room Nights Booked & Total Gross Bookings
# =========================================================================
rn = get_series(ws_rev, 7)
gb = [v / 1000.0 for v in get_series(ws_rev, 11)]

fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, rn, width=0.56, color=[NAVY]*HIST_N + [BLUE]*(len(x)-HIST_N), alpha=0.9, label="Room Nights Booked (M)")
for i, v in enumerate(rn):
    ax1.text(x[i], v + 25, f"{v:,.0f}M", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(x, gb, color=TEAL, marker="s", lw=2.2, ms=5.5, label="Total Gross Bookings ($B)")
for i in (0, 3, 4, 5, 9):
    ax2.text(x[i], gb[i] + 9, f"${gb[i]:.0f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=TEAL)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=9)
ax1.set_ylabel("Room Nights (Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Total Gross Bookings ($ Billions)", fontsize=9.5, fontweight="bold", color=TEAL)
ax1.set_ylim(0, max(rn)*1.22)
ax2.set_ylim(0, max(gb)*1.24)
ax2.grid(False)
ax1.set_title("Global Marketplace Scale — Room Nights & Gross Bookings (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.3, frameon=True)
f5 = finish_fig(fig, "chart_05_room_nights_and_gross_bookings.png", "FY2023–FY2025 Form 10-Ks, Q3 2026 Earnings Release, Draft Model [ASSUMPTION].")
log_chart(5, f5, "Room Nights Booked and Total Gross Bookings (FY2022A–FY2031E)", "SEC 10-K/ER & Draft Model")

# =========================================================================
# CHART 06: Merchant vs Agency Gross Bookings & Mix Shift
# =========================================================================
mgb = [v / 1000.0 for v in get_series(ws_rev, 13)]
agb = [v / 1000.0 for v in get_series(ws_rev, 14)]
mmix = [v * 100.0 for v in get_series(ws_rev, 15)]

fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, mgb, width=0.58, color=NAVY, label="Merchant Gross Bookings ($B)")
ax1.bar(x, agb, bottom=mgb, width=0.58, color=LTBLUE, label="Agency Gross Bookings ($B)")
ax2 = ax1.twinx()
ax2.plot(x, mmix, color=AMBER, marker="o", lw=2.2, ms=5.5, label="Merchant Share of GB (%)")
for i in range(len(x)):
    ax2.text(x[i], mmix[i] + 2.2, f"{mmix[i]:.0f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#B85D19")
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=9)
ax1.set_ylabel("Gross Bookings ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Merchant Mix (%)", fontsize=9.5, fontweight="bold", color="#B85D19")
ax2.set_ylim(0, 105)
ax1.set_ylim(0, max(gb)*1.20)
ax2.grid(False)
ax1.set_title("Payments Transformation — Merchant vs. Agency Gross Bookings Mix (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.2, frameon=True)
f6 = finish_fig(fig, "chart_06_merchant_vs_agency_gross_bookings.png", "FY2023–FY2025 Form 10-Ks, Q3 2026 Earnings Release, Draft Model [ASSUMPTION].")
log_chart(6, f6, "Merchant vs. Agency Gross Bookings & Mix Shift", "SEC 10-K/ER & Draft Model")

# =========================================================================
# CHART 07: Connected Trip Multi-Vertical Units (Airline Tickets & Rental Car Days)
# =========================================================================
air = get_series(ws_rev, 9)
car = get_series(ws_rev, 8)
fig, ax = plt.subplots(figsize=(8.2, 4.3))
w = 0.36
ax.bar(x - w/2, air, width=w, color=TEAL, label="Airline Tickets Booked (M)")
ax.bar(x + w/2, car, width=w, color=NAVY, label="Rental Car Days Booked (M)")
for i in range(len(x)):
    ax.text(x[i]-w/2, air[i]+2, f"{air[i]:.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=TEAL)
    ax.text(x[i]+w/2, car[i]+2, f"{car[i]:.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("Units Booked (Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, max(max(air), max(car))*1.18)
ax.set_title("Connected Trip Multi-Vertical Scaling — Airline Tickets & Rental Car Days (FY2022A–FY2031E)", fontsize=11.2, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5, frameon=True)
f7 = finish_fig(fig, "chart_07_connected_trip_unit_growth.png", "FY2023–FY2025 Form 10-Ks, Q3 2026 Earnings Release, Draft Model [ASSUMPTION].")
log_chart(7, f7, "Connected Trip Multi-Vertical Units: Airline Tickets & Rental Car Days", "SEC 10-K/ER & Draft Model")

# =========================================================================
# CHART 08: Quarterly Momentum (3Q24–3Q26 Actuals + 4Q26 Guidance Midpoint)
# =========================================================================
qlbls = ["3Q24", "4Q24", "1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26", "4Q26G*"]
qrn_g = [8.1, 13.2, 7.2, 7.7, 8.2, 9.0, 5.9, 5.3, 6.7, 2.0]  # 4Q26G midpoint of 1%-3%
qgb_g = [9.1, 17.3, 7.2, 12.8, 14.3, 15.8, 15.2, 9.0, 9.6, 3.0]  # 4Q26G midpoint of 2%-4%
qx = np.arange(len(qlbls))

fig, ax = plt.subplots(figsize=(8.2, 4.3))
ax.plot(qx, qrn_g, color=NAVY, marker="o", lw=2.2, ms=6, label="Room Nights YoY Growth (%)")
ax.plot(qx, qgb_g, color=TEAL, marker="s", lw=2.2, ms=6, label="Gross Bookings YoY Growth (%)")
ax.axvspan(8.5, 9.5, color="#FFF2CC", alpha=0.65, label="4Q26 Guidance Midpoint (1-3% RN / 2-4% GB)")
for i in range(len(qlbls)):
    ax.text(qx[i], qrn_g[i]-1.4, f"{qrn_g[i]:.1f}%", ha="center", va="top", fontsize=7.5, color=NAVY, fontweight="bold")
    ax.text(qx[i], qgb_g[i]+0.7, f"{qgb_g[i]:.1f}%", ha="center", va="bottom", fontsize=7.5, color=TEAL, fontweight="bold")
ax.set_xticks(qx)
ax.set_xticklabels(qlbls, fontsize=8.8)
ax.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold")
ax.set_ylim(-1, 21)
ax.set_title("Quarterly Demand Trajectory — 3Q24–3Q26 Actuals & 4Q26 Macro Moderation Guidance", fontsize=11.2, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper right", fontsize=8, frameon=True)
f8 = finish_fig(fig, "chart_08_quarterly_momentum_2024_2026.png", "Q3 2026 Earnings Release Statistical Data & Earnings Call Guidance (2026-11-03).")
log_chart(8, f8, "Quarterly Room Nights & Gross Bookings YoY Growth (3Q24–4Q26G)", "Q3 2026 Earnings Release & Call")

# =========================================================================
# CHART 09: Operating Expense Structure (% of Revenue)
# =========================================================================
rev_raw = get_series(ws_is, 10)
mkt_p = [a/b*100 for a, b in zip(get_series(ws_is, 14), rev_raw)]
sal_p = [a/b*100 for a, b in zip(get_series(ws_is, 15), rev_raw)]
per_p = [a/b*100 for a, b in zip(get_series(ws_is, 16), rev_raw)]
ga_p  = [a/b*100 for a, b in zip(get_series(ws_is, 18), rev_raw)]
it_p  = [a/b*100 for a, b in zip(get_series(ws_is, 19), rev_raw)]
da_p  = [a/b*100 for a, b in zip(get_series(ws_is, 20), rev_raw)]

fig, ax = plt.subplots(figsize=(8.2, 4.4))
b1 = np.array(mkt_p)
b2 = np.array(sal_p)
b3 = np.array(per_p)
b4 = np.array(ga_p) + np.array(it_p) + np.array(da_p)
ax.bar(x, b1, width=0.58, color=NAVY, label="Marketing Expenses")
ax.bar(x, b2, bottom=b1, width=0.58, color=BLUE, label="Sales & Other (Payments/CS)")
ax.bar(x, b3, bottom=b1+b2, width=0.58, color=TEAL, label="Personnel (incl. SBC)")
ax.bar(x, b4, bottom=b1+b2+b3, width=0.58, color=AMBER, label="G&A, IT & D&A")
for i in range(len(x)):
    tot = b1[i]+b2[i]+b3[i]+b4[i]
    ax.text(x[i], tot+1.0, f"{tot:.1f}%", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=SLATE)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("% of GAAP Revenue", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 82)
ax.set_title("Operating Expense Structure (% of Revenue) — Transformation Leverage vs. AI Investment", fontsize=11.0, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper right", ncol=2, fontsize=8, frameon=True)
f9 = finish_fig(fig, "chart_09_opex_structure_bridge.png", "FY2024–FY2025 Form 10-Ks, Q3 2026 10-Q, Draft Model [ASSUMPTION] (Excludes discrete impairment).")
log_chart(9, f9, "Operating Expense Mix (% of GAAP Revenue, FY2022A–FY2031E)", "SEC 10-K/10-Q & Draft Model")

# =========================================================================
# CHART 10: Profitability — GAAP EBIT, GAAP EBITDA & Non-GAAP Adj EBITDA Margins
# =========================================================================
ebit_m = [v*100 for v in get_series(ws_is, 25)]
ebitda_m = [v*100 for v in get_series(ws_is, 27)]
adj_eb_m = [v*100 for v in get_series(ws_is, 29)]

fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.plot(x, adj_eb_m, color=TEAL, marker="^", lw=2.2, ms=6, label="Non-GAAP Adjusted EBITDA Margin (% Adj. Rev)")
ax.plot(x, ebitda_m, color=BLUE, marker="s", lw=2.0, ms=5.5, label="GAAP EBITDA Margin (SBC Expensed)")
ax.plot(x, ebit_m, color=NAVY, marker="o", lw=2.2, ms=5.5, label="GAAP Operating (EBIT) Margin (SBC Expensed)")
ax.axvline(3.5, color=RED, ls="--", lw=1.0)
for i in (0, 3, 4, 5, 9):
    ax.text(x[i], adj_eb_m[i]+0.7, f"{adj_eb_m[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.text(x[i], ebit_m[i]-1.2, f"{ebit_m[i]:.1f}%", ha="center", va="top", fontsize=7.8, fontweight="bold", color=NAVY)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("Margin (%)", fontsize=9.5, fontweight="bold")
ax.set_ylim(23, 43)
ax.set_title("Profitability Profile — GAAP EBIT vs. GAAP & Non-GAAP Adjusted EBITDA Margins", fontsize=11.2, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8.2, frameon=True)
f10 = finish_fig(fig, "chart_10_ebit_and_ebitda_margins.png", "FY2024–FY2025 10-Ks, Q3 2026 ER, Draft Model [ASSUMPTION] (SBC remains expensed across all series).")
log_chart(10, f10, "GAAP EBIT, GAAP EBITDA & Non-GAAP Adjusted EBITDA Margins", "SEC 10-K/ER & Draft Model")

# =========================================================================
# CHART 11: Levered Free Cash Flow ($B) & FCF Margin (%)
# =========================================================================
fcf = [v/1000.0 for v in get_series(ws_cf, 33)]
fcf_m = [v*100 for v in get_series(ws_cf, 34)]

fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, fcf, width=0.56, color=[NAVY]*HIST_N + [TEAL]*(len(x)-HIST_N), label="Levered Free Cash Flow ($B)")
for i, v in enumerate(fcf):
    ax1.text(x[i], v + 0.3, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=AMBER, marker="o", lw=2.2, ms=5.5, label="FCF Margin (% GAAP Rev)")
for i in (0, 3, 5, 9):
    ax2.text(x[i], fcf_m[i]+1.2, f"{fcf_m[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#B85D19")
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=9)
ax1.set_ylabel("Levered Free Cash Flow ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("FCF Margin (%)", fontsize=9.5, fontweight="bold", color="#B85D19")
ax1.set_ylim(0, max(fcf)*1.24)
ax2.set_ylim(15, 48)
ax2.grid(False)
ax1.set_title("Cash Generation Engine — Levered Free Cash Flow & FCF Margin (FY2022A–FY2031E)", fontsize=11.3, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.3, frameon=True)
f11 = finish_fig(fig, "chart_11_fcf_and_conversion.png", "FY2024–FY2025 10-Ks, Q3 2026 10-Q, Draft Model [ASSUMPTION] (FY27E reflects -$1.0B FTC payout).")
log_chart(11, f11, "Levered Free Cash Flow ($B) & FCF Margin (%)", "SEC 10-K/10-Q & Draft Model")

# =========================================================================
# CHART 12: Capital Return (Buybacks + Dividends) & Diluted Share Reduction
# =========================================================================
buyb = [-v/1000.0 for v in get_series(ws_cf, 21)]
divs = [-v/1000.0 for v in get_series(ws_cf, 22)]
shrs = get_series(ws_is, 43)

fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, buyb, width=0.56, color=NAVY, label="Share Repurchases ($B)")
ax1.bar(x, divs, bottom=buyb, width=0.56, color=TEAL, label="Cash Dividends Paid ($B)")
ax2 = ax1.twinx()
ax2.plot(x, shrs, color=RED, marker="o", lw=2.3, ms=5.5, label="Diluted Shares (M, Split-Adj.)")
for i in (0, 3, 4, 9):
    ax2.text(x[i], shrs[i]+22, f"{shrs[i]:.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold", color=RED)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=9)
ax1.set_ylabel("Capital Returned ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Split-Adjusted Diluted Shares (M)", fontsize=9.5, fontweight="bold", color=RED)
ax1.set_ylim(0, max(np.array(buyb)+np.array(divs))*1.25)
ax2.set_ylim(400, 1120)
ax2.grid(False)
ax1.set_title("Capital Return Cannibal — Buybacks, Dividends & Share Count Shrinkage (FY2022A–FY2031E)", fontsize=11.0, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper right", fontsize=8.0, frameon=True)
f12 = finish_fig(fig, "chart_12_capital_return_and_share_reduction.png", "FY2024–FY2025 10-Ks, Q3 2026 10-Q (25-for-1 split-adjusted), Draft Model [ASSUMPTION].")
log_chart(12, f12, "Share Repurchases, Dividends & Split-Adjusted Share Reduction", "SEC 10-K/10-Q & Draft Model")

# =========================================================================
# CHART 13: Balance Sheet Liquidity, Gross Debt & Deferred Merchant Bookings Float
# =========================================================================
cash_s = [v/1000.0 for v in get_series(ws_bs, 44)]
debt_s = [v/1000.0 for v in get_series(ws_bs, 43)]
dmb_s  = [v/1000.0 for v in get_series(ws_bs, 24)]

fig, ax = plt.subplots(figsize=(8.2, 4.4))
w = 0.27
ax.bar(x - w, cash_s, width=w, color=TEAL, label="Unrestricted Cash & ST Inv ($B)")
ax.bar(x,     debt_s, width=w, color=NAVY, label="Total Gross Debt ($B)")
ax.bar(x + w, dmb_s,  width=w, color=AMBER, label="Deferred Merchant Bookings Float ($B)")
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("USD ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylim(0, max(max(cash_s), max(debt_s))*1.20)
ax.set_title("Balance Sheet Fortress — Unrestricted Cash, Gross Debt & Merchant Float (FY2022A–FY2031E)", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
f13 = finish_fig(fig, "chart_13_balance_sheet_float_and_liquidity.png", "FY2023–FY2025 10-Ks, Q3 2026 10-Q, Draft Model [ASSUMPTION] (Excludes restricted cash).")
log_chart(13, f13, "Unrestricted Cash, Total Gross Debt & Deferred Merchant Bookings Float", "SEC 10-K/10-Q & Draft Model")

# =========================================================================
# CHART 14: Scenario Comparison — Bear / Base / Bull Target Prices & FY31E Revenue
# =========================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1))
sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
sc_rev31 = [32.47, 40.56, 48.95]
sc_dcf = [133.26, 221.25, 324.12]
sc_bld = [139.78, 204.77, 279.62]

ax1.bar(sc_names, sc_rev31, width=0.52, color=[RED, NAVY, TEAL])
for i, v in enumerate(sc_rev31):
    ax1.text(i, v+1.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold", color=NAVY)
ax1.set_title("FY2031E Projected Revenue ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 58)
ax1.set_ylabel("Revenue ($ Billions)", fontsize=9, fontweight="bold")

x3 = np.arange(3)
ax2.bar(x3-0.18, sc_dcf, width=0.34, color=BLUE, label="DCF Perpetuity ($/sh)")
ax2.bar(x3+0.18, sc_bld, width=0.34, color=NAVY, label="Blended Target ($/sh)")
ax2.axhline(cur_px, color=RED, ls="--", lw=1.3, label=f"Current: ${cur_px:.2f}")
for i in range(3):
    ax2.text(x3[i]-0.18, sc_dcf[i]+5, f"${sc_dcf[i]:.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=BLUE)
    ax2.text(x3[i]+0.18, sc_bld[i]+5, f"${sc_bld[i]:.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
ax2.set_xticks(x3)
ax2.set_xticklabels(sc_names, fontsize=8.5)
ax2.set_ylim(0, 370)
ax2.set_ylabel("Implied Share Price ($)", fontsize=9, fontweight="bold")
ax2.set_title("Implied Share Price by Scenario ($/sh)", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.legend(loc="upper left", fontsize=7.6, frameon=True)
fig.suptitle("Booking Holdings — Bear / Base / Bull Scenario Analysis [ASSUMPTION]", fontsize=11.5, fontweight="bold", color=NAVY, y=1.01)
f14 = finish_fig(fig, "chart_14_scenario_comparison_bear_base_bull.png", "Draft Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
log_chart(14, f14, "Bear / Base / Bull Scenario Comparison (FY31E Revenue & Valuation)", "Draft Financial Model")

# =========================================================================
# CHART 20: Peer Comps Scatter — EV / NTM EBITDA vs. LTM EBITDA Margin
# =========================================================================
peer_rows = list(range(6, 13)) + [21]
p_tkrs, p_mgn, p_mult, p_mcap = [], [], [], []
for r in peer_rows:
    p_tkrs.append(ws_comp.cell(r, 2).value)
    p_mgn.append(float(ws_comp.cell(r, 11).value) * 100.0)
    p_mult.append(float(ws_comp.cell(r, 13).value))
    p_mcap.append(float(ws_comp.cell(r, 4).value))

fig, ax = plt.subplots(figsize=(8.2, 4.5))
for i, t in enumerate(p_tkrs):
    is_bkng = (t == "BKNG")
    sz = max(70, p_mcap[i] / 250.0)
    ax.scatter(p_mgn[i], p_mult[i], s=sz, color=(RED if is_bkng else BLUE), alpha=(0.95 if is_bkng else 0.72),
               edgecolors=NAVY, lw=1.2, zorder=5 if is_bkng else 4)
    dx, dy = (1.8, -1.8) if t in ("EXPE", "TRIP") else (1.8, 0.8)
    if t == "BKNG": dx, dy = (2.0, 1.2)
    if t == "MAR": dx, dy = (-5.5, -2.5)
    if t == "HLT": dx, dy = (-5.5, 1.2)
    ax.annotate(f"{t}\n({p_mult[i]:.1f}x)", (p_mgn[i], p_mult[i]), xytext=(dx*4, dy*5),
                textcoords="offset points", fontsize=8.5, fontweight=("bold" if is_bkng else "normal"),
                color=(RED if is_bkng else SLATE))
med_mult = float(ws_comp["M16"].value)
ax.axhline(med_mult, color=GREY, ls="--", lw=1.1, label=f"7-Peer Median EV/NTM EBITDA: {med_mult:.1f}x")
ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylabel("EV / NTM EBITDA (x)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_xlim(0, 74)
ax.set_ylim(4, 31)
ax.set_title("Peer Valuation vs. Profitability — EV / NTM EBITDA vs. LTM EBITDA Margin", fontsize=11.3, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5, frameon=True)
f20 = finish_fig(fig, "chart_20_peer_comps_ev_ebitda_vs_margin.png", "Yahoo Finance market data (2026-11-27), Draft Model (Comparable Companies tab). Bubble size = Market Cap.")
log_chart(15, f20, "Peer Comps Scatter: EV/NTM EBITDA vs. LTM EBITDA Margin", "Yahoo Finance & Draft Comps")

# =========================================================================
# CHART 21: Peer Multiples Comparison Bars (EV/NTM EBITDA & NTM P/E)
# =========================================================================
p_pe = [float(ws_comp.cell(r, 14).value) for r in peer_rows]
order = np.argsort(p_mult)
ord_t = [p_tkrs[i] for i in order]
ord_eb = [p_mult[i] for i in order]
ord_pe = [p_pe[i] for i in order]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.3))
c1 = [RED if t == "BKNG" else BLUE for t in ord_t]
ax1.barh(ord_t, ord_eb, color=c1, height=0.6)
ax1.axvline(med_mult, color=NAVY, ls="--", lw=1.2, label=f"Median: {med_mult:.1f}x")
for i, v in enumerate(ord_eb):
    ax1.text(v+0.4, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold", color=(RED if ord_t[i]=="BKNG" else NAVY))
ax1.set_title("EV / NTM EBITDA (x)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_xlim(0, 32)
ax1.legend(loc="lower right", fontsize=8)

order_pe = np.argsort(p_pe)
ord_t2 = [p_tkrs[i] for i in order_pe]
ord_pe2 = [p_pe[i] for i in order_pe]
med_pe = float(ws_comp["N16"].value)
c2 = [RED if t == "BKNG" else TEAL for t in ord_t2]
ax2.barh(ord_t2, ord_pe2, color=c2, height=0.6)
ax2.axvline(med_pe, color=NAVY, ls="--", lw=1.2, label=f"Median: {med_pe:.1f}x")
for i, v in enumerate(ord_pe2):
    ax2.text(v+0.5, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold", color=(RED if ord_t2[i]=="BKNG" else NAVY))
ax2.set_title("NTM P/E (x)", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.set_xlim(0, 42)
ax2.legend(loc="lower right", fontsize=8)
fig.suptitle("Trading Comparables — BKNG Trades at Deep Discount to Peer Medians (2026-11-27)", fontsize=11.3, fontweight="bold", color=NAVY, y=1.01)
f21 = finish_fig(fig, "chart_21_peer_comps_multiples_bars.png", "Yahoo Finance (2026-11-27), Draft Model (Comparable Companies tab).")
log_chart(16, f21, "Peer Trading Multiples: EV/NTM EBITDA & NTM P/E Comparison", "Yahoo Finance & Draft Comps")

# =========================================================================
# CHART 28 (PRIORITY): 5x5 DCF Sensitivity Heatmap (WACC vs Terminal g)
# =========================================================================
g_vals = [float(ws_dcf.cell(44, c).value)*100 for c in range(3, 8)]
w_vals = [float(ws_dcf.cell(r, 2).value)*100 for r in range(45, 50)]
grid = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(45, 50)])

fig, ax = plt.subplots(figsize=(7.6, 4.6))
sns.heatmap(grid, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px*1.35,
            xticklabels=[f"{v:.2f}%" for v in g_vals],
            yticklabels=[f"{v:.2f}%" for v in w_vals],
            linewidths=1.0, linecolor="white", cbar_kws={"label": "Implied Share Price ($)"},
            annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
# Highlight center cell (2,2) with bold navy border
from matplotlib.patches import Rectangle
ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
# Prefix $ on cell annotations
for txt in ax.texts:
    txt.set_text("$" + txt.get_text())
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
ax.set_title("DCF Sensitivity Matrix — Implied Share Price ($/sh) | Base Highlighted ($221.25)", fontsize=11.3, fontweight="bold", color=NAVY, pad=12)
f28 = finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Draft Financial Model (DCF tab live SUMPRODUCT sensitivity grid) [ASSUMPTION].")
log_chart(17, f28, "DCF Sensitivity 2-Way Heatmap (WACC vs. Terminal Growth g)", "Draft Model DCF Tab")

# =========================================================================
# CHART 32 (PRIORITY): Valuation Football Field
# =========================================================================
ff_labels = [
    "DCF — Perpetuity Growth\n(WACC ±50bps, g ±50bps | 40% Wt)",
    "DCF — Exit Multiple\n(12.0x ±1x EOY | 20% Wt)",
    "Comps — NTM EV/EBITDA\n(10.5x–14.5x | 25% Wt)",
    "Comps — NTM GAAP P/E\n(13.0x–18.0x | 15% Wt)",
    "52-Week Trading Range\n(Market Reference | 0% Wt)",
    "Blended 12M Target Range\n(60% DCF / 40% Comps)",
]
ff_rows = [6, 7, 8, 9, 10, 11]
ff_lo = [float(ws_val.cell(r, 2).value) for r in ff_rows]
ff_bs = [float(ws_val.cell(r, 3).value) for r in ff_rows]
ff_hi = [float(ws_val.cell(r, 4).value) for r in ff_rows]

fig, ax = plt.subplots(figsize=(8.4, 4.6))
y_pos = np.arange(len(ff_labels))[::-1]
bar_colors = [NAVY, BLUE, TEAL, LTBLUE, "#BFBFBF", GREEN]
for idx, (yp, lo, bs, hi, col) in enumerate(zip(y_pos, ff_lo, ff_bs, ff_hi, bar_colors)):
    ax.barh(yp, hi - lo, left=lo, height=0.52, color=col, alpha=0.88, edgecolor=NAVY, lw=0.8)
    ax.scatter([bs], [yp], color="white", edgecolor=NAVY, s=45, zorder=5, lw=1.5)
    ax.text(lo - 3.5, yp, f"${lo:.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color=SLATE)
    ax.text(hi + 3.5, yp, f"${hi:.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color=SLATE)
    if idx != 4:
        ax.text(bs, yp + 0.31, f"${bs:.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

ax.axvline(cur_px, color=RED, ls="--", lw=1.8, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
ax.axvline(tgt_px, color=GREEN, ls="-", lw=1.8, label=f"12M Target Price: ${tgt_px:.0f} (+{tgt_px/cur_px-1:.1%})")
ax.set_yticks(y_pos)
ax.set_yticklabels(ff_labels, fontsize=8.5, fontweight="bold")
ax.set_xlabel("Implied Share Price (USD, Split-Adjusted)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlim(115, 285)
ax.set_title("Booking Holdings (BKNG) — Valuation Football Field & 12-Month Target Price", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")
f32 = finish_fig(fig, "chart_32_valuation_football_field.png", "Draft Financial Model (Valuation Summary tab) & Yahoo Finance 52W range [ASSUMPTION].")
log_chart(18, f32, "Valuation Football Field — Multi-Methodology Implied Price Ranges", "Draft Model Valuation Summary")

# Write chart_index.txt
idx_lines = [
    "BOOKING HOLDINGS INC. (NASDAQ: BKNG) — CHART INDEX",
    "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 92,
    "",
]
for num, fname, title, src in index_entries:
    idx_lines.append(f"Figure {num:02d} | {fname}")
    idx_lines.append(f"          Title:  {title}")
    idx_lines.append(f"          Source: {src}")
    idx_lines.append("")

idx_lines += [
    "OMISSIONS LOG (NO-FABRICATION COMPLIANCE):",
    "- Customer cohort retention / LTV-to-CAC waterfall charts omitted because Booking Holdings does not disclose",
    "  annual traveler cohort revenue curves or per-vertical customer acquisition costs in SEC Form 10-K/10-Q filings.",
    "- Precedent M&A transactions multiples chart omitted because M&A is not an active catalyst for an ~$112B market-cap leader",
    "  (0% valuation weight per initiating-coverage task3-valuation.md guidelines).",
]

(CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
print(f"\nSuccessfully generated {len(index_entries)} charts + chart_index.txt in {CHART_DIR}")
