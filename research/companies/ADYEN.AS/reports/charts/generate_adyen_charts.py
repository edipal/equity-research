#!/usr/bin/env python3
"""
Generate 20 publication-grade 300 DPI institutional equity research charts
for Adyen N.V. (Euronext Amsterdam: ADYEN.AS) Initiating Coverage.

Reads all forecast and historical metrics directly from the recalculated
ADYEN_Financial_Model_2026-11-28.xlsx workbook (data_only=True) and fetches
24-month share price history from yfinance.
"""

import os
import warnings
warnings.filterwarnings("ignore")

import numpy as np
import pandas as pd
import openpyxl
import yfinance as yf
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
from matplotlib.patches import FancyBboxPatch
import seaborn as sns

# ---------------------------------------------------------------------------
# Paths & Institutional Styling
# ---------------------------------------------------------------------------
REPO_ROOT = "/home/antigravity/edipal/equity-research"
MODEL_PATH = os.path.join(
    REPO_ROOT, "research/companies/ADYEN.AS/models/ADYEN_Financial_Model_2026-11-28.xlsx"
)
CHART_DIR = os.path.join(REPO_ROOT, "research/companies/ADYEN.AS/reports/charts")
os.makedirs(CHART_DIR, exist_ok=True)

NAVY = "#1F4E79"
STEEL = "#2E75B6"
TEAL = "#17A2B8"
SLATE = "#64748B"
AMBER = "#D97706"
GREEN = "#1E7E34"
CRIMSON = "#C0392B"
LIGHT_BG = "#F8FAFC"
GRID_COL = "#E2E8F0"
GOLD = "#B7791F"
PURPLE = "#6B46C1"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.titlesize": 13,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "axes.labelcolor": "#1E293B",
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "xtick.color": "#334155",
    "ytick.color": "#334155",
    "legend.fontsize": 8.5,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#E2E8F0",
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.18,
})

FOOTER_BASE = (
    "Source: Adyen FY2025 Annual Report, H1 2026 Interim Report, Q3 2026 Business Update, "
    "Analyst Model [ASSUMPTION] | As of Nov 28, 2026 | DRAFT"
)


def style_ax(ax, grid_axis="y"):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis=grid_axis, linestyle="--", alpha=0.6, color=GRID_COL, zorder=0)
    ax.set_axisbelow(True)


def add_title_and_footer(fig, title, subtitle, footer=FOOTER_BASE):
    fig.suptitle(title, x=0.04, y=0.99, ha="left", fontsize=13.5, fontweight="bold", color=NAVY)
    fig.text(0.04, 0.935, subtitle, ha="left", fontsize=9.5, color=SLATE)
    fig.text(0.04, 0.01, footer, ha="left", fontsize=7.5, color="#64748B", style="italic")


def save_fig(fig, filename):
    out = os.path.join(CHART_DIR, filename)
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.18, facecolor="white")
    plt.close(fig)
    print(f"Saved: {filename}")


# ---------------------------------------------------------------------------
# Load Cached Workbook Data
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

COLS_9 = list(range(3, 12))  # C (FY22A) through K (FY30E)
YEARS_9 = [ws_rev.cell(4, c).value for c in COLS_9]  # ['FY2022A', ..., 'FY2030E']
SHORT_YEARS_9 = [y.replace("FY20", "'") for y in YEARS_9]  # ["'22A", ..., "'30E"]
FORECAST_IDX = 4  # index where FY2026E begins

def row_vals(ws, row, cols=COLS_9):
    return [float(ws.cell(row, c).value) for c in cols]

# Pull core series
vol_dig = row_vals(ws_rev, 7)
vol_uc = row_vals(ws_rev, 8)
vol_plat = row_vals(ws_rev, 9)
vol_tot = row_vals(ws_rev, 11)

tr_dig = row_vals(ws_rev, 15)
tr_uc = row_vals(ws_rev, 16)
tr_plat = row_vals(ws_rev, 17)
tr_blend = row_vals(ws_rev, 23)

rev_dig = row_vals(ws_rev, 18)
rev_uc = row_vals(ws_rev, 19)
rev_plat = row_vals(ws_rev, 20)
rev_tot = row_vals(ws_rev, 21)
rev_g = [v * 100 for v in row_vals(ws_rev, 22)]

rev_emea = row_vals(ws_rev, 32)
rev_na = row_vals(ws_rev, 33)
rev_apac = row_vals(ws_rev, 34)
rev_latam = row_vals(ws_rev, 35)

emp_ex_sbc = row_vals(ws_is, 16)
sbc = row_vals(ws_is, 17)
oth_opex = row_vals(ws_is, 19)
da = row_vals(ws_is, 20)
ebit = row_vals(ws_is, 22)
ebit_m = [v * 100 for v in row_vals(ws_is, 23)]
ebitda = row_vals(ws_is, 24)
ebitda_m = [v * 100 for v in row_vals(ws_is, 25)]
fin_inc = row_vals(ws_is, 28)
net_inc = row_vals(ws_is, 33)
eps_dil = row_vals(ws_is, 38)

capex = [abs(v) for v in row_vals(ws_cf, 18)]
capex_pct = [c / r * 100 for c, r in zip(capex, rev_tot)]
mgmt_fcf = row_vals(ws_cf, 32)
fcf_conv = [v * 100 for v in row_vals(ws_cf, 33)]

# DCF UFCF (FY25A + FY26E-FY30E)
ufcf_6 = [float(ws_dcf.cell(36, c).value) for c in range(2, 8)]  # B..G = FY25A..FY30E
years_ufcf = [ws_dcf.cell(25, c).value.replace("FY20", "'") for c in range(2, 8)]

# Cash breakdown (FY22A-FY25A, H1 26A, FY26E-FY30E)
cash_own = row_vals(ws_bs, 7)
cash_res = row_vals(ws_bs, 8)
cash_float = row_vals(ws_bs, 9)
h1_own = float(ws_bs.cell(7, 13).value)
h1_res = float(ws_bs.cell(8, 13).value)
h1_float = float(ws_bs.cell(9, 13).value)

current_price = float(ws_val.cell(13, 3).value)  # 882.60
target_price = float(ws_val.cell(12, 3).value)   # 1145.00
blended_base = float(ws_val.cell(11, 3).value)   # 1147.49
wacc_val = float(ws_wacc.cell(30, 3).value)      # 0.092276

# Compute Bear / Base / Bull Net Revenue & EBITDA paths from Scenarios tab
def calc_scenario_path(start_row):
    # start_row: 9=Bear, 26=Base, 43=Bull
    v_d, v_u, v_p = vol_dig[3], vol_uc[3], vol_plat[3]  # FY2025A anchors
    revs, ebitdas, margins = [], [], []
    for i, c in enumerate(range(3, 8)):  # C..G = FY26E..FY30E
        g_d = float(ws_sc.cell(start_row + 0, c).value)
        t_d = float(ws_sc.cell(start_row + 1, c).value)
        g_u = float(ws_sc.cell(start_row + 2, c).value)
        t_u = float(ws_sc.cell(start_row + 3, c).value)
        g_p = float(ws_sc.cell(start_row + 4, c).value)
        t_p = float(ws_sc.cell(start_row + 5, c).value)
        emp_p = float(ws_sc.cell(start_row + 6, c).value)
        sbc_p = float(ws_sc.cell(start_row + 7, c).value)
        oth_p = float(ws_sc.cell(start_row + 8, c).value)
        v_d *= (1 + g_d)
        v_u *= (1 + g_u)
        v_p *= (1 + g_p)
        net_r = (v_d * t_d + v_u * t_u + v_p * t_p) / 10.0
        eb_m = 1.0 - emp_p - sbc_p - oth_p
        revs.append(net_r)
        ebitdas.append(net_r * eb_m)
        margins.append(eb_m * 100)
    return revs, ebitdas, margins

bear_rev, bear_ebitda, bear_m = calc_scenario_path(9)
base_rev, base_ebitda, base_m = calc_scenario_path(26)
bull_rev, bull_ebitda, bull_m = calc_scenario_path(43)

# Verify Base matches workbook Income Statement exactly
assert abs(base_rev[-1] - rev_tot[-1]) < 0.05, f"Base rev mismatch: {base_rev[-1]} vs {rev_tot[-1]}"

# ---------------------------------------------------------------------------
# CHART 01: Stock Price Performance vs. EURO STOXX 50 (24M)
# ---------------------------------------------------------------------------
df_px = yf.download(["ADYEN.AS", "^STOXX50E"], start="2024-11-25", end="2026-11-29", progress=False)
close = df_px["Close"].dropna()
ady = close["ADYEN.AS"]
sx5e = close["^STOXX50E"]
sx5e_rebased = sx5e / sx5e.iloc[0] * ady.iloc[0]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
style_ax(ax)
ax.plot(ady.index, ady.values, color=NAVY, linewidth=2.1, label=f"Adyen N.V. (ADYEN.AS) — Close: €{current_price:,.2f}")
ax.plot(sx5e_rebased.index, sx5e_rebased.values, color=SLATE, linewidth=1.35, linestyle="--", alpha=0.85,
        label="EURO STOXX 50 (Rebased to Adyen Start)")
ax.axhline(target_price, color=GREEN, linestyle=":", linewidth=1.6, label=f"12M Target Price: €{target_price:,.0f} (+29.7%)")
ax.axhline(772.40, color=CRIMSON, linestyle="-.", linewidth=0.9, alpha=0.6, label="52W Low: €772.40 | 52W High: €1,485.00")

# Key 2026 event markers
events = [
    ("2026-07-01", "Talon.One (€750M) &\nOrb ($335M) Close", (-105, 65)),
    ("2026-10-28", "Q3 Update: >55% '28\nMargin Target Dropped", (-90, 26)),
    ("2026-11-23", "Co-CEO Pieter Retires;\nIngo Sole CEO (Jan '27)", (-125, -46)),
]
for dt_str, txt, offset in events:
    ts = pd.Timestamp(dt_str)
    idx_pos = ady.index.get_indexer([ts], method="nearest")[0]
    ev_dt = ady.index[idx_pos]
    ev_px = float(ady.iloc[idx_pos])
    ax.scatter([ev_dt], [ev_px], color=AMBER, s=45, zorder=6, edgecolor="white", linewidth=0.8)
    ax.annotate(
        txt, xy=(ev_dt, ev_px), xytext=offset, textcoords="offset points",
        fontsize=7.8, fontweight="bold", color="#1E293B",
        bbox=dict(boxstyle="round,pad=0.25", fc="#FFFBEB", ec=AMBER, lw=0.8),
        arrowprops=dict(arrowstyle="->", color=AMBER, lw=0.9)
    )

ax.set_ylabel("Share Price (EUR)")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
ax.set_ylim(650, max(ady.max(), 1900) * 1.05)
ax.legend(loc="upper right", fontsize=8)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. (ADYEN.AS) — 24-Month Share Price vs. EURO STOXX 50",
    "Euronext Amsterdam Daily Close (Nov 2024 – Nov 27, 2026) | Multiple Reset Creates +29.7% Asymmetric Entry",
    "Source: Yahoo Finance (Euronext Amsterdam close Nov 27, 2026), Adyen Investor Relations, Analyst Target [ASSUMPTION] | DRAFT"
)
save_fig(fig, "chart_01_stock_price_performance.png")

# ---------------------------------------------------------------------------
# CHART 02: Net Revenue & YoY Growth (FY22A–FY30E)
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
style_ax(ax1)
x = np.arange(len(SHORT_YEARS_9))
bar_colors = [NAVY if i < FORECAST_IDX else STEEL for i in range(len(x))]
bars = ax1.bar(x, rev_tot, width=0.58, color=bar_colors, edgecolor="white", linewidth=0.6, zorder=3)
ax1.axvline(FORECAST_IDX - 0.5, color=SLATE, linestyle="--", linewidth=1.0, alpha=0.7)
ax1.text(FORECAST_IDX - 0.38, max(rev_tot) * 1.04, "Forecast →", fontsize=8.5, color=SLATE, fontweight="bold")

for bar, val in zip(bars, rev_tot):
    ax1.text(bar.get_x() + bar.get_width() / 2, val + 95, f"€{val:,.0f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_color(AMBER)
ax2.plot(x, rev_g, color=AMBER, marker="o", linewidth=2.2, markersize=6, label="Net Revenue YoY Growth (%)", zorder=5)
for xi, gv in zip(x, rev_g):
    ax2.text(xi, gv + 1.4, f"{gv:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=AMBER)

ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YEARS_9)
ax1.set_ylabel("Net Revenue (€ Millions)", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax1.set_ylim(0, max(rev_tot) * 1.18)
ax2.set_ylabel("YoY Net Revenue Growth (%)", color=AMBER)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(0, max(rev_g) * 1.32)

# Custom legend
from matplotlib.patches import Patch
from matplotlib.lines import Line2D
handles = [
    Patch(facecolor=NAVY, label="Historical Net Revenue (FY22A–FY25A)"),
    Patch(facecolor=STEEL, label="Projected Net Revenue (FY26E–FY30E)"),
    Line2D([0], [0], color=AMBER, marker="o", lw=2, label="YoY Net Revenue Growth (%)"),
]
ax1.legend(handles=handles, loc="upper left", fontsize=8.2)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Net Revenue Trajectory & YoY Growth (FY2022A–FY2030E)",
    "Base Case Models 18.0% 5-Year Net Revenue CAGR (€2.36B in FY25A to €5.40B by FY30E)"
)
save_fig(fig, "chart_02_net_revenue_and_growth.png")

# ---------------------------------------------------------------------------
# CHART 03: Net Revenue by Commercial Pillar (Stacked Area)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 4.7))
style_ax(ax)
ax.stackplot(
    x, rev_dig, rev_uc, rev_plat,
    labels=["Digital (Online Enterprise)", "Unified Commerce (Omnichannel & POS)", "Platforms (SaaS & Marketplaces)"],
    colors=[NAVY, TEAL, AMBER], alpha=0.90, edgecolor="white", linewidth=0.8
)
ax.axvline(FORECAST_IDX - 0.5, color="#1E293B", linestyle="--", linewidth=1.0, alpha=0.7)
ax.text(FORECAST_IDX - 0.42, max(rev_tot) * 1.02, "Forecast →", fontsize=8.5, color="#1E293B", fontweight="bold")

# Annotate FY22A, FY25A, FY30E shares (inset inside polygon edges)
for idx, x_lbl, ha_lbl in [(0, 0.14, "left"), (3, 3.0, "center"), (8, 7.86, "right")]:
    tot = rev_tot[idx]
    ax.text(idx, tot + 95, f"€{tot:,.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    p_d = rev_dig[idx] / tot * 100
    p_u = rev_uc[idx] / tot * 100
    p_p = rev_plat[idx] / tot * 100
    ax.text(x_lbl, rev_dig[idx] * 0.50, f"{p_d:.0f}%", ha=ha_lbl, va="center", fontsize=8, fontweight="bold", color="white")
    ax.text(x_lbl, rev_dig[idx] + rev_uc[idx] * 0.50, f"{p_u:.0f}%", ha=ha_lbl, va="center", fontsize=8, fontweight="bold", color="white")
    if p_p >= 7:
        ax.text(x_lbl, rev_dig[idx] + rev_uc[idx] + rev_plat[idx] * 0.50, f"{p_p:.0f}%", ha=ha_lbl, va="center", fontsize=7.8, fontweight="bold", color="white")

ax.set_xticks(x)
ax.set_xticklabels(SHORT_YEARS_9)
ax.set_ylabel("Net Revenue (€ Millions)")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax.set_ylim(0, max(rev_tot) * 1.15)
ax.legend(loc="upper left", fontsize=8.5)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Net Revenue Mix Shift by Commercial Pillar (FY2022A–FY2030E)",
    "Unified Commerce & Platforms Expand from 35% (FY22A) to 55% (FY30E) of Total Net Revenue"
)
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")

# ---------------------------------------------------------------------------
# CHART 04: Net Revenue by Geography (Stacked Bar)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 4.7))
style_ax(ax)
b1 = np.array(rev_emea)
b2 = np.array(rev_na)
b3 = np.array(rev_apac)
b4 = np.array(rev_latam)
w = 0.58
ax.bar(x, b1, width=w, label="EMEA", color=NAVY, edgecolor="white", linewidth=0.5)
ax.bar(x, b2, width=w, bottom=b1, label="North America", color=STEEL, edgecolor="white", linewidth=0.5)
ax.bar(x, b3, width=w, bottom=b1+b2, label="Asia-Pacific (APAC)", color=TEAL, edgecolor="white", linewidth=0.5)
ax.bar(x, b4, width=w, bottom=b1+b2+b3, label="Latin America (LatAm)", color=AMBER, edgecolor="white", linewidth=0.5)
ax.axvline(FORECAST_IDX - 0.5, color=SLATE, linestyle="--", linewidth=1.0, alpha=0.7)

for idx in [0, 3, 5, 8]:
    tot = rev_tot[idx]
    ax.text(idx, tot + 95, f"€{tot:,.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(idx, b1[idx] * 0.5, f"{b1[idx]/tot*100:.0f}%", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
    ax.text(idx, b1[idx] + b2[idx] * 0.5, f"{b2[idx]/tot*100:.0f}%", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")

ax.set_xticks(x)
ax.set_xticklabels(SHORT_YEARS_9)
ax.set_ylabel("Net Revenue (€ Millions)")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax.set_ylim(0, max(rev_tot) * 1.15)
ax.legend(loc="upper left", ncol=2, fontsize=8.3)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Geographic Net Revenue Mix (FY2022A–FY2030E)",
    "North America Expands from 26.8% (FY25A) to 31.5% (FY30E) as U.S. Enterprise & Platform Wins Scale"
)
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")

# ---------------------------------------------------------------------------
# CHART 05: Processed Volume by Pillar & Blended Take Rate (Dual Axis)
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
style_ax(ax1)
vd, vu, vp = np.array(vol_dig), np.array(vol_uc), np.array(vol_plat)
ax1.bar(x, vd, width=0.56, label="Digital Volume (€B)", color=NAVY, edgecolor="white", lw=0.5)
ax1.bar(x, vu, width=0.56, bottom=vd, label="Unified Commerce Volume (€B)", color=TEAL, edgecolor="white", lw=0.5)
ax1.bar(x, vp, width=0.56, bottom=vd+vu, label="Platforms Volume (€B)", color=AMBER, edgecolor="white", lw=0.5)
ax1.axvline(FORECAST_IDX - 0.5, color=SLATE, linestyle="--", linewidth=1.0, alpha=0.7)

for xi, vt in zip(x, vol_tot):
    ax1.text(xi, vt + 65, f"€{vt/1000:.2f}T" if vt >= 1000 else f"€{vt:.0f}B",
             ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)

ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_color(CRIMSON)
ax2.plot(x, tr_blend, color=CRIMSON, marker="s", linewidth=2.1, markersize=5.5, label="Blended Net Take Rate (bps)")
for xi, trv in zip(x, tr_blend):
    ax2.text(xi, trv + 0.25, f"{trv:.1f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=CRIMSON)

ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YEARS_9)
ax1.set_ylabel("Processed Volume (€ Billions)", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
ax1.set_ylim(0, max(vol_tot) * 1.22)
ax2.set_ylabel("Blended Implied Net Take Rate (bps)", color=CRIMSON)
ax2.set_ylim(10, 21.5)

h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=7.8)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Total Processed Volume (€B) & Blended Take Rate (bps)",
    "Volume Scales from €1.39T (FY25A) to €3.44T (FY30E) While Tiered Pricing Modestly Compresses Yield (17.0 -> 15.7 bps)"
)
save_fig(fig, "chart_05_processed_volume_and_take_rate.png")

# ---------------------------------------------------------------------------
# CHART 06: Implied Net Take Rate Evolution by Commercial Pillar (bps)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.8, 4.5))
style_ax(ax)
ax.plot(x, tr_uc, color=TEAL, marker="o", linewidth=2.3, label="Unified Commerce (POS, Omnichannel & Talon.One)")
ax.plot(x, tr_dig, color=NAVY, marker="s", linewidth=2.3, label="Digital (Enterprise Online & Uplift/Orb)")
ax.plot(x, tr_blend, color=SLATE, linestyle="--", marker="^", linewidth=1.6, label="Blended Consolidated Take Rate")
ax.plot(x, tr_plat, color=AMBER, marker="D", linewidth=2.3, label="Platforms (SaaS, Marketplaces & Embedded Finance)")
ax.axvline(FORECAST_IDX - 0.5, color=SLATE, linestyle=":", linewidth=1.1)

for idx in [0, 3, 4, 8]:
    ax.annotate(f"{tr_uc[idx]:.1f}", (idx, tr_uc[idx]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.annotate(f"{tr_dig[idx]:.1f}", (idx, tr_dig[idx]), xytext=(0, -12), textcoords="offset points", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.annotate(f"{tr_plat[idx]:.1f}", (idx, tr_plat[idx]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=7.8, fontweight="bold", color=AMBER)

ax.set_xticks(x)
ax.set_xticklabels(SHORT_YEARS_9)
ax.set_ylabel("Implied Net Take Rate (Basis Points)")
ax.set_ylim(10, 20.8)
ax.legend(loc="lower left", ncol=2, fontsize=8.0)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Implied Net Take Rate by Commercial Pillar (FY2022A–FY2030E)",
    "Unified Commerce & Talon.One Software Attach Offset Enterprise Tiered Volume Compression in Digital"
)
save_fig(fig, "chart_06_pillar_take_rate_evolution.png")

# ---------------------------------------------------------------------------
# CHART 07: IFRS EBITDA & EBIT Margin Trajectory (FY22A–FY30E)
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
style_ax(ax1)
bars = ax1.bar(x, ebitda, width=0.55, color=[NAVY if i < FORECAST_IDX else STEEL for i in range(len(x))], alpha=0.88, label="IFRS EBITDA (€M)")
ax1.axvline(FORECAST_IDX - 0.5, color=SLATE, linestyle="--", linewidth=1.0, alpha=0.7)

for bar, val in zip(bars, ebitda):
    ax1.text(bar.get_x() + bar.get_width()/2, val + 55, f"€{val:,.0f}M", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)

ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, ebitda_m, color=GREEN, marker="o", linewidth=2.4, label="EBITDA Margin (% Net Rev)")
ax2.plot(x, ebit_m, color=AMBER, marker="s", linestyle="--", linewidth=2.0, label="EBIT Margin (% Net Rev, SBC Expensed)")

for xi, em in zip(x, ebitda_m):
    ax2.text(xi, em + 1.1, f"{em:.1f}%", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=GREEN)

ax2.annotate("2023 Hiring\nTrough (45.7%)", xy=(1, ebitda_m[1]), xytext=(1.35, 36),
             fontsize=7.6, fontweight="bold", color=CRIMSON,
             arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=0.9))
ax2.annotate("FY26E Reinvestment\nReset (50.0% Guide)", xy=(4, ebitda_m[4]), xytext=(3.8, 37.5),
             fontsize=7.6, fontweight="bold", color=AMBER,
             arrowprops=dict(arrowstyle="->", color=AMBER, lw=0.9))

ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YEARS_9)
ax1.set_ylabel("IFRS EBITDA (€ Millions)", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax1.set_ylim(0, max(ebitda) * 1.25)
ax2.set_ylabel("Margin (% of Net Revenue)")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(28, 63)

h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.0)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — IFRS EBITDA (€M) & Operating Margin Trajectory (FY2022A–FY2030E)",
    "Operating Leverage Restores EBITDA Margin from 50.0% (FY26E) to 55.0% by FY30E With SBC Strictly Expensed"
)
save_fig(fig, "chart_07_ebitda_ebit_margin_trajectory.png")

# ---------------------------------------------------------------------------
# CHART 08: Operating Expense & SBC Intensity (% of Net Revenue)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 4.5))
style_ax(ax)
emp_pct = np.array([e / r * 100 for e, r in zip(emp_ex_sbc, rev_tot)])
sbc_pct = np.array([s / r * 100 for s, r in zip(sbc, rev_tot)])
oth_pct = np.array([o / r * 100 for o, r in zip(oth_opex, rev_tot)])
da_pct = np.array([d / r * 100 for d, r in zip(da, rev_tot)])

ax.bar(x, emp_pct, width=0.56, label="Employee Benefits (ex-SBC)", color=NAVY, edgecolor="white", lw=0.5)
ax.bar(x, sbc_pct, width=0.56, bottom=emp_pct, label="Stock-Based Compensation (Real IFRS Expense)", color=CRIMSON, edgecolor="white", lw=0.5)
ax.bar(x, oth_pct, width=0.56, bottom=emp_pct+sbc_pct, label="Other Operating Expenses (IT, S&M, 1% SDG)", color=STEEL, edgecolor="white", lw=0.5)
ax.bar(x, da_pct, width=0.56, bottom=emp_pct+sbc_pct+oth_pct, label="Depreciation & Amortization", color=AMBER, edgecolor="white", lw=0.5)
ax.axvline(FORECAST_IDX - 0.5, color=SLATE, linestyle="--", linewidth=1.0)

tot_opex_pct = emp_pct + sbc_pct + oth_pct + da_pct
for xi, tp in zip(x, tot_opex_pct):
    ax.text(xi, tp + 0.8, f"{tp:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#1E293B")

ax.set_xticks(x)
ax.set_xticklabels(SHORT_YEARS_9)
ax.set_ylabel("% of Net Revenue")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(0, 68)
ax.legend(loc="upper right", ncol=2, fontsize=7.8)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Operating Expense Decomposition & SBC Intensity (% Net Revenue)",
    "Disciplined Compensation (SBC Capped at ~3.0% of Net Revenue vs. 10%–15% at U.S. Fintech Peers)"
)
save_fig(fig, "chart_08_opex_and_sbc_intensity.png")

# ---------------------------------------------------------------------------
# CHART 09: Management FCF, DCF UFCF & EBITDA-to-FCF Conversion
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
style_ax(ax1)
w = 0.36
ax1.bar(x - w/2, mgmt_fcf, width=w, color=NAVY, label="Management FCF (EBITDA - CapEx - Leases, €M)")
# Align UFCF (FY25A..FY30E -> indices 3..8)
x_ufcf = np.arange(3, 9)
ax1.bar(x_ufcf + w/2, ufcf_6, width=w, color=TEAL, label="DCF Unlevered FCF (NOPAT + D&A - CapEx - ΔNWC, €M)")
ax1.axvline(FORECAST_IDX - 0.5, color=SLATE, linestyle="--", linewidth=1.0)

for xi, fv in zip(x, mgmt_fcf):
    ax1.text(xi - w/2, fv + 35, f"€{fv:,.0f}", ha="center", va="bottom", fontsize=6.8, fontweight="bold", color=NAVY)
for xi, uv in zip(x_ufcf, ufcf_6):
    ax1.text(xi + w/2, uv + 35, f"€{uv:,.0f}", ha="center", va="bottom", fontsize=6.8, fontweight="bold", color=TEAL)

ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, fcf_conv, color=GREEN, marker="o", linewidth=2.2, label="Mgmt FCF / EBITDA Conversion (%)")
for xi, cv in zip(x, fcf_conv):
    ax2.text(xi, cv + 1.3, f"{cv:.0f}%", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=GREEN)

ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YEARS_9)
ax1.set_ylabel("Free Cash Flow (€ Millions)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax1.set_ylim(0, max(mgmt_fcf) * 1.24)
ax2.set_ylabel("EBITDA-to-FCF Conversion (%)", color=GREEN)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(55, 102)

h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=7.8)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Free Cash Flow Generation & EBITDA-to-FCF Conversion",
    "Asset-Light Platform Converts >82%–89% of EBITDA to Management FCF; DCF UFCF Excludes Float Interest"
)
save_fig(fig, "chart_09_fcf_and_conversion.png")

# ---------------------------------------------------------------------------
# CHART 10: Capital Expenditures & CapEx Intensity (% Net Revenue)
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(8.8, 4.4))
style_ax(ax1)
bar_cols_cx = [NAVY if i < 4 else (AMBER if i == 4 else STEEL) for i in range(len(x))]
bars = ax1.bar(x, capex, width=0.55, color=bar_cols_cx, edgecolor="white", lw=0.6)
ax1.axvline(FORECAST_IDX - 0.5, color=SLATE, linestyle="--", lw=1.0)
for bar, val in zip(bars, capex):
    ax1.text(bar.get_x() + bar.get_width()/2, val + 4.5, f"€{val:.0f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, capex_pct, color=CRIMSON, marker="D", linewidth=2.1, label="CapEx % of Net Revenue")
ax2.axhline(5.0, color=SLATE, linestyle=":", linewidth=1.2, label="Long-Term Guidance Ceiling (~5.0%)")
for xi, cp in zip(x, capex_pct):
    ax2.text(xi, cp + 0.25, f"{cp:.1f}%", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=CRIMSON)

ax1.annotate("FY26E 7.0% Guide:\n2027 DC Pull-Forward", xy=(4, capex[4]), xytext=(2.2, 235),
             fontsize=8, fontweight="bold", color=AMBER,
             bbox=dict(boxstyle="round,pad=0.25", fc="#FFFBEB", ec=AMBER, lw=0.8),
             arrowprops=dict(arrowstyle="->", color=AMBER, lw=1.0))

ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YEARS_9)
ax1.set_ylabel("Capital Expenditures (€ Millions)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax1.set_ylim(0, max(capex) * 1.25)
ax2.set_ylabel("CapEx % of Net Revenue", color=CRIMSON)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(0, 10.5)
ax2.legend(loc="upper left", fontsize=8.2)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Capital Expenditures & CapEx Intensity (FY2022A–FY2030E)",
    "Temporary FY26E Spike to 7.0% of Net Revenue Reflects 2027 Data Center Hardware Pull-Forward; Normalizes to ~4.8%"
)
save_fig(fig, "chart_10_capex_and_intensity.png")

# ---------------------------------------------------------------------------
# CHART 11: Payments-Bank Cash Decomposition (Own vs Restricted vs Merchant Float)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.2, 4.7))
style_ax(ax)
labels_c = SHORT_YEARS_9[:4] + ["H1'26A"] + SHORT_YEARS_9[4:]
own_c = np.array(cash_own[:4] + [h1_own] + cash_own[4:]) / 1000.0
res_c = np.array(cash_res[:4] + [h1_res] + cash_res[4:]) / 1000.0
flt_c = np.array(cash_float[:4] + [h1_float] + cash_float[4:]) / 1000.0
xc = np.arange(len(labels_c))

ax.bar(xc, own_c, width=0.58, color=GREEN, label="Adyen Own Unrestricted Corporate Cash (Included in EV Bridge)")
ax.bar(xc, res_c, width=0.58, bottom=own_c, color=AMBER, label="Restricted Regulatory / Guarantee Cash (Excluded from EV)")
ax.bar(xc, flt_c, width=0.58, bottom=own_c+res_c, color="#CBD5E1", edgecolor="#94A3B8", hatch="//",
       label="Pass-Through Merchant Settlement Float (Strictly Excluded from EV)")
ax.axvline(4.5, color=SLATE, linestyle="--", lw=1.0)

for idx in [0, 3, 4, 5, 9]:
    tot = own_c[idx] + res_c[idx] + flt_c[idx]
    ax.text(idx, tot + 0.45, f"€{tot:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#1E293B")
    ax.text(idx, own_c[idx] * 0.5, f"€{own_c[idx]:.1f}B", ha="center", va="center", fontsize=7.5, fontweight="bold", color="white")

ax.annotate("H1'26A Pro Forma M&A:\n€4.27B Own Unrestricted\n(€7.49B Float Excluded!)",
            xy=(4, own_c[4]), xytext=(1.1, 17.5),
            fontsize=8, fontweight="bold", color=GREEN,
            bbox=dict(boxstyle="round,pad=0.3", fc="#F0FDF4", ec=GREEN, lw=0.9),
            arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.0))

ax.set_xticks(xc)
ax.set_xticklabels(labels_c)
ax.set_ylabel("Total IFRS Cash & Equivalents (€ Billions)")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
ax.set_ylim(0, 32)
ax.legend(loc="upper left", fontsize=8.0)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Payments-Bank Accounting — Adyen Own Cash vs. Pass-Through Merchant Float",
    "Excluding €7.49B Merchant Settlement Float Corrects Naive Data-Terminal EV by +€8.3B (True EV €24.2B vs. €15.9B)"
)
save_fig(fig, "chart_11_payments_bank_cash_decomposition.png")

# ---------------------------------------------------------------------------
# CHART 12: Core Operating EBIT vs. Float Finance Income (FY22A–FY30E)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 4.5))
style_ax(ax)
eb_arr = np.array(ebit)
fi_arr = np.array(fin_inc)
ax.bar(x, eb_arr, width=0.56, color=NAVY, label="Core Operating EBIT (Included in DCF UFCF)")
ax.bar(x, fi_arr, width=0.56, bottom=eb_arr, color=TEAL, label="Float & Own-Cash Finance Income (Excluded from DCF UFCF — Conservatism)")
ax.axvline(FORECAST_IDX - 0.5, color=SLATE, linestyle="--", lw=1.0)

for xi, ebv, fiv in zip(x, eb_arr, fi_arr):
    tot = ebv + fiv
    share = fiv / tot * 100
    ax.text(xi, tot + 45, f"{share:.0f}%\nfloat", ha="center", va="bottom", fontsize=7.0, fontweight="bold", color=TEAL)

ax.set_xticks(x)
ax.set_xticklabels(SHORT_YEARS_9)
ax.set_ylabel("EUR Millions")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax.set_ylim(0, (eb_arr + fi_arr).max() * 1.18)
ax.legend(loc="upper left", fontsize=8.2)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Core Operating EBIT vs. Below-the-Line Float Interest Income",
    "Float Interest Represents ~14%–19% of Pre-Tax Profit; DCF Conservatively Excludes Float Interest from UFCF"
)
save_fig(fig, "chart_12_float_interest_income_vs_ebit.png")

# ---------------------------------------------------------------------------
# CHART 13: Bear / Base / Bull Net Revenue & EBITDA Comparison (FY26E–FY30E)
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.5))
fy_proj = ["'26E", "'27E", "'28E", "'29E", "'30E"]
xp = np.arange(len(fy_proj))

style_ax(ax1)
ax1.plot(xp, bull_rev, color=GREEN, marker="^", lw=2.3, label=f"Bull Case (22.8% CAGR; FY30E €{bull_rev[-1]:,.0f}M)")
ax1.plot(xp, base_rev, color=NAVY, marker="o", lw=2.5, label=f"Base Case (18.0% CAGR; FY30E €{base_rev[-1]:,.0f}M)")
ax1.plot(xp, bear_rev, color=CRIMSON, marker="v", lw=2.3, label=f"Bear Case (11.0% CAGR; FY30E €{bear_rev[-1]:,.0f}M)")
ax1.fill_between(xp, bear_rev, bull_rev, color=STEEL, alpha=0.10)
ax1.set_xticks(xp); ax1.set_xticklabels(fy_proj)
ax1.set_title("Projected Net Revenue (€M)", fontsize=10.5, color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax1.set_ylim(2000, 7400)
ax1.legend(loc="upper left", fontsize=7.6)

style_ax(ax2)
ax2.plot(xp, bull_ebitda, color=GREEN, marker="^", lw=2.3, label=f"Bull Case (FY30E 57.0% Margin; €{bull_ebitda[-1]:,.0f}M)")
ax2.plot(xp, base_ebitda, color=NAVY, marker="o", lw=2.5, label=f"Base Case (FY30E 55.0% Margin; €{base_ebitda[-1]:,.0f}M)")
ax2.plot(xp, bear_ebitda, color=CRIMSON, marker="v", lw=2.3, label=f"Bear Case (FY30E 48.5% Margin; €{bear_ebitda[-1]:,.0f}M)")
ax2.fill_between(xp, bear_ebitda, bull_ebitda, color=STEEL, alpha=0.10)
ax2.set_xticks(xp); ax2.set_xticklabels(fy_proj)
ax2.set_title("Projected IFRS EBITDA (€M)", fontsize=10.5, color=NAVY)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax2.set_ylim(1000, 4400)
ax2.legend(loc="upper left", fontsize=7.6)

plt.subplots_adjust(top=0.82, bottom=0.16, wspace=0.22)
add_title_and_footer(
    fig,
    "Adyen N.V. — Bear / Base / Bull Scenario Operating Trajectories (FY2026E–FY2030E)",
    "Live Scenario Manager Spread: FY30E Net Revenue Ranges from €3.99B (Bear) to €6.61B (Bull)"
)
save_fig(fig, "chart_13_bear_base_bull_revenue_ebitda.png")

# ---------------------------------------------------------------------------
# CHART 14: Global Enterprise Payments TAM & Adyen Penetration Runway
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.5))
style_ax(ax1)
pillars = ["Global Digital\nEnterprise", "Global Unified\nCommerce", "Global SaaS &\nPlatforms"]
sam_t = [11.5, 16.0, 6.5]  # € Trillions addressable SAM (Research Doc Sec 8)
ady_25_t = [0.744, 0.442, 0.209]  # FY25A €T
pen_pct = [a / s * 100 for a, s in zip(ady_25_t, sam_t)]
x_tam = np.arange(len(pillars))
bars1 = ax1.bar(x_tam, sam_t, width=0.52, color="#CBD5E1", label="Addressable SAM (€T)")
bars2 = ax1.bar(x_tam, ady_25_t, width=0.52, color=NAVY, label="Adyen FY25A Volume (€T)")
for xi, s, a, p in zip(x_tam, sam_t, ady_25_t, pen_pct):
    ax1.text(xi, s + 0.35, f"€{s:.1f}T SAM\n(Adyen: {p:.1f}%)", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_xticks(x_tam); ax1.set_xticklabels(pillars)
ax1.set_ylabel("Annual Payment Volume (€ Trillions)")
ax1.set_title("Global Enterprise Volume SAM vs. Adyen FY25A", fontsize=10, color=NAVY)
ax1.set_ylim(0, 19.5)
ax1.legend(loc="upper right", fontsize=7.8)

style_ax(ax2)
emb_cats = ["SMB Capital &\nCash Advances", "Commercial\nIssuing", "Business\nAccounts", "Loyalty & AI\nBilling (M&A)"]
emb_tam = [48, 36, 25, 18]  # €B revenue TAM (~€127B total across embedded finance + Talon.One/Orb adjacencies)
bars_e = ax2.barh(emb_cats[::-1], emb_tam[::-1], height=0.55, color=[AMBER, TEAL, STEEL, NAVY])
for bar, val in zip(bars_e, emb_tam[::-1]):
    ax2.text(val + 1.0, bar.get_y() + bar.get_height()/2, f"€{val}B", va="center", ha="left", fontsize=8.5, fontweight="bold", color=NAVY)
ax2.set_xlabel("Estimated Global Revenue TAM (€ Billions)")
ax2.set_title("Adyen Embedded Finance & Software TAM (~€127B)", fontsize=10, color=NAVY)
ax2.set_xlim(0, 58)

plt.subplots_adjust(top=0.82, bottom=0.16, wspace=0.28)
add_title_and_footer(
    fig,
    "Adyen N.V. — Massive Untapped Global Payments (~4% Share) & Embedded Finance TAM",
    "€34T Enterprise Processing SAM Plus ~€127B Embedded Finance, Loyalty (Talon.One) & AI Billing (Orb) Runway",
    "Source: Adyen Investor Day 2025, BCG/McKinsey Global Payments Reports, Analyst Estimates [ASSUMPTION] | As of Nov 28, 2026 | DRAFT"
)
save_fig(fig, "chart_14_global_payments_tam_and_share.png")

# ---------------------------------------------------------------------------
# CHART 15: Peer Operating Benchmarking — Revenue Growth vs. EBITDA Margin (Rule of X)
# ---------------------------------------------------------------------------
peers = []
for r in range(8, 17):
    peers.append({
        "name": ws_comp.cell(r, 1).value,
        "ticker": ws_comp.cell(r, 2).value,
        "ev": float(ws_comp.cell(r, 5).value),
        "margin": float(ws_comp.cell(r, 8).value) * 100,
        "growth": float(ws_comp.cell(r, 9).value) * 100,
        "ev_ebitda": float(ws_comp.cell(r, 11).value),
        "pe": float(ws_comp.cell(r, 12).value),
        "is_adyen": False,
    })
# Add Adyen (Row 25)
peers.append({
    "name": "Adyen N.V.",
    "ticker": "ADYEN.AS",
    "ev": float(ws_comp.cell(25, 5).value),
    "margin": float(ws_comp.cell(25, 8).value) * 100,
    "growth": float(ws_comp.cell(25, 9).value) * 100,
    "ev_ebitda": float(ws_comp.cell(25, 11).value),
    "pe": float(ws_comp.cell(25, 12).value),
    "is_adyen": True,
})

fig, ax = plt.subplots(figsize=(9.2, 5.0))
style_ax(ax, grid_axis="both")

# Rule of 40 and Rule of 70 diagonal lines
gx = np.linspace(0, 45, 100)
ax.plot(gx, 40 - gx, color=SLATE, linestyle=":", lw=1.1, alpha=0.8)
ax.text(30.5, 11, "Rule of 40", fontsize=8, color=SLATE, rotation=-27)
ax.plot(gx, 70 - gx, color=GREEN, linestyle="--", lw=1.1, alpha=0.8)
ax.text(28, 43.5, "Rule of 70 (Elite Tier)", fontsize=8, color=GREEN, fontweight="bold", rotation=-27)

for p in peers:
    sz = max(70, min(650, np.sqrt(p["ev"]) * 0.72))
    col = AMBER if p["is_adyen"] else (NAVY if p["ticker"] in ("V", "MA", "CPAY") else STEEL)
    edge = "#1E293B" if p["is_adyen"] else "white"
    lw = 2.0 if p["is_adyen"] else 0.9
    ax.scatter(p["growth"], p["margin"], s=sz, color=col, alpha=0.88, edgecolor=edge, linewidth=lw, zorder=5 if p["is_adyen"] else 3)
    dx, dy = 0.8, 1.5
    if p["ticker"] == "ADYEN.AS":
        dx, dy = 1.0, 2.5
        lbl = f"ADYEN.AS\n(Rule of {p['growth']+p['margin']:.0f})"
    elif p["ticker"] == "MA":
        dx, dy = 1.4, -3.5
        lbl = "MA"
    elif p["ticker"] == "V":
        dx, dy = -3.8, 1.2
        lbl = "V"
    elif p["ticker"] == "FOUR":
        dx, dy = 0.6, -4.5
        lbl = "FOUR"
    elif p["ticker"] == "PYPL":
        dx, dy = 0.8, 2.2
        lbl = "PYPL"
    elif p["ticker"] == "NEXI.MI":
        dx, dy = 0.8, -3.8
        lbl = "NEXI.MI"
    else:
        lbl = p["ticker"]
    ax.text(p["growth"] + dx, p["margin"] + dy, lbl,
            fontsize=8.5 if p["is_adyen"] else 8,
            fontweight="bold" if p["is_adyen"] else "semibold",
            color=CRIMSON if p["is_adyen"] else "#1E293B", zorder=6)

ax.set_xlabel("YoY Revenue Growth (%)")
ax.set_ylabel("EBITDA Margin (%)")
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_xlim(-2, 46)
ax.set_ylim(0, 80)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Global Payments Peer Benchmarking — Growth vs. EBITDA Margin (Bubble = EV)",
    "Adyen Achieves Rule of 71 (21.2% Net Rev Growth + 50.0% EBITDA Margin) — Only Visa, Mastercard & Corpay Match",
    "Source: Yahoo Finance (Nov 27, 2026), Company Filings, Analyst Model (Adyen FY26E / True Corporate EV) | DRAFT"
)
save_fig(fig, "chart_15_peer_rule_of_x_benchmarking.png")

# ---------------------------------------------------------------------------
# CHART 16: Peer Valuation Multiples Comparison (EV/EBITDA & Forward P/E)
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))

df_p = pd.DataFrame(peers)
df_ev = df_p.sort_values("ev_ebitda", ascending=True)
med_ev = float(ws_comp.cell(20, 11).value)
hq_ev = float(ws_comp.cell(23, 11).value)

style_ax(ax1, grid_axis="x")
cols1 = [AMBER if t == "ADYEN.AS" else NAVY for t in df_ev["ticker"]]
bars1 = ax1.barh(df_ev["ticker"], df_ev["ev_ebitda"], height=0.62, color=cols1)
ax1.axvline(med_ev, color=SLATE, linestyle="--", lw=1.2, label=f"All-Peer Median ({med_ev:.1f}x)")
ax1.axvline(hq_ev, color=GREEN, linestyle=":", lw=1.5, label=f"HQ Compounder Med ({hq_ev:.1f}x)")
for bar, val in zip(bars1, df_ev["ev_ebitda"]):
    ax1.text(val + 0.4, bar.get_y() + bar.get_height()/2, f"{val:.1f}x", va="center", fontsize=8, fontweight="bold", color="#1E293B")
ax1.set_title("EV / EBITDA (Adyen FY26E True EV)", fontsize=10, color=NAVY)
ax1.set_xlim(0, 36.5)
ax1.legend(loc="lower right", fontsize=7.3)

df_pe = df_p.sort_values("pe", ascending=True)
med_pe = float(ws_comp.cell(20, 12).value)
hq_pe = float(ws_comp.cell(23, 12).value)

style_ax(ax2, grid_axis="x")
cols2 = [AMBER if t == "ADYEN.AS" else STEEL for t in df_pe["ticker"]]
bars2 = ax2.barh(df_pe["ticker"], df_pe["pe"], height=0.62, color=cols2)
ax2.axvline(med_pe, color=SLATE, linestyle="--", lw=1.2, label=f"All-Peer Median ({med_pe:.1f}x)")
ax2.axvline(hq_pe, color=GREEN, linestyle=":", lw=1.5, label=f"HQ Compounder Med ({hq_pe:.1f}x)")
for bar, val in zip(bars2, df_pe["pe"]):
    ax2.text(val + 0.4, bar.get_y() + bar.get_height()/2, f"{val:.1f}x", va="center", fontsize=8, fontweight="bold", color="#1E293B")
ax2.set_title("Forward P/E (Adyen FY27E Diluted EPS)", fontsize=10, color=NAVY)
ax2.set_xlim(0, 33.5)
ax2.legend(loc="lower right", fontsize=7.3)

plt.subplots_adjust(top=0.82, bottom=0.15, wspace=0.25)
add_title_and_footer(
    fig,
    "Comparable Company Valuation Multiples — EV/EBITDA & Forward P/E",
    "Adyen Trades at 16.9x FY26E True EV/EBITDA & 20.7x FY27E P/E — A 34% Discount to High-Quality Compounders (25.4x)",
    "Source: Yahoo Finance (Nov 27, 2026), Company Filings, Analyst Model | EUR FX 1.0939 | DRAFT"
)
save_fig(fig, "chart_16_peer_valuation_multiples.png")

# ---------------------------------------------------------------------------
# CHART 17: DCF Enterprise-to-Equity Value Bridge Waterfall (Perpetuity Base)
# ---------------------------------------------------------------------------
pv_fcf = float(ws_dcf.cell(48, 3).value) / 1000.0
pv_tv = float(ws_dcf.cell(49, 3).value) / 1000.0
ev_dcf = float(ws_dcf.cell(50, 3).value) / 1000.0
leases = float(ws_dcf.cell(51, 3).value) / 1000.0  # negative
own_cash = float(ws_dcf.cell(54, 3).value) / 1000.0
fvpl = float(ws_dcf.cell(55, 3).value) / 1000.0
eq_val = float(ws_dcf.cell(56, 3).value) / 1000.0
perp_px = float(ws_dcf.cell(58, 3).value)

fig, ax = plt.subplots(figsize=(9.2, 4.6))
style_ax(ax)
steps = [
    "PV Explicit\nUFCF ('26-'30E)",
    "PV Terminal\nValue (g=3.0%)",
    "Implied\nEnterprise Value",
    "Less: IFRS 16\nLeases",
    "Plus: Own\nUnrestr. Cash",
    "Implied\nEquity Value",
]
vals_w = [pv_fcf, pv_tv, ev_dcf, leases, own_cash + fvpl, eq_val]
bottoms = [0, pv_fcf, 0, ev_dcf + leases, ev_dcf + leases, 0]
heights = [pv_fcf, pv_tv, ev_dcf, abs(leases), own_cash + fvpl, eq_val]
colors_w = [STEEL, NAVY, "#334155", CRIMSON, GREEN, AMBER]

xw = np.arange(len(steps))
bars_w = ax.bar(xw, heights, bottom=bottoms, width=0.55, color=colors_w, edgecolor="white", lw=0.8)

# Connectors
ax.plot([0.28, 0.72], [pv_fcf, pv_fcf], color=SLATE, ls="--", lw=0.9)
ax.plot([1.28, 1.72], [ev_dcf, ev_dcf], color=SLATE, ls="--", lw=0.9)
ax.plot([2.28, 2.72], [ev_dcf, ev_dcf], color=SLATE, ls="--", lw=0.9)
ax.plot([3.28, 3.72], [ev_dcf+leases, ev_dcf+leases], color=SLATE, ls="--", lw=0.9)
ax.plot([4.28, 4.72], [eq_val, eq_val], color=SLATE, ls="--", lw=0.9)

for xi, b, h, v in zip(xw, bottoms, heights, vals_w):
    top_y = b + h
    lbl = f"-€{abs(v):.2f}B" if v < 0 else f"€{v:.2f}B"
    if xi == 5:
        lbl += f"\n(€{perp_px:,.0f}/sh)"
    ax.text(xi, top_y + 0.65, lbl, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#1E293B")

ax.set_xticks(xw); ax.set_xticklabels(steps, fontsize=8.8)
ax.set_ylabel("Value (€ Billions)")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}B"))
ax.set_ylim(0, eq_val * 1.22)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "DCF Valuation Bridge — Enterprise Value to Equity Value (Perpetuity Base Case)",
    f"WACC = {wacc_val*100:.2f}%, g = 3.00% | Strictly Uses €4.27B Adyen Own Cash (+€0.02B FVPL) & Excludes €7.49B Merchant Float"
)
save_fig(fig, "chart_17_dcf_value_bridge_waterfall.png")

# ---------------------------------------------------------------------------
# CHART 28: 5x5 DCF Sensitivity Heatmap (WACC x Terminal Growth g)
# ---------------------------------------------------------------------------
wacc_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(74, 79)]
g_vals = [float(ws_dcf.cell(73, c).value) * 100 for c in range(3, 8)]
mat_perp = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(74, 79)])

fig, ax = plt.subplots(figsize=(8.6, 5.0))
annot_perp = np.array([[f"€{v:,.0f}\n({(v/current_price-1)*100:+.0f}%)" for v in row] for row in mat_perp])
sns.heatmap(
    mat_perp, ax=ax, annot=annot_perp, fmt="",
    cmap="RdYlGn", center=current_price,
    xticklabels=[f"{g:.2f}%" for g in g_vals],
    yticklabels=[f"{w:.2f}%" for w in wacc_vals],
    linewidths=1.2, linecolor="white",
    cbar_kws={"label": "Implied Share Price (€)", "format": "€%.0f"},
    annot_kws={"fontsize": 8.5, "fontweight": "bold"}
)
# Highlight Base Case center cell (2,2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0, clip_on=False))
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold", labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", labelpad=8)
plt.subplots_adjust(top=0.85, bottom=0.16)
add_title_and_footer(
    fig,
    "DCF Sensitivity Matrix — Perpetuity Growth Method (WACC × Terminal Growth g)",
    f"Implied Share Price (€) & Upside vs. €{current_price:,.2f} Current Price | Highlighted Center Cell = €{mat_perp[2,2]:,.2f} (+16.5%)"
)
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")

# ---------------------------------------------------------------------------
# CHART 29: 5x5 Exit Multiple DCF Sensitivity Heatmap (WACC x Exit EV/EBITDA)
# ---------------------------------------------------------------------------
mult_vals = [float(ws_dcf.cell(82, c).value) for c in range(3, 8)]
mat_exit = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(83, 88)])

fig, ax = plt.subplots(figsize=(8.6, 5.0))
annot_exit = np.array([[f"€{v:,.0f}\n({(v/current_price-1)*100:+.0f}%)" for v in row] for row in mat_exit])
sns.heatmap(
    mat_exit, ax=ax, annot=annot_exit, fmt="",
    cmap="RdYlGn", center=current_price,
    xticklabels=[f"{m:.1f}x" for m in mult_vals],
    yticklabels=[f"{w:.2f}%" for w in wacc_vals],
    linewidths=1.2, linecolor="white",
    cbar_kws={"label": "Implied Share Price (€)", "format": "€%.0f"},
    annot_kws={"fontsize": 8.5, "fontweight": "bold"}
)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0, clip_on=False))
ax.set_xlabel("Terminal Exit EV / FY2030E EBITDA Multiple (Strict EOY Discounting)", fontweight="bold", labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", labelpad=8)
plt.subplots_adjust(top=0.85, bottom=0.16)
add_title_and_footer(
    fig,
    "DCF Sensitivity Matrix — Exit Multiple Method (WACC × Exit EV/EBITDA)",
    f"Implied Share Price (€) & Upside vs. €{current_price:,.2f} | Highlighted Base Case (9.23% / 17.0x) = €{mat_exit[2,2]:,.2f} (+50.2%)"
)
save_fig(fig, "chart_29_dcf_exit_multiple_heatmap.png")

# ---------------------------------------------------------------------------
# CHART 32: Valuation Football Field
# ---------------------------------------------------------------------------
ff_rows = [
    ("DCF — Perpetuity Growth\n(35% Weight | g=2.75–3.25%)", float(ws_val.cell(6,2).value), float(ws_val.cell(6,3).value), float(ws_val.cell(6,4).value), NAVY),
    ("DCF — Exit Multiple\n(35% Weight | 15x–19x '30E)", float(ws_val.cell(7,2).value), float(ws_val.cell(7,3).value), float(ws_val.cell(7,4).value), STEEL),
    ("Comps — EV / FY27E EBITDA\n(20% Weight | 15x–21x)", float(ws_val.cell(8,2).value), float(ws_val.cell(8,3).value), float(ws_val.cell(8,4).value), TEAL),
    ("Comps — Forward P/E\n(10% Weight | 20x–28x '27E)", float(ws_val.cell(9,2).value), float(ws_val.cell(9,3).value), float(ws_val.cell(9,4).value), GREEN),
    ("52-Week Trading Range\n(Reference Only | 0% Wt.)", float(ws_val.cell(10,2).value), float(ws_val.cell(10,3).value), float(ws_val.cell(10,4).value), "#94A3B8"),
]

fig, ax = plt.subplots(figsize=(9.5, 5.0))
style_ax(ax, grid_axis="x")
y_pos = np.arange(len(ff_rows))[::-1]

for yp, (lbl, lo, mid, hi, col) in zip(y_pos, ff_rows):
    ax.barh(yp, hi - lo, left=lo, height=0.46, color=col, alpha=0.85, edgecolor="white", lw=1.0, zorder=3)
    ax.scatter([mid], [yp], color="white", edgecolor="#1E293B", s=55, zorder=5, linewidth=1.4)
    ax.text(lo - 14, yp, f"€{lo:,.0f}", va="center", ha="right", fontsize=8.3, fontweight="bold", color="#334155")
    ax.text(hi + 14, yp, f"€{hi:,.0f}", va="center", ha="left", fontsize=8.3, fontweight="bold", color="#334155")
    ax.text(mid, yp + 0.30, f"Base: €{mid:,.0f}", va="bottom", ha="center", fontsize=7.8, fontweight="bold", color=col if col != "#94A3B8" else "#475569")

ax.axvline(current_price, color=CRIMSON, linestyle="--", linewidth=1.8, zorder=4)
ax.text(current_price, len(ff_rows) - 0.25, f"Current: €{current_price:,.2f}", ha="center", va="bottom",
        fontsize=8.5, fontweight="bold", color=CRIMSON, zorder=9,
        bbox=dict(boxstyle="round,pad=0.25", fc="#FEF2F2", ec=CRIMSON, lw=0.9))

ax.axvline(target_price, color=AMBER, linestyle="-", linewidth=2.0, zorder=4)
ax.text(target_price, len(ff_rows) - 0.25, f"12M Target: €{target_price:,.0f} (+29.7%)", ha="center", va="bottom",
        fontsize=8.5, fontweight="bold", color="#92400E", zorder=9,
        bbox=dict(boxstyle="round,pad=0.25", fc="#FFFBEB", ec=AMBER, lw=1.0))

ax.set_yticks(y_pos)
ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.8, fontweight="semibold")
ax.set_xlabel("Implied Share Price (EUR)")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax.set_xlim(620, 1650)
ax.set_ylim(-0.6, len(ff_rows) + 0.25)
plt.subplots_adjust(top=0.84, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Valuation Football Field (Intrinsic DCF & Peer Multiples)",
    "All Four Core Valuation Methodologies Support €1,023–€1,325 Base Value; Blended 12M Target = €1,145.00 (BUY)"
)
save_fig(fig, "chart_32_valuation_football_field.png")

# ---------------------------------------------------------------------------
# CHART 33: Bear / Base / Bull & Probability-Weighted Target Prices
# ---------------------------------------------------------------------------
bear_tp = float(ws_val.cell(19, 7).value)
base_tp = target_price
bull_tp = float(ws_val.cell(21, 7).value)
pw_tp = float(ws_val.cell(22, 7).value)

fig, ax = plt.subplots(figsize=(8.8, 4.5))
style_ax(ax)
sc_labels = [
    "Bear Case\n(25% Prob.)",
    "Current Price\n(Nov 27, 2026)",
    "Prob.-Weighted\nExpected Value",
    "Base Case\n(55% Prob. | Target)",
    "Bull Case\n(20% Prob.)",
]
sc_vals = [bear_tp, current_price, pw_tp, base_tp, bull_tp]
sc_cols = [CRIMSON, SLATE, TEAL, NAVY, GREEN]
xs = np.arange(len(sc_labels))
bars_s = ax.bar(xs, sc_vals, width=0.52, color=sc_cols, edgecolor="white", lw=0.8)
ax.axhline(current_price, color=SLATE, linestyle="--", lw=1.2, alpha=0.8)

for bar, val, idx in zip(bars_s, sc_vals, range(len(sc_vals))):
    ret = (val / current_price - 1) * 100
    ret_str = "Spot" if idx == 1 else f"({ret:+.1f}%)"
    ax.text(bar.get_x() + bar.get_width()/2, val + 25, f"€{val:,.0f}\n{ret_str}",
            ha="center", va="bottom", fontsize=8.8, fontweight="bold", color="#1E293B")

ax.set_xticks(xs); ax.set_xticklabels(sc_labels, fontsize=8.8, fontweight="semibold")
ax.set_ylabel("Implied Share Price (EUR)")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
ax.set_ylim(0, bull_tp * 1.22)
plt.subplots_adjust(top=0.86, bottom=0.14)
add_title_and_footer(
    fig,
    "Adyen N.V. — Asymmetric Risk/Reward Across Bear, Base & Bull Scenarios",
    "Bull/Bear Skew of ~6.2x Upside-to-Downside (+67.0% Bull vs. -10.7% Bear) Anchors BUY Rating"
)
save_fig(fig, "chart_33_scenario_target_prices.png")

print("ALL 20 CHARTS GENERATED SUCCESSFULLY!")
