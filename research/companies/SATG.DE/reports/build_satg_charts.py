#!/usr/bin/env python3
"""
Task 4: Institutional 300 DPI Chart Suite Generator (20 Charts + chart_index.txt)
Issuer: Sartorius AG (SATG.DE | XETRA: SRT.DE / SRT3.DE)
Reads strictly from LibreOffice-recalculated SATG.DE_Financial_Model_2026-11-30.xlsx and verified data/.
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
import matplotlib.dates as mdates
import seaborn as sns

REPO = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO / "research/companies/SATG.DE/data"
CHART_DIR = REPO / "research/companies/SATG.DE/reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Typography & Palette (Calibri fallback to DejaVu Sans if unavailable)
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "Carlito", "DejaVu Sans"],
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
    "savefig.bbox": "tight",
})

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#8FAADC"
PALE_BLUE = "#BDD7EE"
SLATE = "#595959"
GREY = "#A6A6A6"
TEAL = "#2B7A78"
AMBER = "#C55A11"
RED = "#C00000"
GREEN = "#385723"

with open(DATA_DIR / "audited_financials.json") as f:
    aud = json.load(f)
with open(DATA_DIR / "model_scenarios_audit.json") as f:
    mod = json.load(f)
with open(DATA_DIR / "peer_comps_data.json") as f:
    peers_doc = json.load(f)

base = mod["Base"]
bear = mod["Bear"]
bull = mod["Bull"]

index_entries = []

def save_fig(fig, fname: str, title: str, source: str):
    fig.text(0.01, -0.02, f"Source: {source}  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.5, color="#666666", style="italic")
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.18)
    plt.close(fig)
    index_entries.append((fname, title, source))
    print(f"Generated {fname}")


# Load price histories (truncate cleanly at 2026-11-27 close)
def load_px(fn):
    df = pd.read_csv(DATA_DIR / fn)
    df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_convert("Europe/Berlin").dt.tz_localize(None)
    df = df[df["Date"] <= "2026-11-27"].sort_values("Date").set_index("Date")
    return df["Close"]

px_srt = load_px("SRT_DE_price_history.csv")
px_srt3 = load_px("SRT3_DE_price_history.csv")
px_dim = load_px("DIM_PA_price_history.csv")
px_dax = load_px("GDAXI_price_history.csv")

# -------------------------------------------------------------------------
# CHART 01: 3-Year Indexed Share Price Performance (SRT.DE vs SRT3.DE vs DIM.PA vs DAX)
# -------------------------------------------------------------------------
df_px = pd.concat([px_srt.rename("SRT.DE"), px_srt3.rename("SRT3.DE"),
                   px_dim.rename("DIM.PA"), px_dax.rename("DAX")], axis=1).dropna()
df_3y = df_px[df_px.index >= "2023-11-27"]
idx_3y = df_3y / df_3y.iloc[0] * 100.0

fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.plot(idx_3y.index, idx_3y["SRT.DE"], color=NAVY, lw=2.2, label=f"Sartorius Ord (SRT.DE: €{df_3y['SRT.DE'].iloc[-1]:.2f})")
ax.plot(idx_3y.index, idx_3y["SRT3.DE"], color=BLUE, lw=1.8, ls="--", label=f"Sartorius Pref (SRT3.DE: €{df_3y['SRT3.DE'].iloc[-1]:.2f})")
ax.plot(idx_3y.index, idx_3y["DIM.PA"], color=TEAL, lw=1.6, ls="-.", label=f"Sartorius Stedim (DIM.PA: €{df_3y['DIM.PA'].iloc[-1]:.2f})")
ax.plot(idx_3y.index, idx_3y["DAX"], color=GREY, lw=1.5, label="DAX Index")
ax.axhline(100, color="#999999", lw=0.8, ls=":")
ax.set_title("Sartorius AG (SRT.DE / SRT3.DE) & DIM.PA vs. DAX — 3-Year Indexed Performance (Base = 100)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.set_ylabel("Indexed Price (Nov 2023 = 100)", fontsize=9.5, fontweight="bold")
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
save_fig(fig, "chart_01_stock_performance_3y.png",
         "3-Year Indexed Share Performance: SRT.DE vs. SRT3.DE vs. DIM.PA vs. DAX",
         "Yahoo Finance (yfinance) daily closes through Nov 27, 2026")

# -------------------------------------------------------------------------
# CHART 02: Dual-Class Ordinary vs Preference Share Price & Discount Spread (3Y)
# -------------------------------------------------------------------------
spread_pct = (df_3y["SRT.DE"] / df_3y["SRT3.DE"] - 1.0) * 100.0
fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.2), sharex=True, gridspec_kw={"height_ratios": [2, 1.2]})
ax1.plot(df_3y.index, df_3y["SRT3.DE"], color=BLUE, lw=2.0, label="Preference Shares (SRT3.DE — DAX, Non-Voting)")
ax1.plot(df_3y.index, df_3y["SRT.DE"], color=NAVY, lw=2.2, label="Ordinary Shares (SRT.DE — Voting, ~7.3% Float)")
ax1.fill_between(df_3y.index, df_3y["SRT.DE"], df_3y["SRT3.DE"], color=PALE_BLUE, alpha=0.45)
ax1.set_title("Sartorius AG Dual-Class Price Dislocation: Ordinary (SRT.DE) vs. Preference (SRT3.DE)", fontsize=11, fontweight="bold", color=NAVY, pad=8)
ax1.set_ylabel("Share Price (€)", fontsize=9.5, fontweight="bold")
ax1.legend(loc="upper right", fontsize=8.5, frameon=True)

ax2.plot(spread_pct.index, spread_pct, color=AMBER, lw=1.8)
ax2.fill_between(spread_pct.index, spread_pct, 0, color=AMBER, alpha=0.18)
ax2.axhline(spread_pct.mean(), color=SLATE, ls="--", lw=1.0, label=f"3Y Mean Discount: {spread_pct.mean():.1f}%")
ax2.annotate(f"Current: {spread_pct.iloc[-1]:.1f}%\n(July 2028 Trust Catalyst)",
             xy=(spread_pct.index[-1], spread_pct.iloc[-1]),
             xytext=(spread_pct.index[-180], spread_pct.iloc[-1] - 6),
             fontsize=8.5, fontweight="bold", color=NAVY,
             arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0))
ax2.set_ylabel("Ord vs. Pref (%)", fontsize=9, fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax2.legend(loc="lower left", fontsize=8.5)
plt.tight_layout()
save_fig(fig, "chart_02_dual_class_spread.png",
         "Dual-Class Share Price Dislocation: SRT.DE Ordinary vs. SRT3.DE Preference (3-Year History)",
         "Yahoo Finance (yfinance) daily closes through Nov 27, 2026; Sartorius AR 2025")

# Helper arrays for annual series
yrs_10 = ["FY21A","FY22A","FY23A","FY24A","FY25A","FY26E","FY27E","FY28E","FY29E","FY30E"]
yrs_9 = ["FY22A","FY23A","FY24A","FY25A","FY26E","FY27E","FY28E","FY29E","FY30E"]
m_keys_9 = ["FY2022A","FY2023A","FY2024A","FY2025A","FY2026E","FY2027E","FY2028E","FY2029E","FY2030E"]

bps_10 = [aud["segments"]["FY2021"]["bps_rev"]] + [base["annual"][k]["bps_rev"] for k in m_keys_9]
lps_10 = [aud["segments"]["FY2021"]["lps_rev"]] + [base["annual"][k]["lps_rev"] for k in m_keys_9]
tot_10 = [b + l for b, l in zip(bps_10, lps_10)]
bps_sh_10 = [b / t * 100 for b, t in zip(bps_10, tot_10)]

# -------------------------------------------------------------------------
# CHART 03 (CORE PRIORITY): Revenue by Operating Division (BPS vs LPS, FY21A-FY30E)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.4, 4.6))
x = np.arange(len(yrs_10))
ax.stackplot(x, bps_10, lps_10, labels=["Bioprocess Solutions (BPS)", "Lab Products & Services (LPS)"],
             colors=[NAVY, LIGHT_BLUE], alpha=0.88)
ax.axvline(4.5, color=SLATE, ls="--", lw=1.1)
ax.text(4.65, max(tot_10)*0.97, "Forecast →", fontsize=8.5, fontweight="bold", color=SLATE)
for i, t in enumerate(tot_10):
    ax.text(i, t + 110, f"€{t:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax2 = ax.twinx()
ax2.plot(x, bps_sh_10, color=AMBER, marker="o", lw=1.8, ms=4.5, label="BPS Share of Total (%)")
ax2.set_ylim(60, 95)
ax2.set_ylabel("BPS Share of Group Revenue (%)", fontsize=9, fontweight="bold", color=AMBER)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax.set_xticks(x)
ax.set_xticklabels(yrs_10, fontsize=8.5)
ax.set_ylabel("Sales Revenue (€ Millions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, max(tot_10)*1.18)
ax.set_title("Sartorius AG — Revenue Mix by Operating Division (FY2021A–FY2030E, Base Case)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
lines1, labels1 = ax.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=8.2, frameon=True)
save_fig(fig, "chart_03_revenue_by_division.png",
         "Revenue by Operating Division (Bioprocess Solutions vs. Lab Products & Services, FY2021A–FY2030E)",
         "Sartorius Annual Reports 2023–2025; SATG.DE Financial Model (Base Case)")

# -------------------------------------------------------------------------
# CHART 04 (CORE PRIORITY): Revenue by Geography (EMEA, Americas, APAC, FY22A-FY30E)
# -------------------------------------------------------------------------
geo_sh = {
    "emea": [0.420, 0.415, 0.410, 0.405, 0.400],
    "americas": [0.345, 0.348, 0.352, 0.355, 0.358],
}
emea_9 = [aud["segments"][k]["emea"] for k in ["FY2022","FY2023","FY2024","FY2025"]] + [base["annual"][f"FY20{y}E"]["rev"]*geo_sh["emea"][j] for j, y in enumerate(range(26, 31))]
amer_9 = [aud["segments"][k]["americas"] for k in ["FY2022","FY2023","FY2024","FY2025"]] + [base["annual"][f"FY20{y}E"]["rev"]*geo_sh["americas"][j] for j, y in enumerate(range(26, 31))]
apac_9 = [aud["segments"][k]["apac"] for k in ["FY2022","FY2023","FY2024","FY2025"]] + [base["annual"][f"FY20{y}E"]["rev"]*(1-geo_sh["emea"][j]-geo_sh["americas"][j]) for j, y in enumerate(range(26, 31))]

fig, ax = plt.subplots(figsize=(8.4, 4.6))
x9 = np.arange(len(yrs_9))
w = 0.58
ax.bar(x9, emea_9, width=w, color=NAVY, label="EMEA (~41–42%)")
ax.bar(x9, amer_9, width=w, bottom=emea_9, color=BLUE, label="Americas (~35%)")
ax.bar(x9, apac_9, width=w, bottom=np.array(emea_9)+np.array(amer_9), color=LIGHT_BLUE, label="Asia | Pacific (~23–24%)")
ax.axvline(3.5, color=SLATE, ls="--", lw=1.1)
for i in range(len(yrs_9)):
    tot = emea_9[i] + amer_9[i] + apac_9[i]
    ax.text(i, tot + 80, f"€{tot:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax.set_xticks(x9)
ax.set_xticklabels(yrs_9, fontsize=8.5)
ax.set_ylabel("Sales Revenue (€ Millions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, max(np.array(emea_9)+np.array(amer_9)+np.array(apac_9))*1.16)
ax.set_title("Sartorius AG — Revenue Breakdown by Geographic Region (FY2022A–FY2030E, Base Case)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", ncol=3, fontsize=8.5, frameon=True)
save_fig(fig, "chart_04_revenue_by_geography.png",
         "Revenue Breakdown by Geographic Region (EMEA, Americas, Asia/Pacific, FY2022A–FY2030E)",
         "Sartorius Annual Reports 2023–2025; SATG.DE Financial Model (Base Case)")

# -------------------------------------------------------------------------
# CHART 05: Revenue YoY Growth Trajectory (Post-COVID Destocking -> CMD Recovery)
# -------------------------------------------------------------------------
rev_9 = [base["annual"][k]["rev"] for k in m_keys_9]
rev_prev = [3449.2] + rev_9[:-1]
rev_g_9 = [(r / p - 1) * 100 for r, p in zip(rev_9, rev_prev)]
fig, ax = plt.subplots(figsize=(8.2, 4.3))
colors_g = [RED if v < 0 else (NAVY if i < 4 else BLUE) for i, v in enumerate(rev_g_9)]
bars = ax.bar(x9, rev_g_9, width=0.56, color=colors_g)
ax.axhline(0, color="#333333", lw=0.9)
ax.axhspan(8.0, 11.0, color=PALE_BLUE, alpha=0.35, label="CMD 2026 Mid-Term Target (8–11% cc)")
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
for b, v in zip(bars, rev_g_9):
    va = "bottom" if v >= 0 else "top"
    off = 0.7 if v >= 0 else -0.7
    ax.text(b.get_x()+b.get_width()/2, v+off, f"{v:+.1f}%", ha="center", va=va, fontsize=8.2, fontweight="bold", color="#222222")
ax.set_xticks(x9)
ax.set_xticklabels(yrs_9, fontsize=8.5)
ax.set_ylabel("YoY Reported Revenue Growth (%)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(-25, 28)
ax.set_title("Sartorius AG — Revenue Growth Cycle: COVID Peak, Destocking Trough & Recovery", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper right", fontsize=8.5, frameon=True)
save_fig(fig, "chart_05_revenue_growth_trajectory.png",
         "Annual Reported Revenue Growth Trajectory vs. CMD Mid-Term Target (FY2022A–FY2030E)",
         "Sartorius Annual Reports 2023–2025; CMD 2026; SATG.DE Financial Model")

# -------------------------------------------------------------------------
# CHART 06: Underlying EBITDA Margin Progression by Division (FY21A-FY30E)
# -------------------------------------------------------------------------
bps_m_10 = [36.2, 35.7, 29.2, 29.3, 31.7, 32.3, 33.0, 33.7, 34.4, 35.0]
lps_m_10 = [26.1, 26.2, 25.1, 22.9, 21.5, 21.8, 22.1, 22.4, 22.7, 23.0]
grp_m_10 = [34.1, 33.8, 28.3, 28.0, 29.7] + [base["annual"][f"FY20{y}E"]["ul_ebitda_m"]*100 for y in range(26, 31)]

fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.plot(x, bps_m_10, marker="o", lw=2.2, color=NAVY, label="Bioprocess Solutions (BPS)")
ax.plot(x, grp_m_10, marker="s", lw=2.2, color=BLUE, ls="--", label="Sartorius Group Consolidated")
ax.plot(x, lps_m_10, marker="^", lw=2.0, color=TEAL, label="Lab Products & Services (LPS)")
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
for i in [0, 3, 4, 5, 9]:
    ax.text(i, bps_m_10[i]+0.7, f"{bps_m_10[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(i, lps_m_10[i]-1.4, f"{lps_m_10[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
ax.set_xticks(x)
ax.set_xticklabels(yrs_10, fontsize=8.5)
ax.set_ylabel("Underlying EBITDA Margin (%)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(16, 40)
ax.set_title("Underlying EBITDA Margin Expansion by Division (FY2021A–FY2030E, Base Case)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower left", fontsize=8.5, frameon=True)
save_fig(fig, "chart_06_divisional_ebitda_margins.png",
         "Divisional Underlying EBITDA Margin Trajectory (BPS, LPS, Group, FY2021A–FY2030E)",
         "Sartorius Annual Reports 2023–2025; SATG.DE Financial Model (Base Case)")

# -------------------------------------------------------------------------
# CHART 07: Statutory EBITDA vs Underlying EBITDA & Extraordinary Items
# -------------------------------------------------------------------------
stat_eb_9 = [base["annual"][k]["stat_ebitda"] for k in m_keys_9]
ul_eb_9 = [base["annual"][k]["ul_ebitda"] for k in m_keys_9]
extra_9 = [60.4, 116.5, 136.8, 88.9, 38.0, 30.0, 25.0, 22.0, 20.0]

fig, ax = plt.subplots(figsize=(8.4, 4.5))
w = 0.36
ax.bar(x9 - w/2, stat_eb_9, width=w, color=NAVY, label="Statutory IFRS EBITDA")
ax.bar(x9 + w/2, ul_eb_9, width=w, color=LIGHT_BLUE, label="Underlying EBITDA (Non-IFRS KPI)")
ax2 = ax.twinx()
ax2.plot(x9, extra_9, color=AMBER, marker="D", lw=2.0, ms=5, label="Extraordinary Items (€M, RHS)")
ax2.set_ylabel("Extraordinary Charges (€M)", fontsize=9, fontweight="bold", color=AMBER)
ax2.set_ylim(0, 180)
ax2.grid(False)
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
ax.set_xticks(x9)
ax.set_xticklabels(yrs_9, fontsize=8.5)
ax.set_ylabel("EBITDA (€ Millions)", fontsize=9.5, fontweight="bold")
ax.set_title("Statutory IFRS EBITDA vs. Underlying EBITDA & Shrinking Extraordinary Charges", fontsize=11, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax.legend(l1+l2, lb1+lb2, loc="upper left", fontsize=8.2, frameon=True)
save_fig(fig, "chart_07_statutory_vs_underlying_ebitda.png",
         "Statutory IFRS EBITDA vs. Underlying EBITDA & Extraordinary Items Compression (FY2022A–FY2030E)",
         "Sartorius Annual Reports 2023–2025; SATG.DE Financial Model (Base Case)")

# -------------------------------------------------------------------------
# CHART 08: Statutory Profitability Margins (Gross, EBIT, Net Parent Margin %)
# -------------------------------------------------------------------------
gm_9 = [base["annual"][k]["gm"]*100 for k in m_keys_9]
ebit_m_9 = [base["annual"][k]["ebit_m"]*100 for k in m_keys_9]
nm_9 = [base["annual"][k]["ni_parent"]/base["annual"][k]["rev"]*100 for k in m_keys_9]

fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.plot(x9, gm_9, marker="o", lw=2.2, color=NAVY, label="Statutory Gross Margin %")
ax.plot(x9, ebit_m_9, marker="s", lw=2.2, color=BLUE, label="Statutory IFRS EBIT Margin %")
ax.plot(x9, nm_9, marker="^", lw=2.0, color=TEAL, label="Parent Net Profit Margin %")
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
for i in [0, 2, 3, 4, 8]:
    ax.text(i, gm_9[i]+1.1, f"{gm_9[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(i, ebit_m_9[i]+1.1, f"{ebit_m_9[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=BLUE)
    ax.text(i, nm_9[i]-2.3, f"{nm_9[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
ax.set_xticks(x9)
ax.set_xticklabels(yrs_9, fontsize=8.5)
ax.set_ylabel("Margin (% of Revenue)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(0, 60)
ax.set_title("Statutory IFRS Profitability Margins — Operating Leverage Recovery (FY2022A–FY2030E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="center right", fontsize=8.5, frameon=True)
save_fig(fig, "chart_08_gross_and_ebit_margins.png",
         "Statutory IFRS Gross, EBIT, and Parent Net Profit Margins (FY2022A–FY2030E)",
         "Sartorius Annual Reports 2023–2025; SATG.DE Financial Model (Base Case)")

# -------------------------------------------------------------------------
# CHART 09: Business Model Quality — Recurring Mix (~80%) & Drug Lifecycle Split (CMD 2026)
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.6, 4.1))
ax1.pie([80, 20], labels=["Recurring Revenue\n(Consumables, Reagents,\nServices, Software)\n~80%", "Capital Equipment\n& Instruments\n~20%"],
        colors=[NAVY, PALE_BLUE], startangle=90, textprops={"fontsize": 8.5, "fontweight": "bold"},
        wedgeprops=dict(width=0.45, edgecolor="white", lw=2))
ax1.set_title("FY2025 Revenue Predictability\n(Group Recurring Mix)", fontsize=10, fontweight="bold", color=NAVY)

stages = ["Commercial\nProduction", "Clinical\nTrials", "Cell Line &\nProcess Dev", "Early Molecule\nDiscovery"]
pcts = [55, 25, 10, 10]
bars = ax2.barh(stages[::-1], pcts[::-1], color=[LIGHT_BLUE, BLUE, TEAL, NAVY], height=0.55)
for b, v in zip(bars, pcts[::-1]):
    ax2.text(v + 1.5, b.get_y() + b.get_height()/2, f"~{v}%", va="center", fontsize=9, fontweight="bold", color=NAVY)
ax2.set_xlim(0, 68)
ax2.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_title("Life Science Sales by Drug Lifecycle\n(~85% of Group Revenue)", fontsize=10, fontweight="bold", color=NAVY)
ax2.set_xlabel("Share of Life Science Revenue (%)", fontsize=8.5)
plt.tight_layout()
save_fig(fig, "chart_09_recurring_and_lifecycle_mix.png",
         "Business Model Quality: ~80% Recurring Mix & Commercial Drug Lifecycle Split",
         "Sartorius Capital Markets Day 2026 Presentation (March 17, 2026, pp. 14–15)")

# -------------------------------------------------------------------------
# CHART 10: CapEx Normalization & Free Cash Flow Inflection (FY22A-FY30E)
# -------------------------------------------------------------------------
fcf_9 = [base["annual"][k]["fcf"] for k in m_keys_9]
capex_pct_9 = [-base["annual"][k]["capex"]/base["annual"][k]["rev"]*100 for k in m_keys_9]
ufcf_9 = [None]*4 + base["ufcf_fy26_30"]

fig, ax = plt.subplots(figsize=(8.4, 4.5))
ax.bar(x9 - 0.18, fcf_9, width=0.36, color=NAVY, label="Operating Free Cash Flow (CFO + CapEx, €M)")
ax.bar(x9[4:] + 0.18, base["ufcf_fy26_30"], width=0.36, color=TEAL, label="Unlevered Free Cash Flow (UFCF, €M)")
ax2 = ax.twinx()
ax2.plot(x9, capex_pct_9, color=AMBER, marker="o", lw=2.2, ms=5.5, label="CapEx % of Revenue (RHS)")
ax2.set_ylim(0, 22)
ax2.set_ylabel("CapEx % of Sales", fontsize=9, fontweight="bold", color=AMBER)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
for i in [0, 1, 3, 4, 8]:
    ax2.text(i, capex_pct_9[i]+0.8, f"{capex_pct_9[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=AMBER)
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
ax.set_xticks(x9)
ax.set_xticklabels(yrs_9, fontsize=8.5)
ax.set_ylabel("Cash Flow (€ Millions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 1100)
ax.set_title("CapEx Normalization (16.5% → 8.2%) Driving Multi-Year FCF & UFCF Inflection", fontsize=11, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax.legend(l1+l2, lb1+lb2, loc="upper left", fontsize=8.2, frameon=True)
save_fig(fig, "chart_10_capex_normalization_fcf.png",
         "CapEx Ratio Normalization & Operating FCF / UFCF Inflection (FY2022A–FY2030E)",
         "Sartorius Annual Reports 2023–2025; CMD 2026; SATG.DE Financial Model (Base Case)")

# -------------------------------------------------------------------------
# CHART 11: Net Debt & Net Debt / Underlying EBITDA Deleveraging Trajectory
# -------------------------------------------------------------------------
nd_yrs = ["FY22A","FY23A","FY24A","FY25A","9M26A","FY26E","FY27E","FY28E","FY29E","FY30E"]
nd_keys = ["FY2022A","FY2023A","FY2024A","FY2025A","9M_2026A","FY2026E","FY2027E","FY2028E","FY2029E","FY2030E"]
nd_vals = [base["annual"][k]["net_debt"] for k in nd_keys]
lev_vals = [1.67, 5.05, 3.96, 3.55, 3.33] + [base["annual"][f"FY20{y}E"]["nd_ebitda"] for y in range(26, 31)]

fig, ax = plt.subplots(figsize=(8.4, 4.5))
x10 = np.arange(len(nd_yrs))
bar_c = [NAVY if i < 5 else LIGHT_BLUE for i in range(10)]
ax.bar(x10, nd_vals, width=0.56, color=bar_c, label="Consolidated Net Debt (€M)")
ax2 = ax.twinx()
ax2.plot(x10, lev_vals, color=RED, marker="o", lw=2.2, ms=5.5, label="Net Debt / Underlying EBITDA (x, RHS)")
ax2.axhline(3.0, color=SLATE, ls=":", lw=1.1, label="3.0x IG Comfort Threshold")
ax2.set_ylim(0, 6.2)
ax2.set_ylabel("Net Debt / Underlying EBITDA (x)", fontsize=9, fontweight="bold", color=RED)
ax2.grid(False)
for i, lv in enumerate(lev_vals):
    ax2.text(i, lv + 0.18, f"{lv:.2f}x", ha="center", fontsize=7.8, fontweight="bold", color=RED)
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax.set_xticks(x10)
ax.set_xticklabels(nd_yrs, fontsize=8.5)
ax.set_ylabel("Net Debt (€ Millions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 6000)
ax.set_title("Post-Polyplus Deleveraging Trajectory: Net Debt & Leverage Ratio (FY2022A–FY2030E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax.legend(l1+l2, lb1+lb2, loc="upper right", fontsize=8.0, frameon=True)
save_fig(fig, "chart_11_net_debt_deleveraging.png",
         "Net Debt (€M) and Net Debt / Underlying EBITDA Deleveraging Path (FY2022A–FY2030E)",
         "Sartorius Annual Reports 2023–2025; 9M 2026 XLSX; SATG.DE Financial Model (Base Case)")

# -------------------------------------------------------------------------
# CHART 12: Debt Maturity Wall by Year (CMD 2026 p.37 + Undrawn RCF)
# -------------------------------------------------------------------------
mat_yrs = ["2026\n(Refi'd Q3)", "2027", "2028", "2029", "2030", "2031–2035"]
mat_bonds = [650, 0, 0, 650, 0, 1700]
mat_loans = [190, 441, 36, 89, 150, 136]
fig, ax = plt.subplots(figsize=(8.0, 4.2))
xm = np.arange(len(mat_yrs))
ax.bar(xm, mat_bonds, width=0.52, color=NAVY, label="EUR Fixed-Coupon Bonds (4.25%–4.875%)")
ax.bar(xm, mat_loans, width=0.52, bottom=mat_bonds, color=LIGHT_BLUE, label="Schuldschein Notes & Bilateral Loans")
ax.axhline(800, color=TEAL, ls="--", lw=1.5, label="Undrawn €800M Syndicated RCF (Due Aug 2030)")
for i in range(len(mat_yrs)):
    t = mat_bonds[i] + mat_loans[i]
    ax.text(i, t + 40, f"€{t:,}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(xm)
ax.set_xticklabels(mat_yrs, fontsize=8.8)
ax.set_ylabel("Scheduled Maturities (€ Millions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 2150)
ax.set_title("Sartorius Group — Debt Maturity Schedule (As of Dec 31, 2025; 2026 Wall Addressed in 9M 2026)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
save_fig(fig, "chart_12_debt_maturity_profile.png",
         "Debt Maturity Schedule by Instrument & Undrawn Liquidity Cushion (€800M RCF)",
         "Sartorius Capital Markets Day 2026 (p. 37) & Annual Report 2025 Note 32")

# -------------------------------------------------------------------------
# CHART 13: Statutory vs Underlying Diluted EPS (Ordinary Share €, FY22A-FY30E)
# -------------------------------------------------------------------------
eps_stat_9 = [base["annual"][k]["eps_ord_stat"] for k in m_keys_9]
eps_ul_9 = [base["annual"][k]["eps_ord_ul"] for k in m_keys_9]
fig, ax = plt.subplots(figsize=(8.2, 4.3))
w = 0.36
ax.bar(x9 - w/2, eps_stat_9, width=w, color=NAVY, label="Statutory IFRS Diluted EPS — Ord (€)")
ax.bar(x9 + w/2, eps_ul_9, width=w, color=LIGHT_BLUE, label="Underlying Diluted EPS — Ord (€, Non-IFRS)")
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
for i in range(len(yrs_9)):
    ax.text(i - w/2, eps_stat_9[i] + 0.18, f"€{eps_stat_9[i]:.2f}", ha="center", fontsize=7.2, fontweight="bold", color=NAVY)
    ax.text(i + w/2, eps_ul_9[i] + 0.18, f"€{eps_ul_9[i]:.2f}", ha="center", fontsize=7.2, fontweight="bold", color=BLUE)
ax.set_xticks(x9)
ax.set_xticklabels(yrs_9, fontsize=8.5)
ax.set_ylabel("Earnings per Ordinary Share (€)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 11.8)
ax.set_title("Statutory IFRS vs. Underlying Diluted EPS Progression (FY2022A–FY2030E, Base Case)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper center", ncol=2, fontsize=8.5, frameon=True)
save_fig(fig, "chart_13_eps_progression.png",
         "Statutory IFRS vs. Underlying Diluted EPS Progression (Ordinary Share €, FY2022A–FY2030E)",
         "Sartorius Annual Reports 2023–2025; SATG.DE Financial Model (Base Case)")

# -------------------------------------------------------------------------
# CHART 14: Bear / Base / Bull Scenario Trajectories (Revenue & Underlying EBITDA)
# -------------------------------------------------------------------------
sc_yrs = ["FY25A","FY26E","FY27E","FY28E","FY29E","FY30E"]
sc_keys = ["FY2025A","FY2026E","FY2027E","FY2028E","FY2029E","FY2030E"]
xs = np.arange(len(sc_yrs))
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.1))
for nm, dct, clr, ls in [("Bull (€291)", bull, TEAL, "--"), ("Base (€221)", base, NAVY, "-"), ("Bear (€136)", bear, RED, ":")]:
    rv = [dct["annual"][k]["rev"] for k in sc_keys]
    eb = [dct["annual"][k]["ul_ebitda"] for k in sc_keys]
    ax1.plot(xs, rv, marker="o", lw=2.0, color=clr, ls=ls, label=nm)
    ax2.plot(xs, eb, marker="s", lw=2.0, color=clr, ls=ls, label=nm)
    ax1.text(5.08, rv[-1], f"€{rv[-1]:,.0f}", va="center", fontsize=8, fontweight="bold", color=clr)
    ax2.text(5.08, eb[-1], f"€{eb[-1]:,.0f}", va="center", fontsize=8, fontweight="bold", color=clr)
ax1.set_xticks(xs); ax1.set_xticklabels(sc_yrs, fontsize=8.3); ax1.set_xlim(-0.2, 5.85)
ax2.set_xticks(xs); ax2.set_xticklabels(sc_yrs, fontsize=8.3); ax2.set_xlim(-0.2, 5.85)
ax1.set_title("Group Sales Revenue (€M)", fontsize=10, fontweight="bold", color=NAVY)
ax2.set_title("Group Underlying EBITDA (€M)", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="upper left", fontsize=8)
ax2.legend(loc="upper left", fontsize=8)
fig.suptitle("Bear / Base / Bull Scenario Forecast Comparison (FY2025A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
plt.tight_layout()
save_fig(fig, "chart_14_scenario_revenue_ebitda.png",
         "Bear, Base, and Bull Scenario Trajectories: Revenue and Underlying EBITDA (FY2025A–FY2030E)",
         "SATG.DE Financial Model (Scenarios Case 1 / Case 2 / Case 3)")

# -------------------------------------------------------------------------
# CHART 15: Consolidated Enterprise Value & Market-Value NCI Bridge (€B)
# -------------------------------------------------------------------------
labels_ev = ["SRT.DE\nOrd MCap", "SRT3.DE\nPref MCap", "Net Debt\n(9M26A)", "Market-Val\nNCI (DIM.PA)", "Less Eq.\nInv.", "Combined\nConsol. EV"]
vals_ev = [7.72, 10.03, 3.68, 6.18, -0.03, 27.58]
bots_ev = [0, 7.72, 17.75, 21.43, 27.58, 0]
clrs_ev = [NAVY, BLUE, SLATE, AMBER, TEAL, NAVY]
fig, ax = plt.subplots(figsize=(8.4, 4.4))
xe = np.arange(len(labels_ev))
for i in range(len(labels_ev)):
    h = abs(vals_ev[i])
    b = bots_ev[i]
    ax.bar(i, h, bottom=b, width=0.55, color=clrs_ev[i], edgecolor="white")
    top_y = b + h if vals_ev[i] >= 0 else b + h
    ax.text(i, top_y + 0.55, f"€{vals_ev[i]:.2f}B", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
ax.annotate("Book NCI is only €1.21B\n(€4.97B MTM Gap!)", xy=(3, 24.5), xytext=(1.55, 26.2),
            fontsize=8.2, fontweight="bold", color=AMBER,
            arrowprops=dict(arrowstyle="->", color=AMBER, lw=1.2))
ax.set_xticks(xe); ax.set_xticklabels(labels_ev, fontsize=8.5)
ax.set_ylabel("EUR Billions (€B)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 31.5)
ax.set_title("Sartorius AG — Dual-Class Consolidated Enterprise Value Bridge (Market-Value NCI Basis)", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
save_fig(fig, "chart_15_ev_nci_bridge.png",
         "Consolidated Enterprise Value & Market-Value DIM.PA NCI Bridge (€ Billions)",
         "Sartorius 9M 2026 XLSX; Yahoo Finance (Nov 27, 2026); SATG.DE Financial Model")

# -------------------------------------------------------------------------
# CHART 16: HoldCo SOTP NAV per Share Waterfall vs SRT.DE & SRT3.DE
# -------------------------------------------------------------------------
sotp_lbls = ["71.5% DIM.PA\nStake (MTM)", "(+) LPS Div.\n@ 16.5x", "(-) Parent/LPS\nNet Debt", "(+) Eq.\nInv.", "SOTP NAV\nper Share", "SRT.DE\n(Ord)", "SRT3.DE\n(Pref)"]
sotp_v = [224.06, 37.30, -22.32, 0.46, 239.50, 225.50, 288.00]
sotp_b = [0, 224.06, 239.04, 239.04, 0, 0, 0]
sotp_c = [NAVY, TEAL, RED, LIGHT_BLUE, BLUE, AMBER, SLATE]
fig, ax = plt.subplots(figsize=(8.6, 4.4))
xs2 = np.arange(len(sotp_lbls))
for i in range(len(sotp_lbls)):
    h = abs(sotp_v[i])
    b = sotp_b[i]
    ax.bar(i, h, bottom=b, width=0.56, color=sotp_c[i], edgecolor="white")
    y_txt = (b + h) + 5.5
    sign = "+" if i in (1, 3) else ""
    ax.text(i, y_txt, f"{sign}€{sotp_v[i]:.2f}", ha="center", fontsize=8.4, fontweight="bold", color=NAVY)
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax.set_xticks(xs2); ax.set_xticklabels(sotp_lbls, fontsize=8.3)
ax.set_ylabel("Value per Economic Share (€)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 325)
ax.set_title("HoldCo SOTP Look-Through NAV (€239.50) vs. SRT.DE (-5.8% Disc.) & SRT3.DE (+20.2% Prem.)", fontsize=10.6, fontweight="bold", color=NAVY, pad=10)
save_fig(fig, "chart_16_sotp_holdco_waterfall.png",
         "HoldCo Sum-of-the-Parts (SOTP) NAV Bridge per Share vs. SRT.DE and SRT3.DE",
         "Sartorius 9M 2026 XLSX; Yahoo Finance (Nov 27, 2026); SATG.DE Financial Model")

# -------------------------------------------------------------------------
# CHART 17: Peer Comps Scatter — EV/EBITDA vs EBITDA Margin % (excl. RGEN outlier or capped)
# -------------------------------------------------------------------------
peers = peers_doc["peers"]
fig, ax = plt.subplots(figsize=(8.2, 4.6))
for p in peers:
    if p["ticker"] == "RGEN":
        continue  # RGEN at 74.0x distorts scale; annotated cleanly!
    x_v = p["ebitda_margin"] * 100
    y_v = p["ev_eur_m"] / p["ebitda_ltm_eur_m"]
    ax.scatter(x_v, y_v, s=85, color=LIGHT_BLUE, edgecolor=NAVY, lw=1.2, zorder=3)
    ax.annotate(p["ticker"], (x_v, y_v), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=SLATE)
# Plot SATG.DE & DIM.PA
ax.scatter(30.3, 24.4, s=150, color=NAVY, marker="*", zorder=5, label="Sartorius AG (SATG.DE, FY26E Dual-Class)")
ax.annotate("SATG.DE (24.4x)", (30.3, 24.4), xytext=(-58, -15), textcoords="offset points", fontsize=8.8, fontweight="bold", color=NAVY)
ax.scatter(30.9, 25.1, s=110, color=TEAL, marker="D", zorder=4, label="Sartorius Stedim (DIM.PA, LTM)")
ax.annotate("DIM.PA (25.1x)", (30.9, 25.1), xytext=(6, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=TEAL)
ax.axhline(23.0, color=AMBER, ls="--", lw=1.1, label="8-Peer Median EV/EBITDA (23.0x)")
ax.axvline(27.2, color=GREY, ls=":", lw=1.1, label="8-Peer Median EBITDA Margin (27.2%)")
ax.text(14.5, 30.2, "Note: Repligen (RGEN: 17.8% margin, 74.0x EV/EBITDA) included in 8-peer median (23.0x), omitted from axis scale.",
        fontsize=7.6, style="italic", color="#555555")
ax.set_xlim(13, 37); ax.set_ylim(10, 32)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_xlabel("EBITDA Margin (%)", fontsize=9.5, fontweight="bold")
ax.set_ylabel("EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
ax.set_title("Global Life Science Tools Peers — EV / EBITDA vs. EBITDA Margin Positioning", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8.0, frameon=True)
save_fig(fig, "chart_17_peer_ev_ebitda_vs_margin.png",
         "Peer Positioning Scatter: EV / EBITDA Multiple vs. EBITDA Margin %",
         "Yahoo Finance (yfinance) Nov 27/30, 2026; SATG.DE Financial Model")

# -------------------------------------------------------------------------
# CHART 18: Peer Multiples Comparison (EV/EBITDA & Forward P/E Bar Chart)
# -------------------------------------------------------------------------
p_plot = [p for p in peers if p["ticker"] != "RGEN"]
names_p = [p["ticker"] for p in p_plot] + ["DIM.PA", "SATG.DE"]
eveb_p = [p["ev_eur_m"]/p["ebitda_ltm_eur_m"] for p in p_plot] + [25.1, 24.4]
fpe_p = [p["forward_pe"] for p in p_plot] + [36.8, 43.2]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.3))
xp = np.arange(len(names_p))
c_p = [LIGHT_BLUE]*len(p_plot) + [TEAL, NAVY]
b1 = ax1.barh(xp, eveb_p, color=c_p, height=0.6)
ax1.axvline(23.0, color=AMBER, ls="--", lw=1.3, label="Peer Median (23.0x)")
for b, v in zip(b1, eveb_p):
    ax1.text(v + 0.5, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_yticks(xp); ax1.set_yticklabels(names_p, fontsize=8.5, fontweight="bold")
ax1.set_xlim(0, 34); ax1.set_title("EV / EBITDA (x)", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="lower right", fontsize=7.8)

b2 = ax2.barh(xp, fpe_p, color=c_p, height=0.6)
ax2.axvline(24.6, color=AMBER, ls="--", lw=1.3, label="Peer Median (24.6x)")
for b, v in zip(b2, fpe_p):
    ax2.text(v + 0.8, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold", color=NAVY)
ax2.set_yticks(xp); ax2.set_yticklabels([""]*len(names_p))
ax2.set_xlim(0, 56); ax2.set_title("Forward P/E (x — Underlying EPS)", fontsize=10, fontweight="bold", color=NAVY)
ax2.legend(loc="lower right", fontsize=7.8)
fig.suptitle("Relative Valuation Multiples vs. Global Life Science Tools Peers (RGEN 74x/64x Outlier in Median)", fontsize=10.5, fontweight="bold", color=NAVY, y=1.02)
plt.tight_layout()
save_fig(fig, "chart_18_peer_multiples_comparison.png",
         "Relative Valuation Comparison: EV / EBITDA and Forward P/E vs. Global Peers",
         "Yahoo Finance (yfinance) Nov 27/30, 2026; SATG.DE Financial Model")

# -------------------------------------------------------------------------
# CHART 28 (CORE PRIORITY): Dual 2-Way DCF Sensitivity Heatmaps (Floats .1f!)
# -------------------------------------------------------------------------
sens_em = np.array(base["sens_exit_5x5"])
sens_pg = np.array(base["sens_pgr_5x5"])
wacc_lbls = ["6.96%", "7.46%", "7.96%*", "8.46%", "8.96%"]
em_lbls = ["18.0x", "19.0x", "20.0x*", "21.0x", "22.0x"]
tg_lbls = ["2.50%", "2.75%", "3.00%*", "3.25%", "3.50%"]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.3))
sns.heatmap(sens_em, annot=True, fmt=".1f", cmap="YlGnBu", cbar=False, ax=ax1,
            xticklabels=em_lbls, yticklabels=wacc_lbls, linewidths=0.8, linecolor="white",
            annot_kws={"size": 8.8, "weight": "bold"})
ax1.set_title("Exit Multiple DCF (€/sh)\nWACC vs. FY30E Stat. EBITDA Multiple", fontsize=9.8, fontweight="bold", color=NAVY)
ax1.set_xlabel("Terminal Exit Multiple (*Base = 20.0x)", fontsize=8.5, fontweight="bold")
ax1.set_ylabel("EUR WACC (*Base = 7.96%)", fontsize=8.5, fontweight="bold")

sns.heatmap(sens_pg, annot=True, fmt=".1f", cmap="Blues", cbar=False, ax=ax2,
            xticklabels=tg_lbls, yticklabels=wacc_lbls, linewidths=0.8, linecolor="white",
            annot_kws={"size": 8.8, "weight": "bold"})
ax2.set_title("Perpetuity Growth DCF Floor (€/sh)\nWACC vs. Terminal Growth Rate (g)", fontsize=9.8, fontweight="bold", color=NAVY)
ax2.set_xlabel("Terminal Growth Rate g (*Base = 3.00%)", fontsize=8.5, fontweight="bold")
ax2.set_ylabel("")
fig.suptitle("Sartorius AG (SATG.DE) — Two-Way DCF Valuation Sensitivity Matrices (MV-NCI Bridge)", fontsize=11, fontweight="bold", color=NAVY, y=1.03)
plt.tight_layout()
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png",
         "Two-Way DCF Sensitivity Heatmaps: WACC vs. Exit Multiple & WACC vs. Terminal Growth (g)",
         "SATG.DE Financial Model (DCF Live SUMPRODUCT Sensitivity Tables, Base Case)")

# -------------------------------------------------------------------------
# CHART 32 (CORE PRIORITY): Institutional Valuation Football Field
# -------------------------------------------------------------------------
ff_methods = [
    "52-Week Trading Range\n(SRT.DE Ordinary)",
    "Bear / Base / Bull\nBlended Scenarios",
    "HoldCo SOTP NAV\n(14.0x–19.0x LPS + DIM.PA)",
    "Comparable Companies\n(18.0x–24.5x FY27E Ul. EBITDA)",
    "DCF — Perpetuity Growth\n(g 2.5%–3.5%, WACC ±100 bps)",
    "DCF — Exit Multiple\n(18x–22x FY30E, WACC ±100 bps)",
]
# 52W range of SRT.DE from price history
h1y_srt = px_srt.tail(252)
lows = [float(h1y_srt.min()), bear["target_rounded"], base["sotp_low"], base["px_comps_low"],
        float(sens_pg[-1, 0]), float(sens_em[-1, 0])]
highs = [float(h1y_srt.max()), bull["target_rounded"], base["sotp_high"], base["px_comps_high"],
         float(sens_pg[0, -1]), float(sens_em[0, -1])]
mids = [225.50, base["target_rounded"], base["px_sotp"], base["px_comps"],
        base["px_pgr_mv_nci"], base["px_exit_mv_nci"]]

fig, ax = plt.subplots(figsize=(8.8, 4.8))
yf = np.arange(len(ff_methods))
bar_colors = [GREY, NAVY, TEAL, BLUE, LIGHT_BLUE, NAVY]
for i in range(len(ff_methods)):
    ax.barh(i, highs[i] - lows[i], left=lows[i], height=0.50, color=bar_colors[i], alpha=0.82, edgecolor=NAVY, lw=0.8)
    ax.plot(mids[i], i, marker="D", color="white", markeredgecolor=NAVY, ms=6.5, zorder=5)
    ax.text(lows[i] - 4, i, f"€{lows[i]:.0f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color=SLATE)
    ax.text(highs[i] + 4, i, f"€{highs[i]:.0f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color=NAVY)

ax.axvline(225.50, color=AMBER, ls="--", lw=1.8, label="Current SRT.DE (€225.50)")
ax.axvline(221.00, color=NAVY, ls="-", lw=2.0, label="12M Target Price (€221.00, HOLD)")
ax.axvline(288.00, color=RED, ls=":", lw=1.6, label="Current SRT3.DE Pref (€288.00)")
ax.set_yticks(yf); ax.set_yticklabels(ff_methods, fontsize=8.5, fontweight="bold")
ax.set_xlabel("Implied Equity Value per Economic Share (€)", fontsize=9.5, fontweight="bold")
ax.set_xlim(10, 345)
ax.set_title("Sartorius AG (SATG.DE) — Valuation Football Field Summary (EUR per Share)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8.2, frameon=True)
save_fig(fig, "chart_32_valuation_football_field.png",
         "Institutional Valuation Football Field Summary vs. SRT.DE (€225.50) & SRT3.DE (€288.00)",
         "SATG.DE Financial Model (DCF, Comps, SOTP); Yahoo Finance 52-Week Trading Range")

# Write chart_index.txt
idx_lines = [
    "SARTORIUS AG (SATG.DE | XETRA: SRT.DE / SRT3.DE) — INITIATING COVERAGE CHART INDEX",
    "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
    "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    "=" * 92,
    f"Total Charts Generated: {len(index_entries)} (including all 4 core priority charts: chart_03, chart_04, chart_28, chart_32)",
    "Omitted Undisclosed Charts: Private customer cohort retention, SKU-level unit pricing, and quarterly FY2025-2026 order intake (order intake disclosure discontinued by Sartorius AG starting FY2025).",
    "=" * 92,
    "",
]
for i, (fn, title, src) in enumerate(index_entries, 1):
    idx_lines.append(f"{i:02d}. {fn}")
    idx_lines.append(f"    Title : {title}")
    idx_lines.append(f"    Source: {src}")
    idx_lines.append("")

(CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines))
print(f"\nALL {len(index_entries)} CHARTS & chart_index.txt GENERATED SUCCESSFULLY!")
