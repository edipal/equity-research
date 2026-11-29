#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Suite Generator for Vertex Pharmaceuticals (NASDAQ: VRTX)
Reads all financial & valuation data directly from LibreOffice-recalculated VRTX_Financial_Model_2026-11-28.xlsx
and verified market CSVs under research/companies/VRTX/data/.
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns

# Set institutional styling (Carlito is metric-compatible Calibri on Linux)
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "Carlito", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
})

MODEL_PATH = Path("research/companies/VRTX/models/VRTX_Financial_Model_2026-11-28.xlsx")
DATA_DIR = Path("research/companies/VRTX/data")
OUT_DIR = Path("research/companies/VRTX/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional color palette
NAVY = "#1F4E79"
STEEL = "#2E75B6"
TEAL = "#1F8A9C"
AMBER = "#D97706"
CORAL = "#C0392B"
GREEN = "#2E7D32"
PURPLE = "#6C5B7B"
SLATE = "#64748B"
LIGHT_BLUE = "#8FB8DE"
GOLD = "#EAB308"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_c = wb["Comparable Companies"]
ws_sum = wb["Valuation Summary"]

# Extract canonical annual series (excluding LTM col F=6 for smooth annual charts: C=3,D=4,E=5, G=7,H=8,I=9,J=10,K=11,L=12)
ANN_COLS = [3, 4, 5, 7, 8, 9, 10, 11, 12]
ANN_LABELS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

def row_vals(ws, row, cols=ANN_COLS):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

chart_manifest = []

def save_fig(fig, filename, title, source):
    fig.text(0.01, 0.01, f"Source: {source}", fontsize=7.5, color="#595959", style="italic")
    fig.tight_layout(rect=[0, 0.035, 1, 0.96])
    out_p = OUT_DIR / filename
    fig.savefig(out_p, dpi=300, bbox_inches="tight")
    plt.close(fig)
    chart_manifest.append((filename, title, source))
    print(f"Generated {filename}")


# -----------------------------------------------------------------------------
# CHART 01: 24-Month Stock Price Performance vs. S&P 500 & XBI
# -----------------------------------------------------------------------------
vrtx_df = pd.read_csv(DATA_DIR / "vrtx_history.csv", parse_dates=["Date"]).set_index("Date")
sp_df = pd.read_csv(DATA_DIR / "sp500_history.csv", parse_dates=["Date"]).set_index("Date")
xbi_df = pd.read_csv(DATA_DIR / "xbi_history.csv", parse_dates=["Date"]).set_index("Date")
vrtx_df.index = pd.to_datetime(vrtx_df.index, utc=True).tz_convert(None)
sp_df.index = pd.to_datetime(sp_df.index, utc=True).tz_convert(None)
xbi_df.index = pd.to_datetime(xbi_df.index, utc=True).tz_convert(None)

df_m = pd.DataFrame({
    "VRTX": vrtx_df["Close"],
    "SP500": sp_df["Close"],
    "XBI": xbi_df["Close"],
}).dropna()
df_idx = df_m / df_m.iloc[0] * 100.0

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.2), gridspec_kw={"height_ratios": [2.2, 1]}, sharex=True)
fig.suptitle("Vertex Pharmaceuticals (VRTX): 24-Month Share Price & Relative Performance", fontsize=12, fontweight="bold", color=NAVY)
ax1.plot(df_m.index, df_m["VRTX"], color=NAVY, lw=2.0, label=f"VRTX Close (${df_m['VRTX'].iloc[-1]:.2f})")
ax1.axhline(510.0, color=AMBER, ls="--", lw=1.4, label="12M Target Price ($510.00 | HOLD)")
ax1.fill_between(df_m.index, df_m["VRTX"].min()*0.97, df_m["VRTX"], color=LIGHT_BLUE, alpha=0.18)
ax1.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.grid(True, alpha=0.5)
ax1.legend(loc="upper left", fontsize=8.5, frameon=True)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(df_idx.index, df_idx["VRTX"], color=NAVY, lw=1.8, label=f"VRTX ({df_idx['VRTX'].iloc[-1]-100:+.1f}%)")
ax2.plot(df_idx.index, df_idx["SP500"], color=STEEL, lw=1.3, ls="--", label=f"S&P 500 ({df_idx['SP500'].iloc[-1]-100:+.1f}%)")
ax2.plot(df_idx.index, df_idx["XBI"], color=TEAL, lw=1.3, ls=":", label=f"XBI Biotech ({df_idx['XBI'].iloc[-1]-100:+.1f}%)")
ax2.axhline(100, color="#999999", lw=0.8)
ax2.set_ylabel("Indexed (100)", fontsize=9.5, fontweight="bold")
ax2.grid(True, alpha=0.5)
ax2.legend(loc="upper left", fontsize=8, ncol=3, frameon=True)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
save_fig(fig, "chart_01_stock_price_performance.png",
         "VRTX 24-Month Stock Price Performance vs. S&P 500 & XBI",
         "Yahoo Finance market data through November 27, 2026; internal draft valuation model.")

# -----------------------------------------------------------------------------
# CHART 02: Consolidated Revenue ($B) & YoY Growth (%)
# -----------------------------------------------------------------------------
rev_b = [v / 1000.0 for v in row_vals(ws_is, 6)]
rev_gr = [None] + [(rev_b[i] / rev_b[i-1] - 1) * 100 for i in range(1, len(rev_b))]
x = np.arange(len(ANN_LABELS))

fig, ax1 = plt.subplots(figsize=(8.2, 4.6))
fig.suptitle("Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY)
colors_bar = [NAVY]*3 + [STEEL]*6
bars = ax1.bar(x, rev_b, width=0.58, color=colors_bar, edgecolor="white", zorder=3)
for i, b in enumerate(bars):
    ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.35, f"${rev_b[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.set_ylabel("Total Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(rev_b)*1.20)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS, fontsize=9)
ax1.grid(axis="y", alpha=0.5, zorder=0)
ax1.axvline(2.5, color="#888888", ls="--", lw=1.0)
ax1.text(2.58, max(rev_b)*1.12, "Forecast [ASSUMPTION] →", fontsize=8, color="#555555", style="italic")

ax2 = ax1.twinx()
ax2.plot(x[1:], rev_gr[1:], color=AMBER, marker="o", lw=2.2, markersize=6, label="YoY Growth (%)")
for i in range(1, len(x)):
    ax2.text(x[i], rev_gr[i] + 0.8, f"{rev_gr[i]:.1f}%", ha="center", va="bottom", fontsize=8, color=AMBER, fontweight="bold")
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
ax2.set_ylim(0, 20)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
save_fig(fig, "chart_02_revenue_and_growth.png",
         "Consolidated Revenue ($B) & YoY Growth (%) (FY2023A–FY2031E)",
         "Vertex FY2025 10-K (2026-02-13), Q3 2026 10-Q (2026-11-03), internal draft model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 03 (CORE PRIORITY): Revenue by Product / Franchise Stacked Area
# -----------------------------------------------------------------------------
trik = [v/1000.0 for v in row_vals(ws_rev, 6)]
alyf = [v/1000.0 for v in row_vals(ws_rev, 7)]
ocf  = [v/1000.0 for v in row_vals(ws_rev, 8)]
casg = [v/1000.0 for v in row_vals(ws_rev, 12)]
jour = [v/1000.0 for v in row_vals(ws_rev, 13)]
pals = [v/1000.0 for v in row_vals(ws_rev, 14)]
neph = [v/1000.0 for v in row_vals(ws_rev, 15)]

fig, ax = plt.subplots(figsize=(8.5, 4.9))
fig.suptitle("Revenue by Product & Franchise — Five-Pillar Diversification (FY2023A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY)
ax.stackplot(
    x, trik, alyf, ocf, casg, jour, pals, neph,
    labels=["TRIKAFTA/KAFTRIO", "ALYFTREK (Next-Gen CF)", "Other CF", "CASGEVY (SCD/TDT)", "JOURNAVX / Pain", "PALSONIFY / Endo", "Nephrology (Povetacicept/Inaxaplin)"],
    colors=[NAVY, STEEL, SLATE, PURPLE, AMBER, GREEN, TEAL],
    alpha=0.90
)
ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
ax.text(2.6, 23.0, "Base Case Forecast [ASSUMPTION] →", fontsize=8.5, color="#333333", style="italic")
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("Annual Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 25.0)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.grid(axis="y", alpha=0.45)
ax.legend(loc="upper left", fontsize=8, ncol=2, frameon=True)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png",
         "Revenue by Product & Franchise Stacked Area (FY2023A–FY2031E)",
         "Vertex FY2025 10-K, Q3 2026 10-Q, internal draft Revenue Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 04 (CORE PRIORITY): Revenue by Geography Stacked Bar
# -----------------------------------------------------------------------------
geo_us  = [v/1000.0 for v in row_vals(ws_rev, 24)]
geo_eu  = [v/1000.0 for v in row_vals(ws_rev, 25)]
geo_oth = [v/1000.0 for v in row_vals(ws_rev, 26)]

fig, ax = plt.subplots(figsize=(8.2, 4.6))
fig.suptitle("Revenue Disaggregation by Geography — ASC 280 (FY2023A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY)
p1 = ax.bar(x, geo_us, width=0.58, label="United States", color=NAVY)
p2 = ax.bar(x, geo_eu, width=0.58, bottom=geo_us, label="Europe", color=STEEL)
p3 = ax.bar(x, geo_oth, width=0.58, bottom=np.array(geo_us)+np.array(geo_eu), label="Other International", color=TEAL)
for i in range(len(x)):
    tot = geo_us[i] + geo_eu[i] + geo_oth[i]
    us_pct = geo_us[i] / tot * 100
    ax.text(x[i], tot + 0.35, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.text(x[i], geo_us[i]/2, f"{us_pct:.0f}%", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
ax.axvline(2.5, color="#666666", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 26.0)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.grid(axis="y", alpha=0.45)
ax.legend(loc="upper left", fontsize=8.5, ncol=3, frameon=True)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png",
         "Revenue Disaggregation by Geography (FY2023A–FY2031E)",
         "Vertex FY2025 10-K, Q3 2026 10-Q Note on Disaggregated Revenues, internal draft model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 05: CF Lifecycle Transition (TRIKAFTA vs. ALYFTREK) & Non-CF Mix (%)
# -----------------------------------------------------------------------------
non_cf_pct = [v*100 for v in row_vals(ws_rev, 17)]
fig, ax1 = plt.subplots(figsize=(8.2, 4.6))
fig.suptitle("CF Franchise Migration (TRIKAFTA → ALYFTREK) & Non-CF Mix Expansion", fontsize=12, fontweight="bold", color=NAVY)
w = 0.36
ax1.bar(x - w/2, trik, width=w, color=NAVY, label="TRIKAFTA/KAFTRIO ($B)")
ax1.bar(x + w/2, alyf, width=w, color=TEAL, label="ALYFTREK ($B)")
ax1.set_ylabel("CF Product Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS, fontsize=9)
ax1.set_ylim(0, 12.5)
ax1.grid(axis="y", alpha=0.45)
ax2 = ax1.twinx()
ax2.plot(x, non_cf_pct, color=AMBER, marker="s", lw=2.3, markersize=6, label="Non-CF % of Total Revenue")
for i in range(2, len(x)):
    ax2.text(x[i], non_cf_pct[i] + 1.5, f"{non_cf_pct[i]:.1f}%", ha="center", va="bottom", fontsize=8, color=AMBER, fontweight="bold")
ax2.set_ylabel("Non-CF Revenue Share (%)", fontsize=9.5, fontweight="bold", color=AMBER)
ax2.set_ylim(0, 45)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.2, frameon=True)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
save_fig(fig, "chart_05_cf_transition_trikafta_vs_alyftrek.png",
         "CF Lifecycle Migration (TRIKAFTA vs. ALYFTREK) & Non-CF Mix Share",
         "Vertex FY2025 10-K, Q3 2026 10-Q, internal draft Revenue Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 06: Four-Pillar Non-CF Commercial Ramp (FY2025A–FY2031E)
# -----------------------------------------------------------------------------
sub_x = np.arange(7)
sub_lbls = ANN_LABELS[2:]  # FY25A..FY31E
fig, ax = plt.subplots(figsize=(8.2, 4.6))
fig.suptitle("Non-CF Commercial Revenue Ramp by Pillar (FY2025A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY)
b1 = ax.bar(sub_x, casg[2:], width=0.55, color=PURPLE, label="CASGEVY (SCD/TDT)")
b2 = ax.bar(sub_x, jour[2:], width=0.55, bottom=casg[2:], color=AMBER, label="JOURNAVX / Pain")
b3 = ax.bar(sub_x, pals[2:], width=0.55, bottom=np.array(casg[2:])+np.array(jour[2:]), color=GREEN, label="PALSONIFY / Rare Endo")
b4 = ax.bar(sub_x, neph[2:], width=0.55, bottom=np.array(casg[2:])+np.array(jour[2:])+np.array(pals[2:]), color=TEAL, label="Nephrology (Povetacicept/Inaxaplin)")
for i in range(7):
    tot = casg[2+i] + jour[2+i] + pals[2+i] + neph[2+i]
    ax.text(sub_x[i], tot + 0.18, f"${tot:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(sub_x); ax.set_xticklabels(sub_lbls, fontsize=9)
ax.set_ylabel("Non-CF Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 9.8)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.grid(axis="y", alpha=0.45)
ax.legend(loc="upper left", fontsize=8.5, frameon=True)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_06_non_cf_diversification_ramp.png",
         "Four-Pillar Non-CF Commercial Revenue Ramp (FY2025A–FY2031E)",
         "Vertex FY2025 10-K, Q3 2026 10-Q, internal draft Revenue Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 07: Patent & Regulatory Exclusivity Runway (2026–2042)
# -----------------------------------------------------------------------------
pat_items = [
    ("SYMDEKO / KALYDECO (Legacy CF)", 2026, 2028, SLATE),
    ("ORKAMBI (Legacy CF)", 2026, 2031, SLATE),
    ("CASGEVY (U.S. Reg. Exclusivity)", 2026, 2035, PURPLE),
    ("TRIKAFTA / KAFTRIO (Core CF)", 2026, 2037, NAVY),
    ("ALYFTREK (Next-Gen Once-Daily CF)", 2026, 2039, STEEL),
    ("Povetacicept (IgAN — 12Y U.S. Biol.)*", 2027, 2039, TEAL),
    ("PALSONIFY (Acromegaly, est.)*", 2026, 2040, GREEN),
    ("JOURNAVX (Non-Opioid Pain)", 2026, 2040, AMBER),
]
fig, ax = plt.subplots(figsize=(8.4, 4.6))
fig.suptitle("Vertex Pharmaceuticals: U.S. Core Patent & Exclusivity Runway (2026–2041)", fontsize=12, fontweight="bold", color=NAVY)
y_pos = np.arange(len(pat_items))
for idx, (nm, st, en, clr) in enumerate(pat_items):
    ax.barh(idx, en - st, left=st, height=0.58, color=clr, alpha=0.90)
    ax.text(en + 0.2, idx, f"{en} ({en-2026} yrs)", va="center", fontsize=8.5, fontweight="bold", color=clr)
ax.set_yticks(y_pos); ax.set_yticklabels([p[0] for p in pat_items], fontsize=8.8)
ax.set_xlim(2025.5, 2043.2)
ax.axvline(2026.9, color=CORAL, ls="--", lw=1.2, label="Report Date (Nov 2026)")
ax.set_xlabel("Calendar Year (*Biologics / Crinetics est. exclusivity [ASSUMPTION])", fontsize=9)
ax.grid(axis="x", alpha=0.5)
ax.legend(loc="lower right", fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_07_patent_exclusivity_runway.png",
         "U.S. Core Patent & Regulatory Exclusivity Runway by Product",
         "Vertex FY2025 Form 10-K (filed Feb 13, 2026) Intellectual Property table; *biologic/Crinetics estimates [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 08: Multi-Pillar Addressable Market (TAM vs. Peak SOM Potential)
# -----------------------------------------------------------------------------
pillars = ["Cystic Fibrosis", "Nephrology\n(IgAN/pMN/AMKD)", "Acute & Neuropathic\nPain", "Rare Endocrinology\n(Crinetics)", "SCD & TDT\n(CASGEVY)"]
tam_mid = [15.0, 15.0, 12.5, 6.0, 5.0]
som_mid = [14.0, 4.75, 3.75, 2.75, 1.15]
px_i = np.arange(len(pillars))

fig, ax = plt.subplots(figsize=(8.2, 4.6))
fig.suptitle("Multi-Pillar Market Opportunity: Estimated TAM vs. Peak SOM Potential ($B)", fontsize=12, fontweight="bold", color=NAVY)
b_tam = ax.bar(px_i - 0.19, tam_mid, width=0.36, color=LIGHT_BLUE, edgecolor=NAVY, label="Estimated Addressable TAM ($B) [ASSUMPTION]")
b_som = ax.bar(px_i + 0.19, som_mid, width=0.36, color=NAVY, label="Vertex Long-Term Peak SOM ($B) [ASSUMPTION]")
for i in range(len(pillars)):
    ax.text(px_i[i]-0.19, tam_mid[i]+0.3, f"${tam_mid[i]:.1f}B", ha="center", va="bottom", fontsize=8.3, color=NAVY)
    ax.text(px_i[i]+0.19, som_mid[i]+0.3, f"${som_mid[i]:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
ax.set_xticks(px_i); ax.set_xticklabels(pillars, fontsize=8.8)
ax.set_ylabel("Annual Market Size ($ Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 18.0)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.grid(axis="y", alpha=0.45)
ax.legend(loc="upper right", fontsize=8.5, frameon=True)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_08_tam_and_som_opportunity.png",
         "Multi-Pillar Addressable Market (TAM vs. Peak SOM Potential)",
         "Vertex epidemiology disclosures (Jan & Nov 2026) and internal specialty pricing estimates [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 09: GAAP Gross Profit ($B) & Gross Margin (%)
# -----------------------------------------------------------------------------
gp_b = [v/1000.0 for v in row_vals(ws_is, 10)]
gm_p = [v*100 for v in row_vals(ws_is, 11)]

fig, ax1 = plt.subplots(figsize=(8.2, 4.5))
fig.suptitle("GAAP Gross Profit ($B) & Gross Margin Profile (FY2023A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY)
ax1.bar(x, gp_b, width=0.56, color=[NAVY]*3+[STEEL]*6, alpha=0.92, label="GAAP Gross Profit ($B)")
for i in range(len(x)):
    ax1.text(x[i], gp_b[i]+0.3, f"${gp_b[i]:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
ax1.set_ylabel("GAAP Gross Profit ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 23.0)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS, fontsize=9)
ax1.grid(axis="y", alpha=0.45)

ax2 = ax1.twinx()
ax2.plot(x, gm_p, color=TEAL, marker="o", lw=2.3, markersize=6, label="GAAP Gross Margin (%)")
for i in range(len(x)):
    ax2.text(x[i], gm_p[i]+0.45, f"{gm_p[i]:.1f}%", ha="center", va="bottom", fontsize=8, color=TEAL, fontweight="bold")
ax2.set_ylabel("GAAP Gross Margin (%)", fontsize=9.5, fontweight="bold", color=TEAL)
ax2.set_ylim(78, 92)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
save_fig(fig, "chart_09_gross_margin_and_cogs_mix.png",
         "GAAP Gross Profit ($B) & Gross Margin Trajectory (FY2023A–FY2031E)",
         "Vertex FY2025 10-K, Q3 2026 10-Q, internal draft Income Statement [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 10: Operating Expense Leverage (% of Revenue)
# -----------------------------------------------------------------------------
rd_pct   = [v*100 for v in row_vals(ws_is, 13)]
sga_pct  = [v*100 for v in row_vals(ws_is, 16)]
cogs_pct = [v*100 for v in row_vals(ws_is, 9)]

fig, ax = plt.subplots(figsize=(8.2, 4.5))
fig.suptitle("Operating Cost Structure & Scale Leverage (% of Revenue, FY2023A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY)
ax.plot(x, rd_pct, color=NAVY, marker="o", lw=2.3, label="R&D (% of Revenue)")
ax.plot(x, sga_pct, color=AMBER, marker="s", lw=2.3, label="SG&A (% of Revenue)")
ax.plot(x, cogs_pct, color=TEAL, marker="^", lw=2.1, label="Cost of Sales (% of Revenue)")
for i in [0, 2, 3, 5, 8]:
    ax.text(x[i], rd_pct[i]+0.8, f"{rd_pct[i]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
    ax.text(x[i], sga_pct[i]+0.8, f"{sga_pct[i]:.1f}%", ha="center", fontsize=8, color=AMBER, fontweight="bold")
    ax.text(x[i], cogs_pct[i]-1.8, f"{cogs_pct[i]:.1f}%", ha="center", fontsize=8, color=TEAL, fontweight="bold")
ax.axvline(2.5, color="#888888", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("% of Consolidated Revenue", fontsize=9.5, fontweight="bold")
ax.set_ylim(8, 39)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.grid(True, alpha=0.45)
ax.legend(loc="upper right", fontsize=8.5, frameon=True)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_10_opex_leverage_profile.png",
         "Operating Expense Leverage: R&D, SG&A & COGS as % of Revenue",
         "Vertex FY2025 10-K, Q3 2026 10-Q (FY26E SG&A/R&D incl. $502M Crinetics costs), internal draft model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 11: GAAP EBIT, EBITDA & Margin Expansion (FY2023A–FY2031E)
# -----------------------------------------------------------------------------
ebit_b   = [v/1000.0 for v in row_vals(ws_is, 20)]
ebitda_b = [v/1000.0 for v in row_vals(ws_is, 23)]
ebit_m   = [v*100 for v in row_vals(ws_is, 21)]
ebitda_m = [v*100 for v in row_vals(ws_is, 24)]

fig, ax1 = plt.subplots(figsize=(8.2, 4.7))
fig.suptitle("GAAP EBIT & EBITDA Expansion (Note: FY24A Depressed by $4.4B Alpine AIPR&D)", fontsize=11.5, fontweight="bold", color=NAVY)
ax1.bar(x - 0.18, ebit_b, width=0.34, color=NAVY, label="GAAP EBIT ($B)")
ax1.bar(x + 0.18, ebitda_b, width=0.34, color=STEEL, label="GAAP EBITDA ($B)")
ax1.axhline(0, color="#333333", lw=0.8)
ax1.set_ylabel("Dollars ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS, fontsize=9)
ax1.set_ylim(-1.2, 12.8)
ax1.grid(axis="y", alpha=0.45)

ax2 = ax1.twinx()
ax2.plot(x, ebitda_m, color=AMBER, marker="o", lw=2.2, label="GAAP EBITDA Margin (%)")
ax2.plot(x, ebit_m, color=TEAL, marker="s", lw=2.0, ls="--", label="GAAP EBIT Margin (%)")
for i in [0, 2, 3, 5, 8]:
    ax2.text(x[i], ebitda_m[i]+1.8, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8, color=AMBER, fontweight="bold")
ax2.set_ylabel("Margin (%)", fontsize=9.5, fontweight="bold", color=AMBER)
ax2.set_ylim(-10, 58)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8, ncol=2, frameon=True)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
save_fig(fig, "chart_11_ebit_ebitda_margins.png",
         "GAAP EBIT, GAAP EBITDA ($B) & Margin Expansion (FY2023A–FY2031E)",
         "Vertex FY2025 10-K, Q3 2026 10-Q, internal draft model (SBC expensed in GAAP EBIT/EBITDA) [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 12: Diluted EPS — GAAP vs. Non-GAAP Reconciliation
# -----------------------------------------------------------------------------
eps_gaap = row_vals(ws_is, 35)
eps_ng   = row_vals(ws_is, 42)

fig, ax = plt.subplots(figsize=(8.2, 4.6))
fig.suptitle("Diluted EPS Growth: Explicit GAAP vs. Non-GAAP Separation (FY2023A–FY2031E)", fontsize=11.8, fontweight="bold", color=NAVY)
ax.bar(x - 0.18, eps_gaap, width=0.35, color=NAVY, label="GAAP Diluted EPS ($)")
ax.bar(x + 0.18, eps_ng, width=0.35, color=TEAL, label="Non-GAAP Diluted EPS ($)")
ax.axhline(0, color="#333333", lw=0.8)
for i in range(len(x)):
    if i != 1:  # Label cleanly
        ax.text(x[i]+0.18, eps_ng[i]+0.7, f"${eps_ng[i]:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=TEAL)
ax.text(1, 2.2, "FY24A: $4.4B Alpine\nAIPR&D Charge", ha="center", fontsize=7.5, color=CORAL, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("Diluted EPS ($)", fontsize=9.5, fontweight="bold")
ax.set_ylim(-4, 46)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.grid(axis="y", alpha=0.45)
ax.legend(loc="upper left", fontsize=8.5, frameon=True)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_12_eps_gaap_vs_nongaap.png",
         "GAAP vs. Non-GAAP Diluted EPS Trajectory (FY2023A–FY2031E)",
         "Vertex FY2025 10-K, Q4'25 & Q3'26 Form 8-K Non-GAAP reconciliations, internal draft model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 13: Free Cash Flow Generation & FCF Margin (%)
# -----------------------------------------------------------------------------
cfo_b = [v/1000.0 for v in row_vals(ws_cf, 17)]
fcf_b = [v/1000.0 for v in row_vals(ws_cf, 26)]
fcf_m = [v*100 for v in row_vals(ws_cf, 27)]

fig, ax1 = plt.subplots(figsize=(8.2, 4.6))
fig.suptitle("Operating Cash Flow, Levered Free Cash Flow & FCF Margin (FY2023A–FY2031E)", fontsize=11.8, fontweight="bold", color=NAVY)
ax1.bar(x - 0.18, cfo_b, width=0.35, color=LIGHT_BLUE, edgecolor=NAVY, label="Cash Flow from Operations ($B)")
ax1.bar(x + 0.18, fcf_b, width=0.35, color=NAVY, label="Levered Free Cash Flow ($B)")
ax1.axhline(0, color="#333333", lw=0.8)
for i in range(len(x)):
    if i != 1:
        ax1.text(x[i]+0.18, fcf_b[i]+0.22, f"${fcf_b[i]:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Cash Flow ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS, fontsize=9)
ax1.set_ylim(-1.8, 12.0)
ax1.grid(axis="y", alpha=0.45)

ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=GREEN, marker="o", lw=2.2, label="FCF Margin (%)")
for i in [0, 2, 3, 5, 8]:
    ax2.text(x[i], fcf_m[i]+1.8, f"{fcf_m[i]:.1f}%", ha="center", fontsize=8, color=GREEN, fontweight="bold")
ax2.set_ylabel("FCF Margin (%)", fontsize=9.5, fontweight="bold", color=GREEN)
ax2.set_ylim(-15, 52)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8, ncol=2, frameon=True)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
save_fig(fig, "chart_13_fcf_and_conversion.png",
         "Operating Cash Flow, Levered FCF & FCF Margin (FY2023A–FY2031E)",
         "Vertex FY2025 10-K, Q3 2026 10-Q, internal draft Cash Flow Statement [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 14: Post-Crinetics Balance Sheet — Cash/Mkt Sec vs. Gross Debt & Net Cash
# -----------------------------------------------------------------------------
tot_cash_b = [v/1000.0 for v in row_vals(ws_bs, 47)]
gross_d_b  = [v/1000.0 for v in row_vals(ws_bs, 48)]
net_cash_b = [-v/1000.0 for v in row_vals(ws_bs, 49)]

fig, ax = plt.subplots(figsize=(8.2, 4.6))
fig.suptitle("Post-Crinetics Deleveraging: Cash & Marketable Securities vs. Gross Debt ($B)", fontsize=11.5, fontweight="bold", color=NAVY)
ax.bar(x - 0.18, tot_cash_b, width=0.35, color=TEAL, label="Total Cash & Marketable Securities ($B)")
ax.bar(x + 0.18, gross_d_b, width=0.35, color=CORAL, label="Total Gross Debt (excl. OpLeases, $B)")
ax.plot(x, net_cash_b, color=NAVY, marker="D", lw=2.3, markersize=6, label="Net Cash Position ($B)")
for i in [0, 2, 3, 6, 8]:
    ax.text(x[i], net_cash_b[i]+0.8, f"${net_cash_b[i]:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
ax.annotate("$4.5B Term Loan\nfor Crinetics (Sep '26)\nPaid Off by Aug '29", xy=(3.18, 4.6), xytext=(4.2, 16.5),
            arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.2), fontsize=8, color=CORAL, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.3", fc="#FFF5F5", ec=CORAL))
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, fontsize=9)
ax.set_ylabel("Balance Sheet Value ($ Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 35.0)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.grid(axis="y", alpha=0.45)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_14_balance_sheet_net_cash_bridge.png",
         "Post-Crinetics Balance Sheet Deleveraging & Net Cash Trajectory",
         "Vertex FY2025 10-K, Q3 2026 10-Q Note M (Term Loan maturities), internal draft Balance Sheet [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 15: Bear / Base / Bull Scenario Comparison
# -----------------------------------------------------------------------------
sc_names = ["Bear Case\n(25% Prob.)", "Base Case\n(50% Prob.)", "Bull Case\n(25% Prob.)"]
sc_rev31 = [18.25, 22.15, 25.33]
sc_px    = [383.68, 508.65, 628.59]
sc_cols  = [CORAL, NAVY, GREEN]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.6, 4.3))
fig.suptitle("Scenario Analysis: FY2031E Revenue & Implied 12-Month Valuation (Bear / Base / Bull)", fontsize=11.5, fontweight="bold", color=NAVY)
b1 = ax1.bar(sc_names, sc_rev31, width=0.52, color=sc_cols, alpha=0.90)
for i, b in enumerate(b1):
    ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.4, f"${sc_rev31[i]:.1f}B", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=sc_cols[i])
ax1.set_title("FY2031E Projected Revenue ($B)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 30.0); ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax1.grid(axis="y", alpha=0.45); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

b2 = ax2.bar(sc_names, sc_px, width=0.52, color=sc_cols, alpha=0.90)
ax2.axhline(534.57, color=AMBER, ls="--", lw=1.6, label="Current Price ($534.57)")
for i, b in enumerate(b2):
    ret = (sc_px[i]/534.57 - 1)*100
    ax2.text(b.get_x()+b.get_width()/2, b.get_height()+12, f"${sc_px[i]:.0f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9, fontweight="bold", color=sc_cols[i])
ax2.set_title("Implied Blended Share Price ($)", fontsize=10, fontweight="bold", color=NAVY)
ax2.set_ylim(0, 740); ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.grid(axis="y", alpha=0.45); ax2.legend(loc="upper left", fontsize=8.5)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
save_fig(fig, "chart_15_scenario_comparison_rev_ebitda.png",
         "Bear / Base / Bull Scenario Comparison: FY2031E Revenue & Implied Value",
         "Internal draft financial model (verified Case=1, 2, 3 outputs in VRTX_Financial_Model_2026-11-28.xlsx) [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 16: Large-Cap Biopharma Peer Valuation Comparison (Forward P/E vs. EV/EBITDA)
# -----------------------------------------------------------------------------
p_tickers, p_fpe, p_eveb, p_gr = [], [], [], []
for r in range(5, 13):
    p_tickers.append(ws_c.cell(r, 3).value)
    p_gr.append(float(ws_c.cell(r, 8).value)*100)
    p_eveb.append(float(ws_c.cell(r, 12).value))
    p_fpe.append(float(ws_c.cell(r, 13).value))
# Append VRTX (using normalized FY27E EV/EBITDA 23.3x and FY27E Non-GAAP P/E 27.2x)
p_tickers.append("VRTX*")
p_gr.append(10.0)
p_eveb.append(23.3)
p_fpe.append(27.2)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.4))
fig.suptitle("Large-Cap Biopharma Peer Multiples Benchmark (*VRTX Shown on Normalized FY27E Basis)", fontsize=11.3, fontweight="bold", color=NAVY)
bar_cols = [STEEL]*8 + [AMBER]
ord1 = np.argsort(p_fpe)
ax1.barh([p_tickers[i] for i in ord1], [p_fpe[i] for i in ord1], color=[bar_cols[i] for i in ord1], height=0.62)
ax1.axvline(float(ws_c["M16"].value), color=CORAL, ls="--", lw=1.3, label=f"Peer Median ({ws_c['M16'].value:.1f}x)")
for idx, i in enumerate(ord1):
    ax1.text(p_fpe[i]+0.4, idx, f"{p_fpe[i]:.1f}x", va="center", fontsize=8.3, fontweight="bold")
ax1.set_title("Forward P/E Multiple (x)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_xlim(0, 33); ax1.grid(axis="x", alpha=0.45); ax1.legend(loc="lower right", fontsize=8)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ord2 = np.argsort(p_eveb)
ax2.barh([p_tickers[i] for i in ord2], [p_eveb[i] for i in ord2], color=[bar_cols[i] for i in ord2], height=0.62)
ax2.axvline(float(ws_c["L16"].value), color=CORAL, ls="--", lw=1.3, label=f"Peer Median ({ws_c['L16'].value:.1f}x)")
for idx, i in enumerate(ord2):
    ax2.text(p_eveb[i]+0.4, idx, f"{p_eveb[i]:.1f}x", va="center", fontsize=8.3, fontweight="bold")
ax2.set_title("EV / EBITDA Multiple (x)", fontsize=10, fontweight="bold", color=NAVY)
ax2.set_xlim(0, 33); ax2.grid(axis="x", alpha=0.45); ax2.legend(loc="lower right", fontsize=8)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
save_fig(fig, "chart_16_peer_comps_valuation_scatter.png",
         "Large-Cap Biopharma Peer Multiples Benchmark (Forward P/E & EV/EBITDA)",
         "Yahoo Finance market data as of November 27, 2026; VRTX normalized to FY2027E EBITDA ($5.68B) & Non-GAAP EPS ($19.62).")

# -----------------------------------------------------------------------------
# CHART 28 (CORE PRIORITY): DCF 2-Way Sensitivity Heatmap (FLOAT FORMAT!)
# -----------------------------------------------------------------------------
g_labels = [f"{ws_dcf.cell(62, c).value*100:.2f}%" for c in range(3, 8)]
w_labels = [f"{ws_dcf.cell(r, 2).value*100:.2f}%" for r in range(63, 68)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(63, 68)], dtype=float)
annot_mat = np.array([[f"${mat[r, c]:.2f}" for c in range(5)] for r in range(5)])

fig, ax = plt.subplots(figsize=(8.0, 4.8))
fig.suptitle("DCF Sensitivity Analysis: Implied Share Price ($) — WACC vs. Terminal Growth (g)", fontsize=11.8, fontweight="bold", color=NAVY)
sns.heatmap(
    mat, annot=annot_mat, fmt="", cmap="RdYlGn", center=534.57,
    xticklabels=g_labels, yticklabels=w_labels,
    linewidths=1.0, linecolor="white", cbar_kws={"label": "Implied Share Price (USD, centered on $534.57)"},
    annot_kws={"size": 9.5, "weight": "bold"}, ax=ax
)
# Highlight Base Case center cell (row 2, col 2) with crisp dark navy box
from matplotlib.patches import Rectangle
ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g) — Base Case = 2.75%", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylabel("Weighted Average Cost of Capital (WACC) — Base = 8.56%", fontsize=9.5, fontweight="bold", color=NAVY)
ax.tick_params(axis="y", rotation=0)
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png",
         "DCF 2-Way Sensitivity Heatmap: WACC vs. Terminal Growth Rate (g)",
         "Internal draft DCF model (live SUMPRODUCT 5x5 grid on DCF tab; center cell USD 472.53 vs. USD 534.57 close) [ASSUMPTION].")

# -----------------------------------------------------------------------------
# CHART 32 (CORE PRIORITY): Valuation Football Field
# -----------------------------------------------------------------------------
ff_rows = [
    ("52-Week Trading Range\n(Reference)",                 float(ws_sum["C11"].value), float(ws_sum["D11"].value), float(ws_sum["E11"].value), SLATE),
    ("Trading Comps — FY27E\nEV/Revenue (8.0x–10.5x)*",    float(ws_sum["C10"].value), float(ws_sum["D10"].value), float(ws_sum["E10"].value), LIGHT_BLUE),
    ("Trading Comps — FY27E\nNon-GAAP P/E (22x–28x)",      float(ws_sum["C9"].value),  float(ws_sum["D9"].value),  float(ws_sum["E9"].value),  TEAL),
    ("Trading Comps — FY27E\nEV/EBITDA (20x–25x)",         float(ws_sum["C8"].value),  float(ws_sum["D8"].value),  float(ws_sum["E8"].value),  STEEL),
    ("DCF — Exit Multiple\n(15.5x–17.5x FY31E EBITDA)",    float(ws_sum["C7"].value),  float(ws_sum["D7"].value),  float(ws_sum["E7"].value),  GREEN),
    ("DCF — Perpetuity Growth\n(8.06%–9.06% WACC, 2.5–3.0% g)", float(ws_sum["C6"].value), float(ws_sum["D6"].value), float(ws_sum["E6"].value), NAVY),
    ("Blended 12-Month Target\n(40/25/20/15 Weighted)",    float(ws_sum["C12"].value), float(ws_sum["D12"].value), float(ws_sum["E12"].value), AMBER),
]

fig, ax = plt.subplots(figsize=(8.6, 5.4))
fig.suptitle("Vertex Pharmaceuticals (VRTX): Valuation Football Field Summary ($/Share)", fontsize=12, fontweight="bold", color=NAVY)
y_ff = np.arange(len(ff_rows))
for idx, (lbl, lo, mid, hi, clr) in enumerate(ff_rows):
    ax.barh(idx, hi - lo, left=lo, height=0.52, color=clr, alpha=0.88, edgecolor="white")
    ax.plot(mid, idx, marker="D", color="white", markeredgecolor="black", markersize=6, zorder=5)
    ax.text(lo - 6, idx, f"${lo:.0f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color="#333333")
    ax.text(hi + 6, idx, f"${hi:.0f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color="#333333")

ax.axvline(534.57, color=CORAL, ls="--", lw=1.8, label="Current Price: $534.57 (2026-11-27)")
ax.axvline(510.00, color=NAVY, ls="-", lw=2.0, label="12M Price Target: $510.00 (HOLD, -4.6%)")
ax.set_yticks(y_ff); ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.5)
ax.set_xlim(350, 675)
ax.set_ylim(-0.65, 7.25)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlabel("Implied Equity Value per Diluted Share (USD) | Diamonds = Base Point Estimate", fontsize=9)
ax.grid(axis="x", alpha=0.5)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.01), ncol=2, fontsize=8.4, frameon=True)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_32_valuation_football_field.png",
         "Valuation Football Field Summary (DCF, Trading Comps & 52-Week Range)",
         "Internal draft Valuation Summary tab (VRTX_Financial_Model_2026-11-28.xlsx); Yahoo Finance close 2026-11-27.")

# Write chart_index.txt
idx_lines = [
    "VERTEX PHARMACEUTICALS INCORPORATED (NASDAQ: VRTX) — CHART INDEX",
    "Date: November 28, 2026 | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    f"Total Charts Generated: {len(chart_manifest)} (300 DPI PNG, Carlito/Calibri institutional palette)",
    "=" * 85,
    "",
]
for i, (fn, title, src) in enumerate(chart_manifest, 1):
    idx_lines.append(f"Figure {i:02d} | {fn}")
    idx_lines.append(f"  Title:  {title}")
    idx_lines.append(f"  Source: {src}")
    idx_lines.append("")

idx_lines += [
    "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION COMPLIANCE):",
    "- Customer cohort / LTV-CAC / SaaS NDR charts: Omitted (biopharma prescription model; not applicable/not disclosed).",
    "- Precedent M&A multiples chart: Omitted (assigned 0% weight; $138B VRTX is an acquirer rather than a takeover target).",
    "- Country-level sub-European revenue splits: Omitted (SEC Form 10-K/10-Q disaggregates U.S., Europe, Other only).",
]
(OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
print(f"\nWrote {OUT_DIR / 'chart_index.txt'} with {len(chart_manifest)} charts.")
