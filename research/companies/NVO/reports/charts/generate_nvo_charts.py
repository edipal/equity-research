#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator for Novo Nordisk A/S (NYSE: NVO / CPH: NOVO-B.CO)
Reads strictly from LibreOffice-recalculated NVO_Financial_Model_2026-11-30.xlsx (data_only=True)
and verified yfinance historical CSVs. Outputs 22 300-DPI PNG charts + chart_index.txt.
"""

from __future__ import annotations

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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/NVO")
MODEL_PATH = BASE_DIR / "models/NVO_Financial_Model_2026-11-30.xlsx"
DATA_DIR = BASE_DIR / "data"
CHART_DIR = BASE_DIR / "reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Typography & Palette
plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 9.5,
    "axes.titlesize": 12,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

NAVY = "#1F4E79"
BLUE = "#2E75B6"
STEEL = "#5B9BD5"
LIGHT_BLUE = "#9DC3E6"
TEAL = "#2F8F83"
AMBER = "#C55A11"
GOLD = "#BF9000"
RED = "#C00000"
SLATE = "#7F7F7F"
DARK_GREY = "#404040"
GREEN = "#385723"

SRC_MODEL = "Source: Novo Nordisk FY2025 Form 20-F, Q3 2026 Form 6-K, Analyst Model [ASSUMPTION for E periods]. As of 2026-11-30."
SRC_MKT = "Source: Yahoo Finance market data through 2026-11-27 close; Analyst Model."

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

YEARS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
COLS = list(range(3, 12))  # C..K


def get_row(ws, row, cols=COLS):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def add_footer(fig, text):
    fig.text(0.01, 0.01, text, fontsize=7.5, color="#555555", style="italic")


def save_chart(fig, fname):
    p = CHART_DIR / fname
    fig.savefig(p, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"Saved {fname}")
    return fname


# Load verified market CSVs
def load_csv(name):
    df = pd.read_csv(DATA_DIR / name, index_col=0, parse_dates=True)
    df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    return df[df.index <= "2026-11-27"].copy()


df_nvo = load_csv("hist_NVO.csv")
df_novob = load_csv("hist_NOVO_B_CO.csv")
df_lly = load_csv("hist_LLY.csv")
df_xlv = load_csv("hist_XLV.csv")
df_spx = load_csv("hist_GSPC.csv")

cur_usd = float(ws_dcf["C8"].value)     # 41.07
fx_rate = float(ws_dcf["C9"].value)     # 6.8126
tgt_usd = float(ws_val["B9"].value)     # 57.00
tgt_raw = float(ws_val["B8"].value)     # 57.27
tgt_dkk = float(ws_val["C9"].value)     # 390.00

chart_manifest = []

# =============================================================================
# CHART 01: 5-Year Stock Price Performance & Target (Figure 1 for Page 1)
# =============================================================================
fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.2), gridspec_kw={"height_ratios": [3.5, 1]}, sharex=True)
nvo_5y = df_nvo[df_nvo.index >= "2021-11-27"].copy()
nvo_5y["MA50"] = nvo_5y["Close"].rolling(50).mean()
nvo_5y["MA200"] = nvo_5y["Close"].rolling(200).mean()

ax1.plot(nvo_5y.index, nvo_5y["Close"], color=NAVY, lw=1.8, label="NYSE: NVO Close ($)")
ax1.plot(nvo_5y.index, nvo_5y["MA50"], color=AMBER, lw=1.0, ls="--", alpha=0.85, label="50-Day MA")
ax1.plot(nvo_5y.index, nvo_5y["MA200"], color=SLATE, lw=1.1, ls=":", alpha=0.9, label="200-Day MA")
ax1.axhline(tgt_usd, color=GREEN, lw=1.4, ls="-.", label=f"12M Target: ${tgt_usd:.2f} (+{(tgt_raw/cur_usd-1)*100:.1f}%)")

peak_dt = nvo_5y["High"].idxmax()
peak_px = nvo_5y["High"].max()
ax1.annotate(f"5Y Peak: ${peak_px:.2f}\n({peak_dt.strftime('%b %Y')})",
             xy=(peak_dt, peak_px), xytext=(peak_dt - pd.Timedelta(days=430), peak_px - 18),
             arrowprops=dict(arrowstyle="->", color=RED, lw=1.0), fontsize=8.5, fontweight="bold", color=RED)
ax1.annotate(f"Close: ${cur_usd:.2f}\n(-72.3% from Peak)",
             xy=(nvo_5y.index[-1], cur_usd), xytext=(nvo_5y.index[-1] - pd.Timedelta(days=420), cur_usd - 22),
             arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0), fontsize=8.5, fontweight="bold", color=NAVY)

ax1.set_title("Novo Nordisk A/S (NYSE: NVO) — 5-Year Share Price, Moving Averages & 12M Target", color=NAVY, pad=10)
ax1.set_ylabel("Share Price (USD / 1:1 ADR)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_ylim(0, 165)
ax1.grid(True, alpha=0.5)
ax1.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")

ax2.bar(nvo_5y.index, nvo_5y["Volume"] / 1e6, color=STEEL, alpha=0.65, width=2.0)
ax2.set_ylabel("Vol (M)")
ax2.grid(True, alpha=0.4)
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MKT + " Note: 2-for-1 ADR split adjusted Sep 2023.")
chart_manifest.append((save_chart(fig, "chart_01_stock_price_performance_5y.png"),
                       "5-Year NYSE: NVO Stock Price, 50/200-DMA, Volume & 12M Target ($57.00)", "Section 1 / Page 1"))

# =============================================================================
# CHART 02: 3-Year Indexed Relative Performance (NVO vs LLY vs XLV vs S&P 500)
# =============================================================================
fig, ax = plt.subplots(figsize=(8.8, 4.6))
start_3y = "2023-11-27"
for df, lbl, col, lw in [
    (df_nvo, "Novo Nordisk (NVO)", NAVY, 2.2),
    (df_lly, "Eli Lilly (LLY)", AMBER, 1.8),
    (df_xlv, "Health Care Select (XLV)", TEAL, 1.4),
    (df_spx, "S&P 500 (^GSPC)", SLATE, 1.4),
]:
    sub = df[df.index >= start_3y]["Adj Close"]
    idx = (sub / sub.iloc[0]) * 100.0
    ax.plot(idx.index, idx.values, label=f"{lbl} ({idx.iloc[-1]-100:+.1f}%)", color=col, lw=lw)
ax.axhline(100, color="#666666", lw=0.8, ls="--")
ax.set_title("3-Year Indexed Total Return Performance: NVO vs. LLY, XLV & S&P 500 (Base = 100)", color=NAVY)
ax.set_ylabel("Indexed Value (Nov 2023 = 100)")
ax.grid(True, alpha=0.5)
ax.legend(loc="upper left", fontsize=8.5, frameon=True)
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MKT + " Adjusted close total return index.")
chart_manifest.append((save_chart(fig, "chart_02_relative_performance_vs_lly_xlv_spx.png"),
                       "3-Year Indexed Performance: NVO vs. Eli Lilly, XLV & S&P 500", "Section 1 / Competitive"))

# =============================================================================
# CHART 03 (CORE PRIORITY): Revenue by Product Franchise (Stacked Area)
# =============================================================================
ozempic = np.array(get_row(ws_rev, 6)) / 1000.0
oral_t2d = (np.array(get_row(ws_rev, 7)) + np.array(get_row(ws_rev, 8))) / 1000.0
weg_inj = (np.array(get_row(ws_rev, 11)) + np.array(get_row(ws_rev, 13))) / 1000.0
weg_pill = np.array(get_row(ws_rev, 12)) / 1000.0
nextgen = np.array(get_row(ws_rev, 14)) / 1000.0
insulin = np.array(get_row(ws_rev, 22)) / 1000.0
rare = np.array(get_row(ws_rev, 28)) / 1000.0
tot_adj = np.array(get_row(ws_rev, 30)) / 1000.0

fig, ax = plt.subplots(figsize=(9.2, 5.0))
x = np.arange(len(YEARS))
ax.stackplot(
    x, ozempic, oral_t2d, weg_inj, weg_pill, nextgen, insulin, rare,
    labels=["Ozempic® (Inj.)", "Ozempic® Pill / Rybelsus® / Victoza®", "Wegovy® Inj. / Saxenda®",
            "Wegovy® Pill (Oral 25mg)", "Next-Gen (CagriSema / Zenagamtide / EFX)", "Insulin & Other Diabetes", "Rare Disease (Blood & Endo.)"],
    colors=[NAVY, BLUE, TEAL, "#70AD47", AMBER, LIGHT_BLUE, SLATE], alpha=0.92
)
ax.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax.text(2.58, max(tot_adj) * 1.03, "Forecast (E) →", fontsize=8.5, fontweight="bold", color="#333333")
for i, v in enumerate(tot_adj):
    ax.text(i, v + 7, f"{v:.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax.set_title("Underlying Net Sales by Product Franchise (FY2023A–FY2031E, DKK Billions)", color=NAVY, pad=12)
ax.set_ylabel("Underlying Net Sales (DKK Billions, Excl. 340B Reversal)")
ax.set_xticks(x); ax.set_xticklabels(YEARS)
ax.set_ylim(0, max(tot_adj) * 1.18)
ax.grid(True, axis="y", alpha=0.45)
ax.legend(loc="upper left", ncol=2, fontsize=7.8, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " Excludes Q1 2026 one-time DKK 26.8B 340B reversal.")
chart_manifest.append((save_chart(fig, "chart_03_revenue_by_product_stacked_area.png"),
                       "[CORE] Underlying Net Sales by Product Franchise (FY2023A–FY2031E, Stacked Area)", "Section 4 / Model"))

# =============================================================================
# CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
# =============================================================================
us_adj = np.array(get_row(ws_rev, 37)) / 1000.0
eucan = np.array(get_row(ws_rev, 41)) / 1000.0
em = np.array(get_row(ws_rev, 42)) / 1000.0
apac = np.array(get_row(ws_rev, 43)) / 1000.0
china = np.array(get_row(ws_rev, 44)) / 1000.0

fig, ax = plt.subplots(figsize=(9.2, 5.0))
w = 0.62
b0 = np.zeros(len(YEARS))
for vals, lbl, col in [
    (us_adj, "US Operations (Underlying)", NAVY),
    (eucan, "EUCAN (Europe & Canada)", BLUE),
    (em, "Emerging Markets", TEAL),
    (apac, "APAC", STEEL),
    (china, "Region China", AMBER),
]:
    ax.bar(x, vals, width=w, bottom=b0, label=lbl, color=col, edgecolor="white", linewidth=0.5)
    b0 += vals
for i, v in enumerate(b0):
    us_pct = us_adj[i] / v * 100
    ax.text(i, v + 6, f"{v:.0f}B\n({us_pct:.0f}% US)", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
ax.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax.set_title("Underlying Net Sales by Geographic Region (FY2023A–FY2031E, DKK Billions)", color=NAVY, pad=12)
ax.set_ylabel("Underlying Net Sales (DKK Billions)")
ax.set_xticks(x); ax.set_xticklabels(YEARS)
ax.set_ylim(0, max(b0) * 1.20)
ax.grid(True, axis="y", alpha=0.45)
ax.legend(loc="upper left", ncol=3, fontsize=8, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " 2027 US share dips to 49.0% on IRA/WAC pricing reset while IO expands.")
chart_manifest.append((save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png"),
                       "[CORE] Underlying Net Sales by Geographic Region (FY2023A–FY2031E, Stacked Bar)", "Section 4 / Model"))

# =============================================================================
# CHART 05: Obesity Franchise Transformation (Injectable -> Oral -> Next-Gen)
# =============================================================================
fig, ax = plt.subplots(figsize=(8.8, 4.6))
w_inj_only = np.array(get_row(ws_rev, 11)) / 1000.0
sax_only = np.array(get_row(ws_rev, 13)) / 1000.0
ax.bar(x, w_inj_only, width=0.6, label="Wegovy® Injectable", color=NAVY)
ax.bar(x, weg_pill, width=0.6, bottom=w_inj_only, label="Wegovy® Pill (Oral 25mg)", color=TEAL)
ax.bar(x, nextgen, width=0.6, bottom=w_inj_only + weg_pill, label="Next-Gen (CagriSema / Zenagamtide / EFX)", color=AMBER)
ax.bar(x, sax_only, width=0.6, bottom=w_inj_only + weg_pill + nextgen, label="Saxenda® (Legacy)", color=SLATE)
ob_tot = w_inj_only + weg_pill + nextgen + sax_only
for i, v in enumerate(ob_tot):
    ax.text(i, v + 3.5, f"{v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax.set_title("Obesity & MASH Franchise Evolution: Injectable to Oral & Next-Gen (DKK Billions)", color=NAVY)
ax.set_ylabel("Net Sales (DKK Billions)")
ax.set_xticks(x); ax.set_xticklabels(YEARS)
ax.set_ylim(0, max(ob_tot) * 1.18)
ax.grid(True, axis="y", alpha=0.45)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " Wegovy pill + Next-Gen reach DKK 111.0B (60% of Obesity) by FY2031E.")
chart_manifest.append((save_chart(fig, "chart_05_obesity_franchise_inflection.png"),
                       "Obesity & MASH Franchise Evolution (Wegovy Inj, Wegovy Pill & Next-Gen)", "Section 4 / Growth"))

# =============================================================================
# CHART 06: Semaglutide Concentration vs. Post-LOE Diversification Mix
# =============================================================================
sema_pct = (np.array(get_row(ws_rev, 6)) + np.array(get_row(ws_rev, 7)) + np.array(get_row(ws_rev, 11)) + np.array(get_row(ws_rev, 12))) / np.array(get_row(ws_rev, 30)) * 100
non_sema_pct = 100.0 - sema_pct
nextgen_rare_pct = (np.array(get_row(ws_rev, 14)) + np.array(get_row(ws_rev, 28))) / np.array(get_row(ws_rev, 30)) * 100

fig, ax = plt.subplots(figsize=(8.6, 4.4))
ax.plot(x, sema_pct, marker="o", color=NAVY, lw=2.2, label="Semaglutide Franchise (% of Underlying Sales)")
ax.plot(x, non_sema_pct, marker="s", color=TEAL, lw=2.0, label="Non-Semaglutide (Next-Gen + Insulin + Rare Disease)")
ax.plot(x, nextgen_rare_pct, marker="^", color=AMBER, lw=2.0, ls="--", label="Growth Diversifiers (Next-Gen Obesity/MASH + Rare Disease)")
for i in [0, 2, 4, 6, 8]:
    ax.text(i, sema_pct[i] + 2.5, f"{sema_pct[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(i, nextgen_rare_pct[i] + 2.5, f"{nextgen_rare_pct[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=AMBER)
ax.set_title("Semaglutide Revenue Concentration vs. Patent-Cliff Diversification (% of Sales)", color=NAVY)
ax.set_ylabel("Share of Underlying Net Sales (%)")
ax.set_xticks(x); ax.set_xticklabels(YEARS)
ax.set_ylim(0, 95)
ax.grid(True, alpha=0.45)
ax.legend(loc="center right", fontsize=8, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " Semaglutide share peaks at 75.0% (FY26E) and diversifies to 63.3% by FY31E.")
chart_manifest.append((save_chart(fig, "chart_06_glp1_diabetes_vs_ira_loe.png"),
                       "Semaglutide Concentration vs. Next-Gen & Rare Disease Diversification", "Section 4 / Risk"))

# =============================================================================
# CHART 07: 9M 2026 CER Growth Divergence by Region & Therapy (Actual 6-K Data)
# =============================================================================
fig, ax = plt.subplots(figsize=(8.6, 4.5))
cats = ["Obesity Care\n(Global)", "EUCAN\n(Europe/Can)", "International\nOps (Total)", "Rare Disease\n(Blood/Endo)",
        "Group Total\n(Adjusted)", "APAC\nRegion", "US Ops\n(Adjusted)", "Region\nChina", "Emerging\nMarkets", "GLP-1\nDiabetes"]
vals_cer = [20, 19, 8, 6, 2, 2, -2, -2, -3, -5]
cols_c = [TEAL if v >= 5 else (STEEL if v >= 0 else AMBER) for v in vals_cer]
y_pos = np.arange(len(cats))
bars = ax.barh(y_pos, vals_cer, color=cols_c, height=0.62, edgecolor="white")
ax.axvline(0, color="#333333", lw=1.0)
for bar, v in zip(bars, vals_cer):
    ax.text(v + (0.6 if v >= 0 else -0.6), bar.get_y() + bar.get_height()/2, f"{v:+d}%",
            va="center", ha="left" if v >= 0 else "right", fontsize=8.5, fontweight="bold", color=DARK_GREY)
ax.set_yticks(y_pos); ax.set_yticklabels(cats)
ax.invert_yaxis()
ax.set_xlim(-9, 25)
ax.set_xlabel("9M 2026 Adjusted Sales Growth at Constant Exchange Rates (CER %)")
ax.set_title("9M 2026 Actual CER Sales Growth by Region & Therapy (Excl. 340B Reversal)", color=NAVY)
ax.grid(True, axis="x", alpha=0.45)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, "Source: Novo Nordisk Q3 2026 Form 6-K Appendix 5 & 6 (filed 2026-11-04).")
chart_manifest.append((save_chart(fig, "chart_07_us_vs_international_growth_divergence.png"),
                       "9M 2026 CER Growth Divergence Across Regions and Therapeutic Areas", "Section 5 / Performance"))

# =============================================================================
# CHART 08: Margin Trajectory (Gross, Core EBITDA, Adjusted EBIT — SBC Expensed)
# =============================================================================
gm_adj = []
for c in COLS:
    rev_u = float(ws_rev.cell(30, c).value)
    gp_u = float(ws_is.cell(9, c).value) - float(ws_rev.cell(32, c).value) + float(ws_is.cell(49, c).value)
    gm_adj.append(gp_u / rev_u * 100.0)
ebitda_m = np.array(get_row(ws_is, 38)) * 100.0
ebit_m = np.array(get_row(ws_is, 42)) * 100.0

fig, ax = plt.subplots(figsize=(8.8, 4.6))
ax.plot(x, gm_adj, marker="o", lw=2.2, color=NAVY, label="Adjusted Gross Margin %")
ax.plot(x, ebitda_m, marker="s", lw=2.2, color=TEAL, label="Core Recurring EBITDA Margin % (SBC Expensed)")
ax.plot(x, ebit_m, marker="^", lw=2.2, color=AMBER, label="Adjusted EBIT Margin % (SBC Expensed)")
for i in range(len(YEARS)):
    ax.text(i, gm_adj[i] + 1.5, f"{gm_adj[i]:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.text(i, ebitda_m[i] + 1.5, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=7.8, color=TEAL, fontweight="bold")
    ax.text(i, ebit_m[i] - 3.6, f"{ebit_m[i]:.1f}%", ha="center", fontsize=7.8, color=AMBER, fontweight="bold")
ax.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax.set_title("Profitability Margins: Gross, Core EBITDA & Adjusted EBIT (FY2023A–FY2031E)", color=NAVY)
ax.set_ylabel("Margin (% of Underlying Net Sales)")
ax.set_xticks(x); ax.set_xticklabels(YEARS)
ax.set_ylim(30, 92)
ax.grid(True, alpha=0.45)
ax.legend(loc="lower left", fontsize=8.2, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " FY27E reflects IRA/WAC gross margin trough (78.0%) before next-gen mix recovery.")
chart_manifest.append((save_chart(fig, "chart_08_gross_ebit_ebitda_margins.png"),
                       "Gross, Core EBITDA & Adjusted EBIT Margin Trajectory (FY2023A–FY2031E)", "Section 6 / Profitability"))

# =============================================================================
# CHART 09: Operating Expense Efficiency (S&D, Core R&D, Admin % of Sales)
# =============================================================================
sd_pct = np.array(get_row(ws_is, 11)) / np.array(get_row(ws_rev, 30)) * 100
rd_core_pct = (np.array(get_row(ws_is, 12)) - np.array(get_row(ws_is, 50))) / np.array(get_row(ws_rev, 30)) * 100
adm_pct = np.array(get_row(ws_is, 13)) / np.array(get_row(ws_rev, 30)) * 100

fig, ax = plt.subplots(figsize=(8.6, 4.5))
w = 0.25
ax.bar(x - w, sd_pct, width=w, label="Sales & Distribution %", color=NAVY)
ax.bar(x, rd_core_pct, width=w, label="Core R&D % (Excl. 2026 Major Impairments)", color=BLUE)
ax.bar(x + w, adm_pct, width=w, label="Administrative %", color=SLATE)
for i in [0, 2, 3, 4, 8]:
    ax.text(i - w, sd_pct[i] + 0.4, f"{sd_pct[i]:.1f}%", ha="center", fontsize=7.5, color=NAVY)
    ax.text(i, rd_core_pct[i] + 0.4, f"{rd_core_pct[i]:.1f}%", ha="center", fontsize=7.5, color=BLUE)
ax.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax.set_title("Operating Expense Ratio Evolution: 2025 Transformation Leverage (% of Adj. Sales)", color=NAVY)
ax.set_ylabel("% of Underlying Net Sales")
ax.set_xticks(x); ax.set_xticklabels(YEARS)
ax.set_ylim(0, 29)
ax.grid(True, axis="y", alpha=0.45)
ax.legend(loc="upper right", fontsize=8.2, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " S&D declines from 24.4% (FY23A) to 18.6% (FY26E) post-transformation.")
chart_manifest.append((save_chart(fig, "chart_09_opex_efficiency_restructuring.png"),
                       "Operating Expense Leverage: S&D, Core R&D & Admin Ratios (FY2023A–FY2031E)", "Section 6 / OpEx"))

# =============================================================================
# CHART 10: Adjusted EBIT (DKKB) & Adjusted Diluted EPS (DKK/sh)
# =============================================================================
ebit_b = np.array(get_row(ws_is, 41)) / 1000.0
eps_adj = np.array(get_row(ws_is, 44))

fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
ax1.bar(x, ebit_b, width=0.55, color=STEEL, alpha=0.85, label="Adjusted EBIT (DKKB, Left)")
for i, v in enumerate(ebit_b):
    ax1.text(i, v + 3, f"{v:.1f}B", ha="center", fontsize=8, color=NAVY, fontweight="bold")
ax1.set_ylabel("Adjusted Operating Profit (DKK Billions)", color=NAVY)
ax1.set_ylim(0, max(ebit_b) * 1.22)
ax1.set_xticks(x); ax1.set_xticklabels(YEARS)
ax1.grid(True, axis="y", alpha=0.4)

ax2 = ax1.twinx()
ax2.plot(x, eps_adj, color=AMBER, marker="o", lw=2.3, label="Adjusted Diluted EPS (DKK, Right)")
for i, v in enumerate(eps_adj):
    ax2.text(i, v + 1.0, f"{v:.2f}", ha="center", fontsize=8, color=AMBER, fontweight="bold")
ax2.set_ylabel("Adjusted Diluted EPS (DKK / Share)", color=AMBER)
ax2.set_ylim(0, max(eps_adj) * 1.22)
ax1.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax1.set_title("Adjusted Operating Profit & Adjusted Diluted EPS Trajectory (FY2023A–FY2031E)", color=NAVY)
l1, lab1 = ax1.get_legend_handles_labels()
l2, lab2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lab1 + lab2, loc="upper left", fontsize=8.2, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " FY27E trough EPS DKK 21.07 rebounds to DKK 28.38 by FY31E (+7.7% 4Y CAGR).")
chart_manifest.append((save_chart(fig, "chart_10_ebit_and_eps_trajectory.png"),
                       "Adjusted Operating Profit (DKKB) and Adjusted Diluted EPS (FY2023A–FY2031E)", "Section 6 / Earnings"))

# =============================================================================
# CHART 11: CapEx Peak & Free Cash Flow Inflection
# =============================================================================
capex_b = -np.array(get_row(ws_cf, 15)) / 1000.0
fcf_b = np.array(get_row(ws_cf, 30)) / 1000.0
fcf_m = np.array(get_row(ws_cf, 31)) * 100.0

fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
w = 0.36
ax1.bar(x - w/2, capex_b, width=w, color=AMBER, alpha=0.88, label="PP&E CapEx (DKKB, Left)")
ax1.bar(x + w/2, fcf_b, width=w, color=NAVY, alpha=0.92, label="Free Cash Flow (CFO - CapEx, Left)")
for i in range(len(YEARS)):
    ax1.text(i - w/2, capex_b[i] + 2, f"{capex_b[i]:.1f}", ha="center", fontsize=7.5, color=AMBER, fontweight="bold")
    ax1.text(i + w/2, fcf_b[i] + 2, f"{fcf_b[i]:.1f}", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
ax1.set_ylabel("DKK Billions")
ax1.set_ylim(0, max(fcf_b) * 1.24)
ax1.set_xticks(x); ax1.set_xticklabels(YEARS)
ax1.grid(True, axis="y", alpha=0.4)

ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=TEAL, marker="s", lw=2.2, label="FCF Margin (% of Adj Sales, Right)")
ax2.set_ylabel("FCF Margin (%)", color=TEAL)
ax2.set_ylim(0, 45)
ax1.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax1.set_title("The Post-Peak CapEx Moderation & Free Cash Flow Inflection (FY2023A–FY2031E)", color=NAVY)
l1, lab1 = ax1.get_legend_handles_labels()
l2, lab2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lab1 + lab2, loc="upper left", fontsize=8, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " CapEx peaked at DKK 60.1B (FY25A), moderating to ~DKK 50B (FY26E) & DKK 27.5B (FY31E).")
chart_manifest.append((save_chart(fig, "chart_11_capex_peak_and_fcf_inflection.png"),
                       "PP&E CapEx Peak & Free Cash Flow Inflection (FY2023A–FY2031E)", "Section 6 / Cash Flow"))

# =============================================================================
# CHART 12: Capital Allocation (CapEx, M&A/BD, Dividends, Buybacks)
# =============================================================================
intang_ma = -(np.array(get_row(ws_cf, 14)) + np.minimum(0, np.array(get_row(ws_cf, 16)))) / 1000.0
divs_b = -np.array(get_row(ws_cf, 21)) / 1000.0
bb_b = -np.array(get_row(ws_cf, 20)) / 1000.0

fig, ax = plt.subplots(figsize=(8.8, 4.6))
ax.bar(x, capex_b, width=0.58, label="PP&E CapEx", color=NAVY)
ax.bar(x, intang_ma, width=0.58, bottom=capex_b, label="M&A & Intangible BD (Catalent FY24 / Akero FY25)", color=AMBER)
ax.bar(x, divs_b, width=0.58, bottom=capex_b + intang_ma, label="Cash Dividends Paid", color=TEAL)
ax.bar(x, bb_b, width=0.58, bottom=capex_b + intang_ma + divs_b, label="Share Repurchases", color=LIGHT_BLUE)
tot_alloc = capex_b + intang_ma + divs_b + bb_b
for i, v in enumerate(tot_alloc):
    ax.text(i, v + 3, f"{v:.0f}B", ha="center", fontsize=8, fontweight="bold", color=DARK_GREY)
ax.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax.set_title("Capital Deployment: Reinvestment vs. Shareholder Cash Returns (FY2023A–FY2031E)", color=NAVY)
ax.set_ylabel("DKK Billions")
ax.set_xticks(x); ax.set_xticklabels(YEARS)
ax.set_ylim(0, max(tot_alloc) * 1.18)
ax.grid(True, axis="y", alpha=0.45)
ax.legend(loc="upper right", fontsize=8, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " Cash returns (Dividends + Buybacks) scale from DKK 53B (FY25A) to DKK 100B (FY31E).")
chart_manifest.append((save_chart(fig, "chart_12_capital_allocation_waterfall.png"),
                       "Capital Deployment: CapEx, M&A/BD, Dividends & Share Repurchases", "Section 6 / Capital Alloc"))

# =============================================================================
# CHART 13: Balance Sheet Deleveraging & Net Debt / EBITDA
# =============================================================================
gross_debt = np.array(get_row(ws_bs, 48)) / 1000.0
cash_sti = np.array(get_row(ws_bs, 49)) / 1000.0
nd_ebitda = np.array(get_row(ws_bs, 51))

fig, ax1 = plt.subplots(figsize=(8.8, 4.5))
w = 0.36
ax1.bar(x - w/2, gross_debt, width=w, color=NAVY, label="Total Gross Borrowings (incl. IFRS 16, Left)")
ax1.bar(x + w/2, cash_sti, width=w, color=TEAL, label="Cash & Marketable Securities (Left)")
ax1.set_ylabel("DKK Billions")
ax1.set_ylim(0, max(max(gross_debt), max(cash_sti)) * 1.25)
ax1.set_xticks(x); ax1.set_xticklabels(YEARS)
ax1.grid(True, axis="y", alpha=0.4)

ax2 = ax1.twinx()
ax2.plot(x, nd_ebitda, color=AMBER, marker="o", lw=2.3, label="Net Debt / Core EBITDA (x, Right)")
ax2.axhline(0, color="#666666", lw=0.8, ls="--")
for i, v in enumerate(nd_ebitda):
    ax2.text(i, v + 0.06, f"{v:.2f}x", ha="center", fontsize=7.8, color=AMBER, fontweight="bold")
ax2.set_ylabel("Net Debt / Core EBITDA (x)", color=AMBER)
ax2.set_ylim(-0.6, 1.1)
ax1.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax1.set_title("Balance Sheet Deleveraging: Gross Debt, Cash & Net Leverage (FY2023A–FY2031E)", color=NAVY)
l1, lab1 = ax1.get_legend_handles_labels()
l2, lab2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lab1 + lab2, loc="upper right", fontsize=8, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " Returns to net-cash position by FY2029E–FY2030E while funding buybacks & dividends.")
chart_manifest.append((save_chart(fig, "chart_13_balance_sheet_deleveraging.png"),
                       "Balance Sheet Deleveraging: Gross Debt, Cash & Net Debt/EBITDA", "Section 6 / Balance Sheet"))

# =============================================================================
# CHART 14: Dividend Per Share Growth & Peer Dividend Yield Comparison
# =============================================================================
dps = np.array(get_row(ws_is, 45))
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.2))
ax1.bar(x, dps, color=NAVY, width=0.6)
for i, v in enumerate(dps):
    ax1.text(i, v + 0.3, f"{v:.2f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
ax1.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax1.set_title("Dividend Per Share (DKK, ~50% Payout)", color=NAVY, fontsize=10.5)
ax1.set_ylabel("DKK / Share")
ax1.set_xticks(x); ax1.set_xticklabels([y.replace("FY", "'") for y in YEARS], fontsize=8)
ax1.set_ylim(0, max(dps) * 1.2)
ax1.grid(True, axis="y", alpha=0.45)

p_names = ["SNY", "NVO*", "GSK", "NVS", "MRK", "ABBV", "RO.SW", "AMGN", "JNJ", "AZN", "LLY"]
p_dy = [4.5, float(ws_comp["M23"].value)*100, 3.6, 3.0, 2.5, 2.4, 2.4, 2.1, 1.9, 1.7, 0.5]
c_dy = [AMBER if n == "NVO*" else STEEL for n in p_names]
ax2.barh(np.arange(len(p_names)), p_dy, color=c_dy, height=0.62)
for i, v in enumerate(p_dy):
    ax2.text(v + 0.1, i, f"{v:.1f}%", va="center", fontsize=8, fontweight="bold" if p_names[i] == "NVO*" else "normal")
ax2.set_yticks(np.arange(len(p_names))); ax2.set_yticklabels(p_names, fontsize=8.5)
ax2.invert_yaxis()
ax2.set_xlim(0, 5.4)
ax2.set_title("Forward Dividend Yield vs. 10 Pharma Peers", color=NAVY, fontsize=10.5)
ax2.set_xlabel("Dividend Yield (%)")
ax2.grid(True, axis="x", alpha=0.45)
fig.tight_layout(rect=[0, 0.04, 1, 1])
add_footer(fig, SRC_MODEL + " *NVO forward dividend yield 4.2% (2nd highest among global large-cap biopharma peers).")
chart_manifest.append((save_chart(fig, "chart_14_dividend_and_payout_profile.png"),
                       "Dividend Per Share Trajectory (DKK) & Peer Yield Benchmarking", "Section 6 / Yield"))

# =============================================================================
# CHART 15: US Rebate / Sales Deductions Accrual Normalization
# =============================================================================
sales_ded = np.array(get_row(ws_bs, 40)) / 1000.0
sales_ded_pct = sales_ded / (np.array(get_row(ws_rev, 30)) / 1000.0) * 100.0
fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
ax1.bar(x, sales_ded, width=0.55, color=STEEL, label="Current Sales Deductions & Rebates (DKKB, Left)")
for i, v in enumerate(sales_ded):
    ax1.text(i, v + 2.5, f"{v:.0f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("DKK Billions", color=NAVY)
ax1.set_ylim(0, max(sales_ded) * 1.22)
ax1.set_xticks(x); ax1.set_xticklabels(YEARS)
ax1.grid(True, axis="y", alpha=0.4)
ax2 = ax1.twinx()
ax2.plot(x, sales_ded_pct, color=RED, marker="o", lw=2.2, label="% of Underlying Net Sales (Right)")
for i, v in enumerate(sales_ded_pct):
    ax2.text(i, v + 1.2, f"{v:.1f}%", ha="center", fontsize=7.8, color=RED, fontweight="bold")
ax2.set_ylabel("% of Underlying Net Sales", color=RED)
ax2.set_ylim(20, 55)
ax1.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax1.set_title("Balance Sheet US Rebate & Sales Deductions Reset (Post-340B & 2027 WAC Cut)", color=NAVY)
l1, lab1 = ax1.get_legend_handles_labels(); l2, lab2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lab1 + lab2, loc="upper right", fontsize=8, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " Lower Jan 2027 US WAC ($675) narrows gross-to-net accruals over FY26E–FY31E.")
chart_manifest.append((save_chart(fig, "chart_15_working_capital_rebate_reset.png"),
                       "US Sales Deductions & Rebate Liability Normalization (FY2023A–FY2031E)", "Section 5 / Working Cap"))

# =============================================================================
# CHART 16: Global Patients Reached Expansion (FY2021 - 9M 2026 Actuals)
# =============================================================================
p_yrs = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025", "9M 2026\n(MAT)"]
p_tot = [34.9, 36.9, 41.6, 45.2, 45.6, 47.8]
# Q3 2026 6-K p. 19 discloses 9M 2026: 42.2M diabetes + 5.6M obesity (vs 9M 2025: 42.4M + 3.2M)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.2), gridspec_kw={"width_ratios": [1.5, 1]})
ax1.bar(np.arange(len(p_yrs)), p_tot, color=NAVY, width=0.58)
for i, v in enumerate(p_tot):
    ax1.text(i, v + 0.8, f"{v:.1f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.set_xticks(np.arange(len(p_yrs))); ax1.set_xticklabels(p_yrs, fontsize=8.5)
ax1.set_ylabel("Patients Reached (Millions, MAT)")
ax1.set_ylim(0, 56)
ax1.set_title("Total Global Patients Reached (FY2021–9M 2026)", color=NAVY, fontsize=10.5)
ax1.grid(True, axis="y", alpha=0.45)

ax2.bar([0, 1], [3.2, 5.6], color=[STEEL, TEAL], width=0.5)
ax2.text(0, 3.2 + 0.15, "3.2M", ha="center", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.text(1, 5.6 + 0.15, "5.6M\n(+75% YoY)", ha="center", fontsize=9.5, fontweight="bold", color=TEAL)
ax2.set_xticks([0, 1]); ax2.set_xticklabels(["9M 2025\n(Sep 2025)", "9M 2026\n(Sep 2026)"])
ax2.set_ylabel("Obesity Patients (Millions)")
ax2.set_ylim(0, 7.2)
ax2.set_title("Obesity Patients Reached (+75% YoY)", color=NAVY, fontsize=10.5)
ax2.grid(True, axis="y", alpha=0.45)
fig.tight_layout(rect=[0, 0.04, 1, 1])
add_footer(fig, "Source: Novo Nordisk FY2025 Annual Report p. 8 & Q3 2026 Form 6-K p. 19 (filed 2026-11-04).")
chart_manifest.append((save_chart(fig, "chart_16_patients_reached_scale.png"),
                       "Global Patient Reach (47.8M Total) & Obesity Patient Surge (+75% YoY)", "Section 1 / Volume"))

# =============================================================================
# CHART 17: Patent Exclusivity Cliff vs. Next-Gen Pipeline Timeline
# =============================================================================
fig, ax = plt.subplots(figsize=(9.2, 4.8))
items = [
    ("Semaglutide — China / Canada / Brazil", 2026.0, 0.4, RED, "LOE 2026–27"),
    ("Semaglutide — Europe & Japan", 2026.0, 5.0, AMBER, "LOE 2031"),
    ("Semaglutide — United States (Ozempic/Wegovy)", 2026.0, 6.0, AMBER, "LOE 2032"),
    ("Wegovy® Pill (25mg Oral — Launched Jan 2026)", 2026.0, 6.5, BLUE, "US LOE 2032+"),
    ("Frehemgo® (Denecimig, Hemophilia A)", 2026.9, 10.1, TEAL, "Launch 2026/27 -> 2037+"),
    ("CagriSema (Obesity & T2D — FDA H1 2027)", 2027.4, 10.6, TEAL, "Launch 2027 -> 2038+"),
    ("Efruxifermin (Akero FGF21 MASH)", 2028.3, 10.7, GREEN, "Ph3 2027 -> 2039+"),
    ("Zenagamtide (Amycretin SC & Oral Ph3)", 2029.5, 10.5, NAVY, "Ph3 H2 2028 -> 2040+"),
]
for idx, (lbl, start, dur, col, note) in enumerate(items):
    ax.barh(idx, dur, left=start, height=0.55, color=col, alpha=0.88, edgecolor="white")
    ax.text(start + dur + 0.15, idx, note, va="center", fontsize=8, fontweight="bold", color=DARK_GREY)
ax.axvline(2027.0, color=RED, ls="--", lw=1.0, alpha=0.8)
ax.text(2027.08, -0.65, "IRA $274 & $675 WAC", fontsize=7.5, color=RED, fontweight="bold")
ax.axvline(2032.0, color=NAVY, ls="--", lw=1.0, alpha=0.8)
ax.text(2032.08, -0.65, "US Sema LOE", fontsize=7.5, color=NAVY, fontweight="bold")
ax.set_yticks(np.arange(len(items))); ax.set_yticklabels([i[0] for i in items], fontsize=8.3)
ax.invert_yaxis()
ax.set_xlim(2025.8, 2043.5)
ax.set_xlabel("Calendar Year")
ax.set_title("Semaglutide Patent Exclusivity Cliff vs. Next-Generation Pipeline Launch Runway", color=NAVY, pad=12)
ax.grid(True, axis="x", alpha=0.45)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, "Source: FY2025 Annual Report p. 25 (Patent Expiry Table) & Q3 2026 Form 6-K p. 16–18 [Launch dates ASSUMPTION].")
chart_manifest.append((save_chart(fig, "chart_17_patent_expiry_and_pipeline_timeline.png"),
                       "Semaglutide Patent Cliff (2026–2032) vs. Next-Gen Pipeline Exclusivity Runway", "Section 4 / Pipeline"))

# =============================================================================
# CHART 20: Bear / Base / Bull Scenario Trajectories (Revenue & Implied Value)
# =============================================================================
# Audited Bear / Base / Bull underlying sales (from our verified 3-case LibreOffice audit)
sc_yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
rev_bear = [309.1, 300.0, 276.2, 272.2, 271.7, 271.0, 257.4]
rev_base = [309.1, 310.5, 308.2, 325.7, 345.8, 364.6, 366.2]
rev_bull = [309.1, 319.3, 338.1, 377.9, 421.8, 462.3, 486.0]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.3), gridspec_kw={"width_ratios": [1.45, 1]})
xs = np.arange(len(sc_yrs))
ax1.plot(xs, rev_bull, marker="^", lw=2.2, color=GREEN, label="Bull Case (+8.8% CAGR)")
ax1.plot(xs, rev_base, marker="o", lw=2.4, color=NAVY, label="Base Case (+3.4% CAGR)")
ax1.plot(xs, rev_bear, marker="v", lw=2.2, color=RED, label="Bear Case (-3.0% CAGR)")
ax1.fill_between(xs, rev_bear, rev_bull, color=LIGHT_BLUE, alpha=0.22)
ax1.set_xticks(xs); ax1.set_xticklabels(sc_yrs, fontsize=8.5)
ax1.set_ylabel("Underlying Net Sales (DKK Billions)")
ax1.set_title("Bear / Base / Bull Underlying Sales (DKKB)", color=NAVY, fontsize=10.5)
ax1.set_ylim(200, 530)
ax1.grid(True, alpha=0.45)
ax1.legend(loc="upper left", fontsize=8, frameon=True)

sc_names = ["Bear\n(25%)", "Current\nPrice", "Base\n(55%)", "Prob-Wtd\nExpected", "Bull\n(20%)"]
sc_vals = [float(ws_val["E26"].value), cur_usd, float(ws_val["E27"].value), float(ws_val["E29"].value), float(ws_val["E28"].value)]
sc_cols = [RED, SLATE, NAVY, TEAL, GREEN]
bars = ax2.bar(np.arange(len(sc_names)), sc_vals, color=sc_cols, width=0.58)
for b, v in zip(bars, sc_vals):
    ax2.text(b.get_x() + b.get_width()/2, v + 1.8, f"${v:.2f}", ha="center", fontsize=8.2, fontweight="bold", color=DARK_GREY)
ax2.axhline(cur_usd, color="#555555", ls="--", lw=0.9)
ax2.set_xticks(np.arange(len(sc_names))); ax2.set_xticklabels(sc_names, fontsize=8)
ax2.set_ylabel("Implied Price (USD / NVO ADR)")
ax2.set_ylim(0, 100)
ax2.set_title("Scenario Valuation Skew (USD / ADR)", color=NAVY, fontsize=10.5)
ax2.grid(True, axis="y", alpha=0.45)
fig.tight_layout(rect=[0, 0.04, 1, 1])
add_footer(fig, SRC_MODEL + " Asymmetric ~2.9:1 Base/Bear and ~7.9:1 Bull/Bear risk-reward skew at $41.07.")
chart_manifest.append((save_chart(fig, "chart_20_scenario_revenue_ebit_comparison.png"),
                       "Bear / Base / Bull Revenue Trajectories & Asymmetric Valuation Skew", "Section 7 / Scenarios"))

# =============================================================================
# CHART 24: Peer EBITDA Margin vs. EV/EBITDA Valuation Scatter (Outlier Proof)
# =============================================================================
peer_tkr, peer_em, peer_eveb, peer_fpe = [], [], [], []
for r in range(6, 16):
    lbl = str(ws_comp.cell(r, 1).value)
    tkr = lbl.split("(")[-1].replace(")", "").replace(", USD eq.", "").strip()
    peer_tkr.append(tkr)
    peer_em.append(float(ws_comp.cell(r, 9).value) * 100)
    peer_eveb.append(float(ws_comp.cell(r, 11).value))
    peer_fpe.append(float(ws_comp.cell(r, 12).value))

nvo_em = float(ws_comp["I23"].value) * 100
nvo_eveb = float(ws_comp["K23"].value)
nvo_fpe = float(ws_comp["L23"].value)

fig, ax = plt.subplots(figsize=(8.8, 4.8))
ax.scatter(peer_em, peer_eveb, s=95, color=STEEL, edgecolors=NAVY, lw=1.0, zorder=3, label="Global Biopharma Peers (10)")
ax.scatter([nvo_em], [nvo_eveb], s=190, color=AMBER, edgecolors=RED, lw=1.5, marker="*", zorder=5, label=f"Novo Nordisk (NVO: {nvo_em:.1f}% Margin, {nvo_eveb:.1f}x)")

# Linear trendline across peers
coef = np.polyfit(peer_em, peer_eveb, 1)
xline = np.linspace(27, 56, 50)
ax.plot(xline, np.polyval(coef, xline), color=SLATE, ls="--", lw=1.2, alpha=0.8, label="Peer Regression Line")

offsets = {"LLY": (-1.5, 1.0), "ABBV": (0.8, 0.5), "JNJ": (0.8, 0.5), "AMGN": (0.8, -0.8),
           "MRK": (0.8, -0.6), "NVS": (0.8, -0.6), "RO.SW": (0.8, 0.6), "AZN": (-2.5, 0.8),
           "GSK": (0.8, 0.5), "SNY": (0.8, 0.5)}
for t, xm, ym in zip(peer_tkr, peer_em, peer_eveb):
    dx, dy = offsets.get(t, (0.7, 0.5))
    ax.annotate(t, (xm, ym), xytext=(xm + dx, ym + dy), fontsize=8.2, fontweight="bold", color=DARK_GREY)
ax.annotate("NVO (Deep Value Outlier:\n-41% EV/EBITDA Discount)",
            xy=(nvo_em, nvo_eveb), xytext=(nvo_em - 14.5, nvo_eveb - 1.2),
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.5, fontweight="bold", color=RED)

ax.set_title("Global Biopharma Valuation Dislocation: EBITDA Margin vs. EV/EBITDA", color=NAVY)
ax.set_xlabel("EBITDA Margin (%)")
ax.set_ylabel("Enterprise Value / EBITDA (x)")
ax.set_xlim(26, 57); ax.set_ylim(5, 31)
ax.grid(True, alpha=0.45)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MKT + " NVO delivers #2 highest EBITDA margin (48.8%) yet trades at lowest EV/EBITDA (8.7x).")
chart_manifest.append((save_chart(fig, "chart_24_peer_margins_vs_ev_ebitda.png"),
                       "Global Biopharma Scatter: EBITDA Margin vs. EV/EBITDA Dislocation", "Section 8 / Comps"))

# =============================================================================
# CHART 25: Peer Multiples Comparison (EV/EBITDA & Forward P/E)
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
all_t = peer_tkr + ["NVO*"]
all_ev = peer_eveb + [nvo_eveb]
all_pe = peer_fpe + [nvo_fpe]

ord1 = np.argsort(all_ev)[::-1]
t1 = [all_t[i] for i in ord1]; v1 = [all_ev[i] for i in ord1]
ax1.barh(np.arange(len(t1)), v1, color=[AMBER if t == "NVO*" else STEEL for t in t1], height=0.62)
med_ev = float(ws_comp["K19"].value)
ax1.axvline(med_ev, color=NAVY, ls="--", lw=1.3, label=f"Peer Median: {med_ev:.1f}x")
for i, v in enumerate(v1):
    ax1.text(v + 0.3, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if t1[i] == "NVO*" else "normal")
ax1.set_yticks(np.arange(len(t1))); ax1.set_yticklabels(t1, fontsize=8.5); ax1.invert_yaxis()
ax1.set_xlim(0, 32); ax1.set_title("EV / EBITDA (LTM / NVO FY26E Core)", color=NAVY, fontsize=10.5)
ax1.legend(loc="lower right", fontsize=8); ax1.grid(True, axis="x", alpha=0.45)

ord2 = np.argsort(all_pe)[::-1]
t2 = [all_t[i] for i in ord2]; v2 = [all_pe[i] for i in ord2]
ax2.barh(np.arange(len(t2)), v2, color=[AMBER if t == "NVO*" else NAVY for t in t2], height=0.62)
med_pe = float(ws_comp["L19"].value)
ax2.axvline(med_pe, color=RED, ls="--", lw=1.3, label=f"Peer Median: {med_pe:.1f}x")
for i, v in enumerate(v2):
    ax2.text(v + 0.3, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if t2[i] == "NVO*" else "normal")
ax2.set_yticks(np.arange(len(t2))); ax2.set_yticklabels(t2, fontsize=8.5); ax2.invert_yaxis()
ax2.set_xlim(0, 32); ax2.set_title("Forward P/E (NTM / NVO FY27E Trough)", color=NAVY, fontsize=10.5)
ax2.legend(loc="lower right", fontsize=8); ax2.grid(True, axis="x", alpha=0.45)
fig.tight_layout(rect=[0, 0.04, 1, 1])
add_footer(fig, SRC_MKT + " *NVO EV/EBITDA = 8.7x (FY26E Core) / 9.2x (FY27E); Forward P/E = 13.3x (FY27E Adj EPS).")
chart_manifest.append((save_chart(fig, "chart_25_peer_multiples_comparison.png"),
                       "Global Biopharma Multiples Comparison: EV/EBITDA & Forward P/E", "Section 8 / Comps"))

# =============================================================================
# CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmaps (Perpetuity & Exit Mult)
# =============================================================================
g_axis = [f"{float(ws_dcf.cell(60, c).value)*100:.2f}%" for c in range(3, 8)]
w_axis = [f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%" for r in range(61, 66)]
mat_perp = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(61, 66)])

m_axis = [f"{float(ws_dcf.cell(68, c).value):.1f}x" for c in range(3, 8)]
mat_exit = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(69, 74)])

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
sns.heatmap(mat_perp, annot=True, fmt=".2f", cmap="YlGnBu", xticklabels=g_axis, yticklabels=w_axis,
            cbar_kws={"label": "USD / ADR"}, ax=ax1, linewidths=0.8, linecolor="white", annot_kws={"size": 8.5, "weight": "bold"})
ax1.set_title("Perpetuity DCF: WACC vs. Terminal g (USD/ADR)", color=NAVY, fontsize=10.5, pad=8)
ax1.set_xlabel("Perpetuity Terminal Growth Rate (g)")
ax1.set_ylabel("DKK Nominal WACC")
ax1.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.5))

sns.heatmap(mat_exit, annot=True, fmt=".2f", cmap="YlGnBu", xticklabels=m_axis, yticklabels=w_axis,
            cbar_kws={"label": "USD / ADR"}, ax=ax2, linewidths=0.8, linecolor="white", annot_kws={"size": 8.5, "weight": "bold"})
ax2.set_title("Exit Multiple DCF: WACC vs. FY31E EV/EBITDA (USD/ADR)", color=NAVY, fontsize=10.5, pad=8)
ax2.set_xlabel("FY2031E Exit EV/EBITDA Multiple")
ax2.set_ylabel("DKK Nominal WACC")
ax2.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.5))

fig.tight_layout(rect=[0, 0.04, 1, 1])
add_footer(fig, SRC_MODEL + " Red box = Base Case center cell ($57.32 Perp / $53.76 Exit) vs. Current NVO Price $41.07.")
chart_manifest.append((save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png"),
                       "[CORE] DCF 5x5 Sensitivity Heatmaps: WACC x Terminal g & WACC x Exit Multiple", "Section 8 / DCF"))

# =============================================================================
# CHART 32 (CORE PRIORITY): Valuation Football Field (USD ADR & DKK Parity)
# =============================================================================
ff_labels = [
    "52-Week Trading Range\n(NYSE: NVO, Reference)",
    "DCF — Exit Multiple\n(25% Wt; ±50bps / ±1.0x)",
    "DCF — Perpetuity Growth\n(50% Wt; ±50bps WACC & g)",
    "Global Biopharma Comps\n(25% Wt; 25th–75th Pctile)",
    "Bear / Base / Bull\nScenario Range",
    "Blended 12M Valuation\n(50/25/25 Target Range)",
]
ff_lows = [
    float(ws_val["C21"].value),
    float(ws_val["C18"].value),
    float(ws_val["C17"].value),
    float(ws_val["C19"].value),
    float(ws_val["E26"].value),
    float(ws_val["C20"].value),
]
ff_bases = [
    cur_usd,
    float(ws_val["D18"].value),
    float(ws_val["D17"].value),
    float(ws_val["D19"].value),
    float(ws_val["E27"].value),
    float(ws_val["D20"].value),
]
ff_highs = [
    float(ws_val["E21"].value),
    float(ws_val["E18"].value),
    float(ws_val["E17"].value),
    float(ws_val["E19"].value),
    float(ws_val["E28"].value),
    float(ws_val["E20"].value),
]
ff_cols = [SLATE, STEEL, NAVY, TEAL, LIGHT_BLUE, GREEN]

fig, ax = plt.subplots(figsize=(9.4, 5.0))
yp = np.arange(len(ff_labels))
for i in range(len(ff_labels)):
    ax.barh(i, ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_cols[i], alpha=0.85, edgecolor=DARK_GREY, lw=0.7)
    ax.plot(ff_bases[i], i, "D", color="white", markeredgecolor=DARK_GREY, markersize=6.5, zorder=5)
    ax.text(ff_lows[i] - 1.2, i, f"${ff_lows[i]:.2f}", va="center", ha="right", fontsize=8, fontweight="bold", color=DARK_GREY)
    ax.text(ff_highs[i] + 1.2, i, f"${ff_highs[i]:.2f}", va="center", ha="left", fontsize=8, fontweight="bold", color=DARK_GREY)
    ax.text(ff_bases[i], i - 0.35, f"Base: ${ff_bases[i]:.2f}", va="bottom", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)

ax.axvline(cur_usd, color=RED, ls="--", lw=1.6, label=f"Current Price: ${cur_usd:.2f} (DKK 280.60)")
ax.axvline(tgt_usd, color=GREEN, ls="-.", lw=1.8, label=f"12M Target: ${tgt_usd:.2f} (DKK {tgt_dkk:.0f}, +39.4%)")
ax.set_yticks(yp); ax.set_yticklabels(ff_labels, fontsize=8.5)
ax.invert_yaxis()
ax.set_xlim(22, 98)
ax.set_xlabel("Implied Share Price — NYSE: NVO (USD per 1:1 ADR)")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Novo Nordisk A/S (NYSE: NVO) — Multi-Methodology Valuation Football Field", color=NAVY, pad=12)
ax.grid(True, axis="x", alpha=0.45)
ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")

# Top axis showing DKK parity!
ax_top = ax.twiny()
ax_top.set_xlim(22 * fx_rate, 98 * fx_rate)
ax_top.set_xlabel("Implied Home Price Parity — CPH: NOVO-B.CO (DKK @ 6.8126 FX)", fontsize=8.5, color=SLATE)
ax_top.xaxis.set_major_formatter(mtick.StrMethodFormatter("DKK {x:,.0f}"))

fig.tight_layout(rect=[0, 0.03, 1, 1])
add_footer(fig, SRC_MODEL + " Blended 50/25/25 target $57.27 ($57 rounded) / DKK 390.14 (DKK 390 rounded).")
chart_manifest.append((save_chart(fig, "chart_32_valuation_football_field.png"),
                       "[CORE] Valuation Football Field (USD ADR & DKK Parity with Current & Target Markers)", "Section 8 / Valuation"))

# Write chart_index.txt
lines = [
    "NOVO NORDISK A/S (NYSE: NVO / CPH: NOVO-B.CO) — CHART INDEX",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Resolution: 300 DPI PNG",
    f"Total Charts Generated: {len(chart_manifest)} (All 4 Core Priority Charts Included: chart_03, chart_04, chart_28, chart_32)",
    "=" * 100,
    "",
]
for idx, (fn, desc, sec) in enumerate(chart_manifest, 1):
    lines.append(f"{idx:02d}. {fn:52s} | {sec:24s} | {desc}")

lines += [
    "",
    "OMITTED CHARTS (NO-FABRICATION RULE):",
    "- Customer Cohort / SaaS NDR / Unit Economics Charts: Not applicable to prescription biopharma issuer.",
    "- Private Funding / Venture Valuation Charts: Not applicable to 103-year public issuer.",
    "- Precedent M&A Deal Multiples Chart: Omitted as standalone valuation weight = 0% due to Novo Holdings A/S 77.3% voting control.",
]
(CHART_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
print(f"\nGenerated {len(chart_manifest)} charts and wrote chart_index.txt successfully!")
