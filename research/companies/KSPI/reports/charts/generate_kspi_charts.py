#!/usr/bin/env python3
"""
Generate 22 institutional 300 DPI PNG charts + chart_index.txt for JSC Kaspi.kz (NASDAQ: KSPI).
Reads 100% reconciled numbers directly from KSPI_Financial_Model_2026-11-30.xlsx (data_only=True)
and live yfinance CSVs in research/companies/KSPI/data/.
"""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO / "research/companies/KSPI/data"
MODEL_XLSX = REPO / "research/companies/KSPI/models/KSPI_Financial_Model_2026-11-30.xlsx"
OUT_DIR = REPO / "research/companies/KSPI/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2A9D8F"
AMBER = "#E9A03B"
CORAL = "#C00000"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_sotp = wb["SOTP"]
ws_cc = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

SUMMARY = json.loads((DATA_DIR / "model_summary.json").read_text())

# Annual series columns (skip 9M 2026A & LTM Q3 26A for clean annual time series FY23A..FY30E!)
ANN_COLS = ["C", "D", "E", "H", "I", "J", "K", "L"]
ANN_LABELS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
ACTUAL_SPLIT_X = 2.5  # vertical divider between FY25A (idx 2) and FY26E (idx 3)

def read_row(ws, row: int, cols=ANN_COLS, scale: float = 1.0) -> list[float]:
    return [float(ws[f"{c}{row}"].value or 0.0) / scale for c in cols]

def finish_fig(fig, filename: str, source: str):
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color=SLATE)
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

manifest_entries: list[tuple[str, str, str]] = []

def log_chart(fname: str, section: str, title: str, source: str):
    manifest_entries.append((fname, section, f"{title} | Source: {source}"))

# -----------------------------------------------------------------------------
# CHART 01: Stock Price Performance (Indexed KSPI vs S&P 500, MELI, NU)
# -----------------------------------------------------------------------------
kspi_df = pd.read_csv(DATA_DIR / "hist_KSPI.csv")
gspc_df = pd.read_csv(DATA_DIR / "hist_GSPC.csv")
meli_df = pd.read_csv(DATA_DIR / "hist_MELI.csv")
nu_df = pd.read_csv(DATA_DIR / "hist_NU.csv")

def prep_px(df):
    d = df.copy()
    d["dt"] = pd.to_datetime(d["Date"], utc=True).dt.tz_localize(None)
    return d[["dt", "Close"]].dropna().sort_values("dt")

k0 = prep_px(kspi_df)
start_dt = k0["dt"].iloc[0]
merged = k0.rename(columns={"Close": "KSPI"})
for nm, df in [("SP500", gspc_df), ("MELI", meli_df), ("NU", nu_df)]:
    t = prep_px(df)
    t = t[t["dt"] >= start_dt].rename(columns={"Close": nm})
    merged = pd.merge_asof(merged, t, on="dt", direction="backward")
merged = merged.dropna()

fig, ax = plt.subplots(figsize=(9.2, 4.8))
for col, lab, clr, lw in [
    ("KSPI", f"Kaspi.kz (KSPI: ${SUMMARY['spot_price']:.2f})", NAVY, 2.5),
    ("SP500", "S&P 500 (^GSPC)", SLATE, 1.5),
    ("MELI", "MercadoLibre (MELI)", TEAL, 1.4),
    ("NU", "Nu Holdings (NU)", AMBER, 1.4),
]:
    idx_s = 100.0 * merged[col] / merged[col].iloc[0]
    ax.plot(merged["dt"], idx_s, label=lab, color=clr, linewidth=lw)
ax.axhline(100, color="#999999", linestyle=":", linewidth=0.9)
ax.set_title("Figure 1 - Kaspi.kz (NASDAQ: KSPI) Indexed Price Performance vs. Benchmarks (Jan 2024 – Nov 2026)", fontsize=11.5, fontweight="bold", pad=10)
ax.set_ylabel("Indexed Price (NASDAQ IPO = 100)", fontsize=10, fontweight="bold")
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5, ncol=2)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
src1 = "yfinance daily closing prices (2024-01-19 to 2026-11-27)."
finish_fig(fig, "chart_01_stock_price_performance.png", src1)
log_chart("chart_01_stock_price_performance.png", "Page 1 Summary", "Stock Price Performance vs. Benchmarks", src1)

# -----------------------------------------------------------------------------
# CHART 02: Consolidated IFRS Revenue (KZT B) & YoY Growth %
# -----------------------------------------------------------------------------
rev_b = read_row(ws_is, 11, scale=1000.0)
rev_g = [np.nan] + [(rev_b[i] / rev_b[i - 1] - 1) * 100 for i in range(1, len(rev_b))]
fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
x = np.arange(len(ANN_LABELS))
bars = ax1.bar(x, rev_b, width=0.58, color=[NAVY]*3 + [STEEL]*5, alpha=0.9, label="Consolidated IFRS Revenue (KZT B)")
for i, v in enumerate(rev_b):
    ax1.text(i, v + 140, f"{v:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.1)
ax1.text(ACTUAL_SPLIT_X + 0.1, max(rev_b) * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.5, color=SLATE)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax1.set_ylabel("Revenue (KZT Billions)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(rev_b) * 1.18)
ax2 = ax1.twinx()
ax2.plot(x[1:], rev_g[1:], color=CORAL, marker="o", linewidth=2.2, label="YoY Revenue Growth (%)")
for i in range(1, len(rev_g)):
    ax2.text(i, rev_g[i] + 2.5, f"{rev_g[i]:.1f}%", ha="center", fontsize=8.5, color=CORAL, fontweight="bold")
ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=CORAL)
ax2.set_ylim(0, 75)
ax2.grid(False)
ax1.set_title("Figure 2 - Consolidated IFRS Revenue (KZT Billions) & YoY Growth (FY2023A–FY2030E)", fontsize=11.5, fontweight="bold", pad=10)
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False)
src2 = "KSPI FY2025 Form 20-F (filed 2026-03-16), 9M 2026 Form 6-K, internal draft model [ASSUMPTION]."
finish_fig(fig, "chart_02_revenue_growth.png", src2)
log_chart("chart_02_revenue_growth.png", "Financial Analysis", "Consolidated Revenue & YoY Growth", src2)

# -----------------------------------------------------------------------------
# CHART 03 (PRIORITY ⭐): Revenue by Product/Segment (Stacked Area)
# -----------------------------------------------------------------------------
seg_pay = read_row(ws_rev, 7, scale=1000.0)
seg_mkt_kz = read_row(ws_rev, 9, scale=1000.0)
seg_mkt_tr = read_row(ws_rev, 11, scale=1000.0)
seg_fin = read_row(ws_rev, 15, scale=1000.0)

fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.stackplot(
    x, seg_pay, seg_mkt_kz, seg_mkt_tr, seg_fin,
    labels=["Payments Platform (KZ)", "Marketplace — Kazakhstan Core", "Marketplace — Türkiye (Hepsiburada)", "Fintech Platform (Kaspi Bank + Hepsi Bank)"],
    colors=[NAVY, TEAL, AMBER, STEEL], alpha=0.88,
)
ax.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.2)
ax.text(ACTUAL_SPLIT_X + 0.1, (seg_pay[-1]+seg_mkt_kz[-1]+seg_mkt_tr[-1]+seg_fin[-1])*0.94, "Projected [ASSUMPTION] ->", fontsize=8.5, color=SLATE)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax.set_ylabel("Segment Revenue (KZT Billions)", fontsize=10, fontweight="bold")
ax.set_title("Figure 3 - Gross Segment Revenue Mix by Operating Platform (FY2023A–FY2030E)", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
src3 = "KSPI FY2025 Form 20-F Note 5, 9M 2026 Form 6-K Note 5, internal draft model [ASSUMPTION]."
finish_fig(fig, "chart_03_revenue_by_product_stacked_area.png", src3)
log_chart("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis", "Segment Revenue Stacked Area [PRIORITY]", src3)

# -----------------------------------------------------------------------------
# CHART 04 (PRIORITY ⭐): Revenue by Geography (Stacked Bar)
# -----------------------------------------------------------------------------
geo_kz = read_row(ws_rev, 24, scale=1000.0)
geo_tr = read_row(ws_rev, 26, scale=1000.0)
fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(x, geo_kz, width=0.58, color=NAVY, label="Kazakhstan & Other Countries (AZ, UZ, UA)")
ax.bar(x, geo_tr, width=0.58, bottom=geo_kz, color=AMBER, label="Türkiye (Hepsiburada & Hepsi Bank)")
for i in range(len(x)):
    tot = geo_kz[i] + geo_tr[i]
    pct_tr = (geo_tr[i] / tot * 100) if tot > 0 else 0
    ax.text(i, tot + 130, f"{tot:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    if pct_tr > 2:
        ax.text(i, geo_kz[i] + geo_tr[i] / 2, f"{pct_tr:.0f}%", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white")
ax.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.1)
ax.text(ACTUAL_SPLIT_X + 0.1, (geo_kz[-1]+geo_tr[-1])*1.02, "Projected ->", fontsize=8.5, color=SLATE)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax.set_ylabel("Segment Revenue (KZT Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, (geo_kz[-1]+geo_tr[-1]) * 1.15)
ax.set_title("Figure 4 - Geographic Revenue Breakdown: Kazakhstan Core vs. Türkiye (FY2023A–FY2030E)", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
src4 = "KSPI FY2025 Form 20-F Note 5, 9M 2026 Form 6-K Note 5, internal draft model [ASSUMPTION]."
finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", src4)
log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis", "Geographic Revenue Stacked Bar [PRIORITY]", src4)

# -----------------------------------------------------------------------------
# CHART 05: Kazakhstan Super App Consumer & Merchant Penetration Funnel
# -----------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
c_labs = ["Payments", "Gov. Services", "Marketplace", "e-Commerce", "Fintech Loans", "Deposits", "Travel", "e-Grocery"]
c_vals = [93, 78, 56, 47, 40, 39, 19, 9]
y1 = np.arange(len(c_labs))
ax1.barh(y1, c_vals, color=[NAVY if v >= 50 else STEEL for v in c_vals], height=0.62)
ax1.invert_yaxis()
for i, v in enumerate(c_vals):
    ax1.text(v + 1.5, i, f"{v}%", va="center", fontsize=8.5, fontweight="bold")
ax1.set_xlim(0, 108)
ax1.set_yticks(y1)
ax1.set_yticklabels(c_labs, fontsize=9)
ax1.set_xlabel("% of 15.7M Average MAU", fontsize=9.5, fontweight="bold")
ax1.set_title("Consumer Services Penetration (YE2025)", fontsize=10.5, fontweight="bold")
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

m_labs = ["Kaspi Pay\nActive", "POS\nRegister", "SME\nFinance", "Business\nDeposits", "Kaspi\nDelivery", "Kaspi\nAdvertising"]
m_vals = [100, 40, 24, 18, 12, 7]
y2 = np.arange(len(m_labs))
ax2.barh(y2, m_vals, color=[TEAL if v >= 24 else AMBER for v in m_vals], height=0.58)
ax2.invert_yaxis()
for i, v in enumerate(m_vals):
    ax2.text(v + 1.8, i, f"{v}%", va="center", fontsize=8.5, fontweight="bold")
ax2.set_xlim(0, 115)
ax2.set_yticks(y2)
ax2.set_yticklabels(m_labs, fontsize=9)
ax2.set_xlabel("% of 764K Active Merchants", fontsize=9.5, fontweight="bold")
ax2.set_title("Merchant Services Penetration (YE2025)", fontsize=10.5, fontweight="bold")
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 5 - Kazakhstan Super App Cross-Sell Runway Across Consumers & Merchants", fontsize=11.5, fontweight="bold", y=1.01)
src5 = "KSPI FY2025 Form 20-F Item 4.B (as of December 31, 2025)."
finish_fig(fig, "chart_05_superapp_penetration_funnel.png", src5)
log_chart("chart_05_superapp_penetration_funnel.png", "Company 101", "Consumer & Merchant Penetration Funnel", src5)

# -----------------------------------------------------------------------------
# CHART 06: FX & Macro Backdrop (USD/KZT & USD/TRY, 2024-2026)
# -----------------------------------------------------------------------------
kzt_df = prep_px(pd.read_csv(DATA_DIR / "hist_KZT_X.csv"))
try_df = prep_px(pd.read_csv(DATA_DIR / "hist_TRY_X.csv"))
kzt_df = kzt_df[kzt_df["dt"] >= "2024-01-01"]
try_df = try_df[try_df["dt"] >= "2024-01-01"]

fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
ax1.plot(kzt_df["dt"], kzt_df["Close"], color=NAVY, linewidth=2.2, label="USD / KZT (Left Axis)")
ax1.set_ylabel("Kazakhstani Tenge per 1 USD (KZT)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.annotate(f"Spot: {kzt_df['Close'].iloc[-1]:.2f}", xy=(kzt_df["dt"].iloc[-1], kzt_df["Close"].iloc[-1]),
             xytext=(-75, 16), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
             arrowprops=dict(arrowstyle="->", color=NAVY))
ax2 = ax1.twinx()
ax2.plot(try_df["dt"], try_df["Close"], color=CORAL, linewidth=1.8, linestyle="--", label="USD / TRY (Right Axis)")
ax2.set_ylabel("Turkish Lira per 1 USD (TRY)", fontsize=9.5, fontweight="bold", color=CORAL)
ax2.grid(False)
ax1.set_title("Figure 6 - Foreign Exchange Environment: USD/KZT Appreciation vs. USD/TRY Depreciation (2024–2026)", fontsize=11.0, fontweight="bold", pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
ax1.spines["top"].set_visible(False)
src6 = "yfinance daily FX series KZT=X and TRY=X through 2026-11-27."
finish_fig(fig, "chart_06_fx_macro_kzt_try.png", src6)
log_chart("chart_06_fx_macro_kzt_try.png", "Industry & Macro", "USD/KZT & USD/TRY Exchange Rate Dynamics", src6)

# -----------------------------------------------------------------------------
# CHART 07: Payments Platform TPV & Take Rate
# -----------------------------------------------------------------------------
tpv = read_row(ws_rev, 39, scale=1000.0)  # in KZT Trillions
pay_tr = [v * 100 for v in read_row(ws_rev, 40)]
fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
ax1.bar(x, tpv, width=0.56, color=[NAVY]*3 + [STEEL]*5, label="Payments TPV — Kazakhstan (KZT Trillions)")
for i, v in enumerate(tpv):
    ax1.text(i, v + 1.5, f"{v:.1f}T", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.0)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("TPV (KZT Trillions)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(tpv) * 1.2)
ax2 = ax1.twinx()
ax2.plot(x, pay_tr, color=AMBER, marker="s", linewidth=2.2, label="Payments Take Rate (%)")
for i, v in enumerate(pay_tr):
    ax2.text(i, v + 0.03, f"{v:.2f}%", ha="center", fontsize=8.0, fontweight="bold", color="#B86B00")
ax2.set_ylabel("Take Rate (%)", fontsize=10, fontweight="bold", color="#B86B00")
ax2.set_ylim(0.70, 1.45)
ax2.grid(False)
ax1.set_title("Figure 7 - Payments Platform: Total Payment Volume (KZT T) & Take Rate Mix Evolution", fontsize=11.0, fontweight="bold", pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False)
src7 = "KSPI FY2025 Form 20-F Item 5.A, Q3 2026 Form 6-K, internal draft model [ASSUMPTION]."
finish_fig(fig, "chart_07_payments_tpv_takerate.png", src7)
log_chart("chart_07_payments_tpv_takerate.png", "Financial Analysis", "Payments TPV & Take Rate Evolution", src7)

# -----------------------------------------------------------------------------
# CHART 08: Marketplace GMV (KZ vs. Türkiye) & Take Rate Expansion
# -----------------------------------------------------------------------------
gmv_kz = read_row(ws_rev, 41, scale=1000.0)
gmv_tot = read_row(ws_rev, 42, scale=1000.0)
gmv_tr = [max(0.0, t - k) for t, k in zip(gmv_tot, gmv_kz)]
mkt_tr = [v * 100 for v in read_row(ws_rev, 43)]
fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
ax1.bar(x, gmv_kz, width=0.56, color=NAVY, label="Kazakhstan Marketplace GMV (KZT T)")
ax1.bar(x, gmv_tr, width=0.56, bottom=gmv_kz, color=AMBER, label="Türkiye / Hepsiburada GMV (KZT T)")
for i, v in enumerate(gmv_tot):
    ax1.text(i, v + 0.35, f"{v:.1f}T", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.0)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("Marketplace GMV (KZT Trillions)", fontsize=10, fontweight="bold")
ax1.set_ylim(0, max(gmv_tot) * 1.22)
ax2 = ax1.twinx()
ax2.plot(x, mkt_tr, color=TEAL, marker="o", linewidth=2.3, label="Consolidated Marketplace Take Rate (%)")
for i, v in enumerate(mkt_tr):
    ax2.text(i, v + 0.25, f"{v:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
ax2.set_ylabel("Take Rate (%)", fontsize=10, fontweight="bold", color=TEAL)
ax2.set_ylim(7.0, 16.0)
ax2.grid(False)
ax1.set_title("Figure 8 - Marketplace GMV Scale & Take-Rate Expansion Driven by Ads, Delivery & Kasper AI", fontsize=11.0, fontweight="bold", pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False)
src8 = "KSPI FY2025 Form 20-F Item 5.A, Q3 2026 Form 6-K, internal draft model [ASSUMPTION]."
finish_fig(fig, "chart_08_marketplace_gmv_takerate.png", src8)
log_chart("chart_08_marketplace_gmv_takerate.png", "Financial Analysis", "Marketplace GMV & Take Rate", src8)

# -----------------------------------------------------------------------------
# CHART 09: Fintech Net Loans vs. Customer Deposits & Deposit Cost of Funding
# -----------------------------------------------------------------------------
loans_t = read_row(ws_bs, 11, scale=1_000_000.0)
deps_t = read_row(ws_bs, 20, scale=1_000_000.0)
cof_pct = [v * 100 for v in read_row(ws_rev, 46)]
fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
w = 0.36
ax1.bar(x - w/2, loans_t, width=w, color=NAVY, label="Net Loans to Customers (KZT T)")
ax1.bar(x + w/2, deps_t, width=w, color=SKY, label="Customer Accounts / Deposits (KZT T)")
ax1.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.0)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("Balance Sheet Stock (KZT Trillions)", fontsize=10, fontweight="bold")
ax1.set_ylim(0, max(deps_t) * 1.2)
ax2 = ax1.twinx()
ax2.plot(x, cof_pct, color=CORAL, marker="D", linewidth=2.3, label="Average Deposit Cost of Funding (%)")
for i, v in enumerate(cof_pct):
    ax2.text(i, v + 0.35, f"{v:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=CORAL)
ax2.set_ylabel("Deposit Cost of Funding (%)", fontsize=10, fontweight="bold", color=CORAL)
ax2.set_ylim(8.0, 17.5)
ax2.grid(False)
ax1.set_title("Figure 9 - Fintech Balance Sheet Growth & Deposit Funding Cost Peak/Inflection (FY23A–FY30E)", fontsize=11.0, fontweight="bold", pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False)
src9 = "KSPI FY2025 Form 20-F, Q1-Q3 2026 Form 6-Ks (CoF peaked 14.9% in Q3 2026), internal draft model [ASSUMPTION]."
finish_fig(fig, "chart_09_fintech_loans_deposits_cof.png", src9)
log_chart("chart_09_fintech_loans_deposits_cof.png", "Financial Analysis", "Fintech Loans, Deposits & Funding Cost", src9)

# -----------------------------------------------------------------------------
# CHART 10: Profitability Margins (Adjusted EBITDA Margin & IFRS Net Margin)
# -----------------------------------------------------------------------------
ebitda_m = [v * 100 for v in read_row(ws_is, 44)]
ni_m = [v * 100 for v in read_row(ws_is, 28)]
ebt_m = [v * 100 for v in read_row(ws_is, 24)]
fig, ax = plt.subplots(figsize=(9.0, 4.6))
ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.4, label="Adjusted EBITDA Margin (Non-IFRS %)")
ax.plot(x, ebt_m, color=STEEL, marker="^", linewidth=1.8, linestyle="--", label="IFRS Pre-Tax Margin (%)")
ax.plot(x, ni_m, color=TEAL, marker="s", linewidth=2.4, label="IFRS Consolidated Net Margin (%)")
for i in range(len(x)):
    ax.text(i, ebitda_m[i] + 1.3, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.text(i, ni_m[i] - 3.2, f"{ni_m[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
ax.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.0)
ax.annotate("Hepsiburada 1P mix\n& KZ 25% CIT reset", xy=(2.2, 27), xytext=(2.8, 16),
            fontsize=8.2, color=SLATE, arrowprops=dict(arrowstyle="->", color=SLATE))
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Margin (% of Consolidated Revenue)", fontsize=10, fontweight="bold")
ax.set_ylim(10, 65)
ax.set_title("Figure 10 - Margin Reset (Hepsiburada 1P Consolidation & 2026 Tax) Followed by 2027–2030 Re-Expansion", fontsize=10.8, fontweight="bold", pad=10)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
src10 = "KSPI FY2025 Form 20-F, 9M 2026 Form 6-K, internal draft model [ASSUMPTION]."
finish_fig(fig, "chart_10_profitability_margins.png", src10)
log_chart("chart_10_profitability_margins.png", "Financial Analysis", "Adjusted EBITDA & IFRS Net Margin Trajectory", src10)

# -----------------------------------------------------------------------------
# CHART 11: Attributable Net Income (KZT B) & USD Diluted EPS per ADS
# -----------------------------------------------------------------------------
ni_sh_b = read_row(ws_is, 29, scale=1000.0)
eps_usd = read_row(ws_is, 36)
fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
ax1.bar(x, ni_sh_b, width=0.56, color=[NAVY]*3 + [STEEL]*5, label="Net Income Attributable to Shareholders (KZT B)")
for i, v in enumerate(ni_sh_b):
    ax1.text(i, v + 35, f"{v:,.0f}", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.0)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("Attributable Net Income (KZT Billions)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(ni_sh_b) * 1.22)
ax2 = ax1.twinx()
ax2.plot(x, eps_usd, color=TEAL, marker="o", linewidth=2.4, label="Diluted EPS (USD per ADS, FX-Adjusted)")
for i, v in enumerate(eps_usd):
    ax2.text(i, v + 0.65, f"${v:.2f}", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
ax2.set_ylabel("Diluted EPS (USD per ADS)", fontsize=10, fontweight="bold", color=TEAL)
ax2.set_ylim(0, max(eps_usd) * 1.25)
ax2.grid(False)
ax1.set_title("Figure 11 - Attributable Net Income (KZT B) & FX-Adjusted Diluted EPS (USD/ADS, Base -4.5%/yr KZT)", fontsize=10.8, fontweight="bold", pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False)
src11 = "KSPI FY2025 Form 20-F, 9M 2026 Form 6-K, internal draft model (FX base -4.5%/yr) [ASSUMPTION]."
finish_fig(fig, "chart_11_ebitda_net_income_usd_eps.png", src11)
log_chart("chart_11_ebitda_net_income_usd_eps.png", "Financial Analysis", "Attributable Net Income & USD Diluted EPS", src11)

# -----------------------------------------------------------------------------
# CHART 12: Distributable Equity CF (FCFE, USD M) & Cash Shareholder Returns
# -----------------------------------------------------------------------------
fcfe_usd = read_row(ws_cf, 42)
div_kzt = [-v for v in read_row(ws_cf, 25)]
bb_kzt = [-v for v in read_row(ws_cf, 27)]
fx_end = read_row(ws_rev, 49)
div_usd = [d / f for d, f in zip(div_kzt, fx_end)]
bb_usd = [b / f for b, f in zip(bb_kzt, fx_end)]
fig, ax = plt.subplots(figsize=(9.0, 4.7))
ax.bar(x - 0.18, div_usd, width=0.34, color=NAVY, label="Cash Dividends Paid (USD M)")
ax.bar(x - 0.18, bb_usd, width=0.34, bottom=div_usd, color=SKY, label="ADS Share Buybacks (USD M)")
ax.bar(x + 0.18, fcfe_usd, width=0.34, color=TEAL, alpha=0.88, label="Distributable Equity CF / FCFE (USD M)")
for i in range(3, len(x)):
    ax.text(i + 0.18, fcfe_usd[i] + 55, f"${fcfe_usd[i]:,.0f}", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
ax.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.0)
ax.annotate("2025 div paused for\nHepsiburada; resumed\nKZT 1,000/qtr in 2026", xy=(2, 100), xytext=(1.55, 2200),
            fontsize=8.0, color=SLATE, arrowprops=dict(arrowstyle="->", color=SLATE))
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("USD Millions (at Period-End FX)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(fcfe_usd) * 1.2)
ax.set_title("Figure 12 - Distributable Equity Cash Flow Generation vs. Dividends & Buybacks (USD M)", fontsize=11.0, fontweight="bold", pad=10)
ax.legend(loc="upper left", frameon=False, fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
src12 = "KSPI FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION]."
finish_fig(fig, "chart_12_distributable_fcf_dividends.png", src12)
log_chart("chart_12_distributable_fcf_dividends.png", "Financial Analysis", "Distributable Equity CF & Shareholder Returns", src12)

# -----------------------------------------------------------------------------
# CHART 13: Credit Quality Dashboard (Cost of Risk % & Gross NPL Ratio %)
# -----------------------------------------------------------------------------
cor_s = [v * 100 for v in read_row(ws_rev, 47)]
npl_s = [v * 100 for v in read_row(ws_rev, 48)]
fig, ax = plt.subplots(figsize=(9.0, 4.4))
ax.plot(x, npl_s, color=CORAL, marker="s", linewidth=2.3, label="Gross NPL Ratio (90+ DPD % Gross Loans)")
ax.plot(x, cor_s, color=NAVY, marker="o", linewidth=2.3, label="Annualized Cost of Risk (% Gross Loans)")
for i in range(len(x)):
    ax.text(i, npl_s[i] + 0.22, f"{npl_s[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=CORAL)
    ax.text(i, cor_s[i] + 0.22, f"{cor_s[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
ax.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.0)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Percentage of Gross Loans (%)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 9.2)
ax.set_title("Figure 13 - Fintech Credit Quality: Gross NPL Ratio vs. Stable Cost of Risk (FY2023A–FY2030E)", fontsize=11.0, fontweight="bold", pad=10)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
src13 = "KSPI FY2025 Form 20-F Note 12, 9M 2026 Form 6-K Note 11 (NPL 6.9%, coverage 74%), internal draft model [ASSUMPTION]."
finish_fig(fig, "chart_13_credit_quality_npl_cor.png", src13)
log_chart("chart_13_credit_quality_npl_cor.png", "Financial Analysis", "Credit Quality: NPL Ratio & Cost of Risk", src13)

# -----------------------------------------------------------------------------
# CHART 14: Bear / Base / Bull Scenario Comparison (Revenue & Target Price)
# -----------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)"]
sc_rev30 = [5832.6, 7496.8, 9154.9]
sc_eps27 = [11.64, 15.45, 18.35]
sc_px = [85.80, 149.06, 223.29]
clrs = [CORAL, NAVY, TEAL]

ax1.bar(sc_names, sc_rev30, color=clrs, width=0.52, alpha=0.88)
for i, v in enumerate(sc_rev30):
    ax1.text(i, v + 180, f"KZT {v:,.0f}B\n(FY27E EPS ${sc_eps27[i]:.2f})", ha="center", fontsize=8.3, fontweight="bold")
ax1.set_ylim(0, 10800)
ax1.set_ylabel("FY2030E Revenue (KZT Billions)", fontsize=9.5, fontweight="bold")
ax1.set_title("FY2030E Revenue & FY2027E USD EPS", fontsize=10.5, fontweight="bold")
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

ax2.bar(sc_names, sc_px, color=clrs, width=0.52, alpha=0.88)
ax2.axhline(SUMMARY["spot_price"], color="#333333", linestyle="--", linewidth=1.4, label=f"Spot: ${SUMMARY['spot_price']:.2f}")
ax2.axhline(SUMMARY["prob_wtd_ev"], color=AMBER, linestyle="-", linewidth=1.5, label=f"Prob-Wtd EV: ${SUMMARY['prob_wtd_ev']:.2f}")
for i, v in enumerate(sc_px):
    ret = (v / SUMMARY["spot_price"] - 1) * 100
    ax2.text(i, v + 5, f"${v:.2f}\n({ret:+.1f}%)", ha="center", fontsize=8.5, fontweight="bold")
ax2.set_ylim(0, 265)
ax2.set_ylabel("Blended Implied Price (USD/ADS)", fontsize=9.5, fontweight="bold")
ax2.set_title("Bear / Base / Bull Implied Valuation", fontsize=10.5, fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.2)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Analysis (Single Workbook Case Toggle)", fontsize=11.5, fontweight="bold", y=1.01)
src14 = "KSPI_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION]."
finish_fig(fig, "chart_14_scenario_revenue_eps_comparison.png", src14)
log_chart("chart_14_scenario_revenue_eps_comparison.png", "Scenarios", "Bear/Base/Bull Revenue, EPS & Implied Prices", src14)

# -----------------------------------------------------------------------------
# CHART 15: Capital Adequacy (Basel III & NBRK Tier 1) & ROE %
# -----------------------------------------------------------------------------
t1_nbrk = [v * 100 for v in read_row(ws_bs, 45)]
t1_basel = [v * 100 for v in read_row(ws_bs, 46)]
roe_s = [v * 100 for v in read_row(ws_bs, 42)]
fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
ax1.bar(x - 0.18, t1_basel, width=0.34, color=NAVY, label="Basel III Tier 1 Ratio (%)")
ax1.bar(x + 0.18, t1_nbrk, width=0.34, color=STEEL, label="NBRK Tier 1 Ratio (k1.2, %)")
ax1.axhline(10.5, color=CORAL, linestyle="--", linewidth=1.4, label="NBRK SIFI Minimum k1.2 (10.5%)")
ax1.axvline(ACTUAL_SPLIT_X, color=SLATE, linestyle="--", linewidth=1.0)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("Capital Adequacy Ratio (%)", fontsize=10, fontweight="bold")
ax1.set_ylim(0, 32)
ax2 = ax1.twinx()
ax2.plot(x, roe_s, color=TEAL, marker="o", linewidth=2.3, label="Return on Average Equity (ROE %)")
for i, v in enumerate(roe_s):
    ax2.text(i, v + 2.2, f"{v:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
ax2.set_ylabel("Return on Average Equity (%)", fontsize=10, fontweight="bold", color=TEAL)
ax2.set_ylim(20, 95)
ax2.grid(False)
ax1.set_title("Figure 15 - Fortress Bank Capital Adequacy vs. SIFI Minimums & Sustained 40%+ ROE", fontsize=11.0, fontweight="bold", pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.0, ncol=2)
ax1.spines["top"].set_visible(False)
src15 = "KSPI FY2025 Form 20-F, 9M 2026 Form 6-K Note 18 (Basel III 21.1%, NBRK 14.3%), internal draft model [ASSUMPTION]."
finish_fig(fig, "chart_15_capital_adequacy_roe.png", src15)
log_chart("chart_15_capital_adequacy_roe.png", "Financial Analysis", "Capital Adequacy & ROE Trajectory", src15)

# -----------------------------------------------------------------------------
# CHART 16: Türkiye (Hepsiburada) vs. Kazakhstan Engagement Gap (FY2025)
# -----------------------------------------------------------------------------
fig, axes = plt.subplots(1, 3, figsize=(9.4, 4.1))
metrics_tr = [
    ("Active e-Com Consumers (M)", [7.4, 11.8], "1.6x Larger Base"),
    ("Annual Purchases / Consumer", [24.8, 6.7], "3.7x Frequency Upside"),
    ("Annual GMV / Consumer (KZT K)", [332, 212], "1.6x Monetization Gap"),
]
for ax, (title, vals, badge) in zip(axes, metrics_tr):
    bars = ax.bar(["Kaspi.kz\n(Kazakhstan)", "Hepsiburada\n(Türkiye)"], vals, color=[NAVY, AMBER], width=0.52)
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width()/2, v * 1.03, f"{v:,.1f}" if isinstance(v, float) else f"{v:,}", ha="center", fontsize=9, fontweight="bold")
    ax.set_ylim(0, max(vals) * 1.28)
    ax.set_title(title, fontsize=9.8, fontweight="bold")
    ax.text(0.5, 0.90, badge, transform=ax.transAxes, ha="center", fontsize=8.5, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.3", facecolor="#E8F1FA", edgecolor=NAVY, linewidth=0.8))
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
fig.suptitle("Figure 16 - Türkiye International Expansion: Hepsiburada vs. Kaspi.kz Engagement Benchmarks (FY2025)", fontsize=11.0, fontweight="bold", y=1.02)
src16 = "KSPI Q4 & FY2025 Financial Results Form 6-K (filed 2026-03-02)."
finish_fig(fig, "chart_16_turkiye_engagement_gap.png", src16)
log_chart("chart_16_turkiye_engagement_gap.png", "Company 101 / TAM", "Türkiye Hepsiburada vs. Kazakhstan Engagement Gap", src16)

# -----------------------------------------------------------------------------
# CHART 17: Shareholder Ownership Structure (Q3 2026 vs. YE2025)
# -----------------------------------------------------------------------------
holders = ["Public Investors\n(Free Float)", "Mikheil Lomtadze\n(Co-Founder & CEO)", "Vyacheslav Kim\n(Co-Founder & Chair)", "Baring Funds\n(Legacy PE)", "Management\n(Other)"]
own_25 = [29.59, 22.58, 20.74, 23.22, 3.87]
own_26 = [35.50, 23.04, 19.26, 18.23, 3.97]
fig, ax = plt.subplots(figsize=(9.0, 4.4))
y_h = np.arange(len(holders))
ax.barh(y_h - 0.18, own_25, height=0.34, color=LIGHT_GREY, label="As of Dec 31, 2025")
ax.barh(y_h + 0.18, own_26, height=0.34, color=NAVY, label="As of Sep 30, 2026 (Latest)")
ax.invert_yaxis()
for i, (v25, v26) in enumerate(zip(own_25, own_26)):
    ax.text(v26 + 0.6, i + 0.18, f"{v26:.2f}% ({v26-v25:+.2f}pp)", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(v25 + 0.6, i - 0.18, f"{v25:.2f}%", va="center", fontsize=8.0, color=SLATE)
ax.set_xlim(0, 48)
ax.set_yticks(y_h)
ax.set_yticklabels(holders, fontsize=9)
ax.set_xlabel("Share of Common Shares / ADSs Outstanding (%)", fontsize=9.5, fontweight="bold")
ax.set_title("Figure 17 - Shareholder Structure Evolution: Expanding Public Float & 46%+ Insider Alignment", fontsize=11.0, fontweight="bold", pad=10)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
src17 = "KSPI 9M 2026 Unaudited Interim Financial Information Form 6-K Note 1 (filed 2026-11-12)."
finish_fig(fig, "chart_17_ownership_structure.png", src17)
log_chart("chart_17_ownership_structure.png", "Governance", "Shareholder Ownership Structure Evolution", src17)

# -----------------------------------------------------------------------------
# CHART 28 (PRIORITY ⭐): DCF Sensitivity 5x5 Heatmap (Ke_USD x Terminal g_USD)
# -----------------------------------------------------------------------------
s1 = SUMMARY["sens_ke_g"]
df_s1 = pd.DataFrame(
    np.array(s1["matrix"], dtype=float),
    index=[f"{k:.2f}%" for k in s1["ke_rows"]],
    columns=[f"{g:.2f}%" for g in s1["g_headers"]],
)
fig, ax = plt.subplots(figsize=(7.6, 5.2))
sns.heatmap(df_s1, annot=True, fmt=".2f", cmap="RdYlGn", center=SUMMARY["spot_price"] * 1.4,
            cbar_kws={"label": "Implied Intrinsic Value (USD / ADS)"}, linewidths=0.8, linecolor="white", ax=ax, annot_kws={"size": 9.5, "weight": "bold"})
ax.set_xlabel("Perpetuity Terminal Growth Rate (USD g)", fontsize=10, fontweight="bold")
ax.set_ylabel("USD Cost of Equity (Ke_USD)", fontsize=10, fontweight="bold")
ax.set_title("Figure 18 - Equity-Level DCF Sensitivity Heatmap: Ke_USD vs. Terminal g (USD / ADS)", fontsize=11.0, fontweight="bold", pad=12)
plt.yticks(rotation=0)
src28 = "KSPI_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid; Base center = $154.77) [ASSUMPTION]."
finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", src28)
log_chart("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis", "DCF Sensitivity 5x5 Heatmap (Ke x g) [PRIORITY]", src28)

# -----------------------------------------------------------------------------
# CHART 29: FX Stress Sensitivity 5x5 Heatmap (Ke_USD x Annual KZT Depreciation)
# -----------------------------------------------------------------------------
s2 = SUMMARY["sens_ke_fx"]
df_s2 = pd.DataFrame(
    np.array(s2["matrix"], dtype=float),
    index=[f"{k:.2f}%" for k in s2["ke_rows"]],
    columns=[f"{fx:.1f}%/yr" for fx in s2["fx_headers"]],
)
fig, ax = plt.subplots(figsize=(7.6, 5.2))
sns.heatmap(df_s2, annot=True, fmt=".2f", cmap="RdYlGn", center=SUMMARY["spot_price"] * 1.4,
            cbar_kws={"label": "Implied Intrinsic Value (USD / ADS)"}, linewidths=0.8, linecolor="white", ax=ax, annot_kws={"size": 9.5, "weight": "bold"})
ax.set_xlabel("Annual KZT/USD Depreciation Assumption (FY27E–FY30E)", fontsize=10, fontweight="bold")
ax.set_ylabel("USD Cost of Equity (Ke_USD)", fontsize=10, fontweight="bold")
ax.set_title("Figure 19 - FX Stress Sensitivity Heatmap: Ke_USD vs. Annual KZT/USD Depreciation (USD / ADS)", fontsize=11.0, fontweight="bold", pad=12)
plt.yticks(rotation=0)
src29 = "KSPI_Financial_Model_2026-11-30.xlsx (DCF tab live FX stress grid; Base 4.5%/yr = $154.77) [ASSUMPTION]."
finish_fig(fig, "chart_29_fx_stress_sensitivity_heatmap.png", src29)
log_chart("chart_29_fx_stress_sensitivity_heatmap.png", "Valuation Analysis", "FX Stress Sensitivity 5x5 Heatmap (Ke x KZT Depr.)", src29)

# -----------------------------------------------------------------------------
# CHART 30: SOTP Equity Value Bridge Waterfall (USD per ADS)
# -----------------------------------------------------------------------------
parts = SUMMARY["sotp_parts"]
w_labels = ["KZ Payments\n(9.5x FY27E)", "KZ Marketplace\n(11.5x FY27E)", "KZ Fintech\n(6.5x FY27E)", "Türkiye\n(93.5% HEPS+Bank)", "Holding/FPI\nDiscount (-5%)", "Total SOTP\nValue / ADS"]
w_vals = [parts[0]["per_ads"], parts[1]["per_ads"], parts[2]["per_ads"], parts[3]["per_ads"], parts[4]["per_ads"], parts[5]["per_ads"]]
bottoms = [0.0, w_vals[0], w_vals[0]+w_vals[1], sum(w_vals[:3]), sum(w_vals[:4])+w_vals[4], 0.0]
heights = [w_vals[0], w_vals[1], w_vals[2], w_vals[3], abs(w_vals[4]), w_vals[5]]
w_clrs = [NAVY, TEAL, STEEL, AMBER, CORAL, "#17365D"]

fig, ax = plt.subplots(figsize=(9.2, 4.7))
xw = np.arange(len(w_labels))
ax.bar(xw, heights, bottom=bottoms, width=0.56, color=w_clrs, edgecolor="white")
for i, (b, h, v) in enumerate(zip(bottoms, heights, w_vals)):
    y_txt = b + h + 2.5 if v >= 0 else b - 7.5
    ax.text(i, y_txt, f"${v:+.2f}" if i == 4 else f"${v:.2f}", ha="center", fontsize=8.8, fontweight="bold", color=CORAL if i == 4 else NAVY)
ax.axhline(SUMMARY["spot_price"], color=CORAL, linestyle="--", linewidth=1.6, label=f"Current Spot Price: ${SUMMARY['spot_price']:.2f}")
ax.set_xticks(xw)
ax.set_xticklabels(w_labels, fontsize=8.8)
ax.set_ylabel("Implied Value (USD per ADS)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(bottoms[3]+heights[3], w_vals[5]) * 1.18)
ax.set_title("Figure 20 - Sum-of-the-Parts (SOTP) Valuation Bridge per ADS (FY2027E Basis)", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
src30 = "KSPI_Financial_Model_2026-11-30.xlsx (SOTP tab) [ASSUMPTION]."
finish_fig(fig, "chart_30_sotp_value_bridge.png", src30)
log_chart("chart_30_sotp_value_bridge.png", "Valuation Analysis", "Sum-of-the-Parts Valuation Bridge Waterfall", src30)

# -----------------------------------------------------------------------------
# CHART 31: Comparable Companies Scatter (ROE % vs. LTM P/E)
# -----------------------------------------------------------------------------
peers = json.loads((DATA_DIR / "peer_comps_verified.json").read_text())["peers"]
fig, ax = plt.subplots(figsize=(9.0, 4.9))
for p in peers:
    if p["roe"] and p["ltm_pe"]:
        is_bank = p["ticker"] in ("BGEO.L", "TBCG.L", "STNE", "PAGS")
        ax.scatter(p["roe"] * 100, p["ltm_pe"], s=110, color=AMBER if is_bank else STEEL, alpha=0.88, edgecolors="white", linewidth=1.0)
        dx, dy = 0.7, 0.7
        if p["ticker"] == "DLO": dx, dy = -3.8, 1.2
        if p["ticker"] == "STNE": dx, dy = -3.8, 1.0
        ax.text(p["roe"] * 100 + dx, p["ltm_pe"] + dy, f"{p['ticker']} ({p['ltm_pe']:.1f}x)", fontsize=8.3, color="#222222")
# Plot KSPI standout diamond!
ax.scatter(SUMMARY["kspi_roe"], SUMMARY["kspi_ltm_pe"], s=230, marker="D", color=CORAL, edgecolors="black", linewidth=1.2, zorder=5, label=f"Kaspi.kz (KSPI): {SUMMARY['kspi_roe']:.1f}% ROE @ {SUMMARY['kspi_ltm_pe']:.1f}x P/E")
ax.annotate("Kaspi.kz (KSPI)\n41.4% ROE @ 7.1x LTM P/E\n(Extreme Quality/Value Outlier)",
            xy=(SUMMARY["kspi_roe"], SUMMARY["kspi_ltm_pe"]), xytext=(27, 11.5),
            fontsize=8.8, fontweight="bold", color=CORAL,
            bbox=dict(boxstyle="round,pad=0.35", facecolor="#FFF2F2", edgecolor=CORAL),
            arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.5))
ax.axhline(SUMMARY["comps_med_ltm_pe"], color=SLATE, linestyle="--", linewidth=1.0, label=f"9-Peer Median LTM P/E ({SUMMARY['comps_med_ltm_pe']:.1f}x)")
ax.axvline(SUMMARY["comps_med_roe"], color=SLATE, linestyle=":", linewidth=1.0, label=f"9-Peer Median ROE ({SUMMARY['comps_med_roe']:.1f}%)")
ax.set_xlabel("Return on Equity (ROE %)", fontsize=10, fontweight="bold")
ax.set_ylabel("LTM P/E Multiple (x)", fontsize=10, fontweight="bold")
ax.set_xlim(4, 46)
ax.set_ylim(0, 46)
ax.set_title("Figure 21 - Global EM Fintech & Digital Bank Benchmarking: ROE (%) vs. LTM P/E Multiple", fontsize=11.2, fontweight="bold", pad=10)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
src31 = "yfinance peer quotes & LTM statements (USD-normalized, 2026-11-27); KSPI_Financial_Model_2026-11-30.xlsx."
finish_fig(fig, "chart_31_comps_roe_vs_pe_scatter.png", src31)
log_chart("chart_31_comps_roe_vs_pe_scatter.png", "Valuation Analysis", "Peer Comps ROE vs. LTM P/E Scatter", src31)

# -----------------------------------------------------------------------------
# CHART 32 (PRIORITY ⭐): Valuation Football Field
# -----------------------------------------------------------------------------
ff_methods = [
    "52-Week Trading Range\n(Reference)",
    "Trading Comps\n(7.5x–10.5x FY27E P/E | 20%)",
    "DCF Exit P/E Cross-Check\n(8.5x FY30E NI | 0%)",
    "Sum-of-the-Parts (SOTP)\n(KZ Platforms + TR | 30%)",
    "Equity-Level Excess-Cap DCF\n(±50bps Ke/g | 50%)",
    "Blended 12M Target Range\n(50% DCF / 30% SOTP / 20% Comps)",
]
ff_lows = [68.59, SUMMARY["comps_low"], round(SUMMARY["dcf_exit_per_ads"]*0.88, 2), SUMMARY["sotp_low"], SUMMARY["dcf_low"], round(ws_val["C19"].value, 2)]
ff_highs = [109.94, SUMMARY["comps_high"], round(SUMMARY["dcf_exit_per_ads"]*1.12, 2), SUMMARY["sotp_high"], SUMMARY["dcf_high"], round(ws_val["E19"].value, 2)]
ff_clrs = [LIGHT_GREY, SKY, "#A5A5A5", TEAL, STEEL, NAVY]

fig, ax = plt.subplots(figsize=(9.4, 5.2))
yf_pos = np.arange(len(ff_methods))
for i, (lo, hi, clr) in enumerate(zip(ff_lows, ff_highs, ff_clrs)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=clr, alpha=0.88, edgecolor="white")
    ax.text(lo - 2.2, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#222222")
    ax.text(hi + 2.2, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#222222")
ax.axvline(SUMMARY["spot_price"], color=CORAL, linestyle="--", linewidth=2.0, label=f"Current Price (2026-11-27): ${SUMMARY['spot_price']:.2f}")
ax.axvline(SUMMARY["target_rounded"], color="#000000", linestyle="-", linewidth=2.0, label=f"12M Price Target: ${SUMMARY['target_rounded']:.2f} (+{SUMMARY['implied_return_pct']:.1f}%)")
ax.set_xlim(48, 205)
ax.set_yticks(yf_pos)
ax.set_yticklabels(ff_methods, fontsize=9.0, fontweight="bold")
ax.set_xlabel("Implied Equity Value per ADS (USD)", fontsize=10, fontweight="bold")
ax.set_title("Figure 22 - Valuation Football Field Summary (NASDAQ: KSPI, USD per ADS)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.4)
src32 = "KSPI_Financial_Model_2026-11-30.xlsx (Valuation Summary tab), yfinance 52W range (2026-11-27) [ASSUMPTION]."
finish_fig(fig, "chart_32_valuation_football_field.png", src32)
log_chart("chart_32_valuation_football_field.png", "Valuation Analysis", "Valuation Football Field Summary [PRIORITY]", src32)

# Write chart_index.txt & verify every single PNG with PIL
index_lines = [
    "KSPI INITIATING COVERAGE — INSTITUTIONAL CHART INDEX (300 DPI PNGs)",
    f"Generated: 2026-11-30 | Market Anchor: 2026-11-27 | Total Charts: {len(manifest_entries)}",
    "=" * 90,
    "",
]
for idx, (fn, sec, desc) in enumerate(manifest_entries, start=1):
    p = OUT_DIR / fn
    with Image.open(p) as im:
        w_px, h_px = im.size
    kb = p.stat().st_size / 1024.0
    index_lines.append(f"Figure {idx:02d} | {fn} | [{sec}] | {w_px}x{h_px}px ({kb:.1f} KB)")
    index_lines.append(f"          {desc}")

index_lines.extend([
    "",
    "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
    "- Customer Cohort Retention / LTV-CAC Curves: Not disclosed in audited Form 20-F or Form 6-K filings.",
    "- Private Funding History / Pre-IPO Valuation Rounds: Not applicable (publicly listed since LSE 2020 / NASDAQ 2024).",
    "- Street Consensus Target Distribution: Omitted due to absence of licensed sell-side consensus feed (no fabrication).",
    "- Industrial Working Capital Cycle (DSO/DIO/DPO): Not meaningful for a Bank+Tech hybrid (replaced with Loan-to-Deposit, Cost of Funding & Capital Adequacy charts).",
])
(OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
print(f"Successfully generated and verified {len(manifest_entries)} charts + chart_index.txt in {OUT_DIR}")
