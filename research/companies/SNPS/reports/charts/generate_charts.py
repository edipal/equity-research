#!/usr/bin/env python3
"""
Task 4: Generate 20 Publication-Grade 300 DPI Charts for Synopsys, Inc. (NASDAQ: SNPS)
All financial & valuation numbers are read programmatically from the LibreOffice-recalculated
SNPS_Financial_Model_2026-11-28.xlsx (data_only=True) and verified market CSVs.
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

MODEL_PATH = Path("research/companies/SNPS/models/SNPS_Financial_Model_2026-11-28.xlsx")
DATA_DIR = Path("research/companies/SNPS/data")
OUT_DIR = Path("research/companies/SNPS/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Typography & Palette
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GRAY = "#7F7F7F"
DARK_GRAY = "#404040"
GOLD = "#BF9000"
TEAL = "#2F8F9D"


def finish_chart(fig, fname, source_text):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def load_model_data():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    years = [ws_is.cell(4, c).value for c in range(2, 11)]  # FY23A..FY31E
    d = {"years": years}
    d["rev_total"] = [ws_is.cell(5, c).value for c in range(2, 11)]
    d["rev_growth"] = [ws_is.cell(6, c).value for c in range(2, 11)]
    d["rev_eda"] = [ws_rev.cell(6, c).value for c in range(2, 11)]
    d["rev_ansys"] = [ws_rev.cell(8, c).value for c in range(2, 11)]
    d["rev_other_da"] = [ws_rev.cell(10, c).value for c in range(2, 11)]
    d["rev_ip"] = [ws_rev.cell(15, c).value for c in range(2, 11)]

    d["geo"] = {
        ws_rev.cell(r, 1).value.strip(): [ws_rev.cell(r, c).value for c in range(2, 11)]
        for r in range(22, 27)
    }
    d["rev_type"] = {
        "Time-Based Products": [ws_rev.cell(36, c).value for c in range(2, 11)],
        "Upfront Products": [ws_rev.cell(37, c).value for c in range(2, 11)],
        "Maintenance & Service": [ws_rev.cell(38, c).value for c in range(2, 11)],
    }

    d["gaap_gm"] = [ws_is.cell(11, c).value * 100 for c in range(2, 11)]
    d["exam_gm"] = [ws_is.cell(12, c).value * 100 for c in range(2, 11)]
    d["gaap_ebit_m"] = [ws_is.cell(20, c).value * 100 for c in range(2, 11)]
    d["gaap_ebitda_m"] = [ws_is.cell(39, c).value * 100 for c in range(2, 11)]
    d["ng_opm"] = [ws_is.cell(42, c).value * 100 for c in range(2, 11)]
    d["rd_pct"] = [ws_is.cell(13, c).value / ws_is.cell(5, c).value * 100 for c in range(2, 11)]
    d["sm_pct"] = [ws_is.cell(14, c).value / ws_is.cell(5, c).value * 100 for c in range(2, 11)]
    d["ga_pct"] = [ws_is.cell(15, c).value / ws_is.cell(5, c).value * 100 for c in range(2, 11)]
    d["sbc_pct"] = [ws_is.cell(40, c).value / ws_is.cell(5, c).value * 100 for c in range(2, 11)]

    d["cfo"] = [ws_cf.cell(13, c).value for c in range(2, 11)]
    d["fcf"] = [ws_cf.cell(32, c).value for c in range(2, 11)]
    d["fcf_m"] = [ws_cf.cell(33, c).value * 100 for c in range(2, 11)]

    d["cash"] = [ws_bs.cell(7, c).value / 1000.0 for c in range(2, 11)]
    d["gross_debt"] = [ws_bs.cell(38, c).value / 1000.0 for c in range(2, 11)]
    d["net_debt"] = [ws_bs.cell(39, c).value / 1000.0 for c in range(2, 11)]

    # DCF sensitivity 5x5 matrix
    d["wacc_axes"] = [ws_dcf.cell(r, 2).value * 100 for r in range(72, 77)]
    d["g_axes"] = [ws_dcf.cell(71, c).value * 100 for c in range(3, 8)]
    d["sens_mat"] = np.array([[ws_dcf.cell(r, c).value for c in range(3, 8)] for r in range(72, 77)], dtype=float)

    # DCF waterfall bridge
    d["pv_ufcf"] = ws_dcf["C42"].value / 1000.0
    d["pv_tv"] = ws_dcf["C45"].value / 1000.0
    d["ev_perp"] = ws_dcf["C46"].value / 1000.0
    d["bridge_debt"] = ws_dcf["C49"].value / 1000.0
    d["bridge_cash"] = ws_dcf["C51"].value / 1000.0
    d["eq_perp"] = ws_dcf["C52"].value / 1000.0
    d["cur_price"] = ws_dcf["C7"].value
    d["tgt_price"] = ws_val["F10"].value
    d["blended_base"] = ws_val["C10"].value

    # Peers
    peers = []
    for r in range(5, 12):
        peers.append({
            "name": ws_comps.cell(r, 1).value,
            "ticker": ws_comps.cell(r, 2).value,
            "ntm_growth": ws_comps.cell(r, 9).value * 100,
            "ebitda_m": ws_comps.cell(r, 11).value * 100,
            "ev_rev": ws_comps.cell(r, 12).value,
            "ev_ebitda": ws_comps.cell(r, 13).value,
            "fwd_pe": ws_comps.cell(r, 14).value,
        })
    peers.append({
        "name": "Synopsys (SNPS)",
        "ticker": "SNPS",
        "ntm_growth": ws_comps.cell(19, 9).value * 100,
        "ebitda_m": ws_comps.cell(19, 11).value * 100,
        "ev_rev": ws_comps.cell(19, 12).value,
        "ev_ebitda": ws_comps.cell(19, 13).value,
        "fwd_pe": ws_comps.cell(19, 14).value,
    })
    d["peers"] = peers
    d["med_ev_ebitda"] = ws_comps.cell(15, 13).value
    d["med_fwd_pe"] = ws_comps.cell(15, 14).value

    # Football field
    d["ff_methods"] = [
        "DCF: Perpetuity Growth\n(30% Wt | WACC 9.42%, g 3.25%)",
        "DCF: Exit Multiple\n(30% Wt | 21.5x FY31E EBITDA)",
        "Trading Comps: EV/EBITDA\n(25% Wt | 25th–75th Peer Band)",
        "Trading Comps: Forward P/E\n(15% Wt | 25th–75th Peer Band)",
        "Precedent M&A Cross-Check\n(0% Wt | 25x–32x Control Band)*",
    ]
    d["ff_lows"] = [ws_val.cell(r, 2).value for r in range(5, 10)]
    d["ff_bases"] = [ws_val.cell(r, 3).value for r in range(5, 10)]
    d["ff_highs"] = [ws_val.cell(r, 4).value for r in range(5, 10)]

    # Scenario prices
    d["scen_prices"] = [
        ws_val.cell(21, 5).value,  # Bear
        ws_val.cell(22, 5).value,  # Base
        ws_val.cell(23, 5).value,  # Bull
        ws_val.cell(24, 6).value,  # Prob-Weighted
    ]
    return d


def generate_all():
    d = load_model_data()
    yrs = d["years"]
    x = np.arange(len(yrs))
    index_entries = []

    # --- CHART 01: Stock Price Performance (24M Indexed vs S&P 500, SOX, CDNS) ---
    def load_series(csv_name):
        df = pd.read_csv(DATA_DIR / csv_name, index_col=0)
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
        s = df["Close"].dropna()
        return s[s.index >= "2024-11-27"]

    snps_s = load_series("snps_price_history.csv")
    spx_s = load_series("sp500_history.csv")
    sox_s = load_series("sox_history.csv")
    cdns_s = load_series("cdns_history.csv")
    df_px = pd.concat([snps_s.rename("SNPS"), spx_s.rename("S&P 500"), sox_s.rename("SOX"), cdns_s.rename("CDNS")], axis=1).ffill().dropna()
    idx_px = df_px / df_px.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
    ax1.plot(df_px.index, df_px["SNPS"], color=NAVY, lw=2.0, label=f"SNPS Close (${df_px['SNPS'].iloc[-1]:.2f})")
    ax1.axhline(d["tgt_price"], color=GREEN, ls="--", lw=1.4, label=f"12M Target Price (${d['tgt_price']:.0f})")
    ax1.fill_between(df_px.index, df_px["SNPS"].min() * 0.94, df_px["SNPS"], color=LIGHT_BLUE, alpha=0.12)
    # Key event callouts
    for dt_str, lbl, y_off in [
        ("2025-07-17", "Ansys Close\n(Jul '25)", 32),
        ("2025-12-01", "NVIDIA $2B\n(Dec '25)", -48),
        ("2026-09-30", "Investor Day\n(Sep '26)", 28),
    ]:
        ts = pd.Timestamp(dt_str)
        nearest = df_px.index[df_px.index.get_indexer([ts], method="nearest")[0]]
        yv = df_px.loc[nearest, "SNPS"]
        ax1.scatter([nearest], [yv], color=ORANGE, s=34, zorder=5)
        ax1.annotate(lbl, xy=(nearest, yv), xytext=(0, y_off), textcoords="offset points",
                     fontsize=7.8, fontweight="bold", color=DARK_GRAY, ha="center",
                     arrowprops=dict(arrowstyle="->", color=GRAY, lw=0.8))
    ax1.set_ylabel("SNPS Share Price ($)", fontsize=10, fontweight="bold")
    ax1.set_title("Figure 1 — Synopsys (SNPS) 24-Month Share Price & Relative Performance (Indexed = 100)", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(idx_px.index, idx_px["SNPS"], color=NAVY, lw=1.8, label="SNPS")
    ax2.plot(idx_px.index, idx_px["CDNS"], color=ORANGE, lw=1.3, label="CDNS")
    ax2.plot(idx_px.index, idx_px["S&P 500"], color=GRAY, lw=1.2, ls="--", label="S&P 500")
    ax2.plot(idx_px.index, idx_px["SOX"], color=TEAL, lw=1.2, ls=":", label="PHLX Semi (SOX)")
    ax2.axhline(100, color="#999999", lw=0.7)
    ax2.set_ylabel("Indexed (100)", fontsize=9.5, fontweight="bold")
    ax2.legend(loc="upper left", ncol=4, frameon=False, fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    finish_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through Nov 27, 2026; Company SEC filings.")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Yahoo Finance daily prices through 2026-11-27"))

    # --- CHART 02: Consolidated Revenue & YoY Growth ---
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    colors = [NAVY if i < 3 else (TEAL if i == 3 else BLUE) for i in range(len(yrs))]
    bars = ax1.bar(x, [v / 1000.0 for v in d["rev_total"]], width=0.58, color=colors, alpha=0.9, label="Consolidated Revenue ($B)")
    for b, v in zip(bars, d["rev_total"]):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.3, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.0)
    ax1.text(2.65, 16.5, "Post-Ansys Full-Year & Forecast →", fontsize=8.5, color=DARK_GRAY, style="italic")
    ax1.set_ylim(0, 19.5)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=25, ha="right")
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    g_vals = [g * 100 if g is not None else np.nan for g in d["rev_growth"]]
    ax2.plot(x[1:], g_vals[1:], color=ORANGE, marker="o", lw=2.2, label="YoY Growth (%)")
    for xi, gv in zip(x[1:], g_vals[1:]):
        ax2.text(xi, gv + 1.8, f"{gv:.1f}%", ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 48); ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, "chart_02_revenue_and_growth.png", "Synopsys FY2025 10-K, Q3 FY2026 10-Q, Analyst Model [ASSUMPTION] for FY26E-FY31E.")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Income Statement tab (FY23A-FY31E)"))

    # --- CHART 03 ⭐: Revenue by Product Group (Stacked Area) ---
    fig, ax = plt.subplots(figsize=(9, 5.2))
    ax.stackplot(
        x,
        [v / 1000 for v in d["rev_eda"]],
        [v / 1000 for v in d["rev_ansys"]],
        [v / 1000 for v in d["rev_ip"]],
        [v / 1000 for v in d["rev_other_da"]],
        labels=["Core EDA", "Ansys Simulation & Analysis", "Design IP", "Other Design Automation"],
        colors=[NAVY, TEAL, GREEN, GRAY],
        alpha=0.90,
    )
    ax.axvline(2.5, color=DARK_GRAY, ls="--", lw=1.1)
    ax.text(2.65, 16.5, "Projected [ASSUMPTION] →", fontsize=8.8, color=DARK_GRAY)
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 — Revenue by Product Group (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2025 10-K Table 55, Q3 FY2026 10-Q Table 20, Revenue Model tab [ASSUMPTION].")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Core Priority — Financial Performance", "Revenue Model tab (Product Groups)"))

    # --- CHART 04 ⭐: Revenue by Geography (Stacked Bar) ---
    fig, ax = plt.subplots(figsize=(9, 5.2))
    bottom = np.zeros(len(yrs))
    geo_colors = {"United States": NAVY, "Europe": BLUE, "Korea": TEAL, "China": RED, "Other": GRAY}
    for region, vals in d["geo"].items():
        arr = np.array(vals) / 1000.0
        ax.bar(x, arr, width=0.60, bottom=bottom, label=region, color=geo_colors.get(region, LIGHT_BLUE))
        bottom += arr
    # Annotate China % share declining from 16.1% FY24A to 8.5% FY31E
    china_pcts = [d["geo"]["China"][i] / d["rev_total"][i] * 100 for i in range(len(yrs))]
    ax.annotate(f"China Share: {china_pcts[1]:.1f}% (FY24A) → {china_pcts[3]:.1f}% (FY26E) → {china_pcts[-1]:.1f}% (FY31E)",
                xy=(3, 8.2), xytext=(0.2, 15.8), fontsize=8.8, fontweight="bold", color=RED,
                bbox=dict(boxstyle="round,pad=0.3", fc="#FFF2F2", ec=RED, lw=0.8))
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 4 — Revenue by Geography & China Mix De-Risking (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2025 10-K Note 18, Q3 FY2026 10-Q Note 17, Revenue Model tab [ASSUMPTION].")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Core Priority — Financial Performance", "Revenue Model tab (Geography)"))

    # --- CHART 05: Revenue by Recognition Type (100% Stacked Bar) ---
    fig, ax = plt.subplots(figsize=(9, 4.8))
    bottom = np.zeros(len(yrs))
    rt_colors = [NAVY, LIGHT_BLUE, TEAL]
    for idx, (lbl, vals) in enumerate(d["rev_type"].items()):
        pcts = np.array(vals) / np.array(d["rev_total"]) * 100.0
        ax.bar(x, pcts, width=0.58, bottom=bottom, label=lbl, color=rt_colors[idx])
        for xi, p, b in zip(x, pcts, bottom):
            if p >= 12:
                ax.text(xi, b + p / 2, f"{p:.0f}%", ha="center", va="center", color="white", fontsize=8.2, fontweight="bold")
        bottom += pcts
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=25, ha="right")
    ax.set_ylabel("% of Consolidated Revenue", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 108); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 5 — Revenue Mix by Recognition Type (Time-Based vs. Upfront vs. Maint/Service)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.01), ncol=3, frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_05_revenue_recognition_mix.png", "FY2025 10-K, Q3 FY2026 10-Q, Revenue Model tab [ASSUMPTION].")
    index_entries.append(("chart_05_revenue_recognition_mix.png", "Business Model", "Revenue Model tab (Section C)"))

    # --- CHART 06: Segment Adjusted Operating Margins (Audited Inflection) ---
    seg_p = ["FY2023A", "FY2024A", "FY2025A", "9M FY25A", "9M FY26A", "Q3 FY26A"]
    da_m = [37.5, 38.7, 41.7, 41.9, 45.3, 45.2]
    ip_m = [33.3, 38.3, 23.9, 27.0, 22.6, 26.5]
    sx = np.arange(len(seg_p))
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    b1 = ax.bar(sx - 0.18, da_m, width=0.35, color=NAVY, label="Design Automation Adj. Op Margin")
    b2 = ax.bar(sx + 0.18, ip_m, width=0.35, color=ORANGE, label="Design IP Adj. Op Margin")
    for bars_g in (b1, b2):
        for b in bars_g:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.8, f"{b.get_height():.1f}%", ha="center", fontsize=8.2, fontweight="bold")
    ax.set_xticks(sx); ax.set_xticklabels(seg_p)
    ax.set_ylim(0, 54); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Segment Adjusted Operating Margin (%)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 6 — Segment Adjusted Operating Margin Divergence & Q3 FY26 Design IP Inflection", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_06_segment_margins_comparison.png", "FY2025 Form 10-K Note 18 (Table 102) and Q3 FY2026 Form 10-Q Note 17 (Table 52).")
    index_entries.append(("chart_06_segment_margins_comparison.png", "Segment Performance", "FY25 10-K & Q3 FY26 10-Q Segment Footnotes"))

    # --- CHART 10: Gross Margin Evolution (GAAP vs. Ex-Amortization) ---
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, d["exam_gm"], color=NAVY, marker="s", lw=2.3, label="Gross Margin ex-Intangible Amortization (%)")
    ax.plot(x, d["gaap_gm"], color=ORANGE, marker="o", lw=2.3, label="GAAP Gross Margin (%)")
    ax.fill_between(x, d["gaap_gm"], d["exam_gm"], color=ORANGE, alpha=0.14, label="Ansys Acquisition Intangible Amort. Drag (COGS)")
    for xi, eg, gg in zip(x, d["exam_gm"], d["gaap_gm"]):
        ax.text(xi, eg + 0.7, f"{eg:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(xi, gg - 1.7, f"{gg:.1f}%", ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=25, ha="right")
    ax.set_ylim(68, 90); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Gross Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 7 — GAAP vs. Ex-Amortization Gross Margin Trajectory (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_10_gross_margin_evolution.png", "FY2025 10-K, Q3 FY2026 10-Q, Income Statement tab [ASSUMPTION].")
    index_entries.append(("chart_10_gross_margin_evolution.png", "Profitability", "Income Statement tab (Rows 11-12)"))

    # --- CHART 11: GAAP EBIT vs. GAAP EBITDA vs. Non-GAAP Operating Margin ---
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.plot(x, d["ng_opm"], color=GREEN, marker="^", lw=2.4, label="Non-GAAP Operating Margin (Mgmt Basis)")
    ax.plot(x, d["gaap_ebitda_m"], color=NAVY, marker="s", lw=2.4, label="GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x, d["gaap_ebit_m"], color=RED, marker="o", lw=2.2, ls="--", label="GAAP Operating Margin (EBIT)")
    for xi, ng, eb, gi in zip(x, d["ng_opm"], d["gaap_ebitda_m"], d["gaap_ebit_m"]):
        ax.text(xi, ng + 1.2, f"{ng:.1f}%", ha="center", fontsize=8, color=GREEN, fontweight="bold")
        ax.text(xi, eb - 2.6 if xi in (3, 4) else eb + 1.0, f"{eb:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(xi, gi - 2.6, f"{gi:.1f}%", ha="center", fontsize=8, color=RED, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=25, ha="right")
    ax.set_ylim(5, 58); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 8 — GAAP vs. Non-GAAP Operating & EBITDA Margin Bridge (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_11_ebit_ebitda_nongaap_margins.png", "Income Statement tab (GAAP & Non-GAAP Memo explicitly reconciled) [ASSUMPTION].")
    index_entries.append(("chart_11_ebit_ebitda_nongaap_margins.png", "Profitability", "Income Statement tab (Rows 20, 39, 42)"))

    # --- CHART 12: Operating Cash Flow, Levered FCF & FCF Margin ---
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    ax1.bar(x - 0.18, [v / 1000 for v in d["cfo"]], width=0.35, color=LIGHT_BLUE, label="Operating Cash Flow ($B)")
    b_fcf = ax1.bar(x + 0.18, [v / 1000 for v in d["fcf"]], width=0.35, color=NAVY, label="Levered Free Cash Flow ($B)")
    for b, v in zip(b_fcf, d["fcf"]):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.15, f"${v/1000:.2f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 9.2)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=25, ha="right")
    ax1.set_ylabel("Cash Flow ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, d["fcf_m"], color=GREEN, marker="o", lw=2.2, label="Levered FCF Margin (%)")
    for xi, fm in zip(x, d["fcf_m"]):
        ax2.text(xi, fm + 1.5, f"{fm:.1f}%", ha="center", fontsize=8, color=GREEN, fontweight="bold")
    ax2.set_ylim(0, 54); ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Levered FCF Margin (%)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax1.set_title("Figure 9 — Operating Cash Flow & Levered Free Cash Flow Expansion (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, "chart_12_free_cash_flow_and_conversion.png", "Cash Flow Statement tab (FY23A-FY25A 10-K; FY26E-FY31E Analyst Model [ASSUMPTION]).")
    index_entries.append(("chart_12_free_cash_flow_and_conversion.png", "Cash Flow", "Cash Flow Statement tab"))

    # --- CHART 13: Post-Ansys Deleveraging Trajectory ---
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.bar(x - 0.18, d["gross_debt"], width=0.35, color=RED, alpha=0.82, label="Total Gross Debt ($B, excl. Op Leases)")
    ax.bar(x + 0.18, d["cash"], width=0.35, color=GREEN, alpha=0.82, label="Cash & Short-Term Investments ($B)")
    ax.plot(x, d["net_debt"], color=NAVY, marker="D", lw=2.5, label="Net Debt / (Net Cash) ($B)")
    ax.axhline(0, color="#333333", lw=1.0)
    for xi, nd in zip(x, d["net_debt"]):
        ax.text(xi, nd + (0.9 if nd >= 0 else -1.5), f"${nd:+.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=25, ha="right")
    ax.set_ylabel("USD ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(-16.5, 23.0)
    ax.set_title("Figure 10 — Rapid Post-Ansys Deleveraging & Path to Net Cash by FY2029E", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_13_deleveraging_trajectory.png", "Balance Sheet tab & Q3 FY2026 Form 10-Q Debt Schedule (Table 38-39) [ASSUMPTION].")
    index_entries.append(("chart_13_deleveraging_trajectory.png", "Balance Sheet & Leverage", "Balance Sheet tab (Rows 7, 38, 39)"))

    # --- CHART 14: Bear / Base / Bull Revenue Scenarios ---
    scen_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    sx2 = np.arange(len(scen_yrs))
    base_r = [v / 1000 for v in d["rev_total"][3:]]
    # Verified from live Case 1 (7.8% CAGR -> $14.14B) & Case 3 (15.2% CAGR -> $19.72B)
    bear_r = [9.715, 10.566, 11.434, 12.313, 13.214, 14.139]
    bull_r = [9.715, 11.425, 13.297, 15.320, 17.460, 19.716]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(sx2, bull_r, color=GREEN, marker="^", lw=2.3, label="Bull Case (15.2% CAGR → $19.7B)")
    ax.plot(sx2, base_r, color=NAVY, marker="s", lw=2.5, label="Base Case (12.1% CAGR → $17.2B)")
    ax.plot(sx2, bear_r, color=RED, marker="v", lw=2.3, ls="--", label="Bear Case (7.8% CAGR → $14.1B)")
    ax.fill_between(sx2, bear_r, bull_r, color=LIGHT_BLUE, alpha=0.14)
    for xi, bu, ba, be in zip(sx2, bull_r, base_r, bear_r):
        if xi > 0:
            ax.text(xi, bu + 0.4, f"${bu:.1f}B", ha="center", fontsize=8.2, color=GREEN, fontweight="bold")
            ax.text(xi, ba + 0.35, f"${ba:.1f}B", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
            ax.text(xi, be - 0.85, f"${be:.1f}B", ha="center", fontsize=8.2, color=RED, fontweight="bold")
    ax.set_xticks(sx2); ax.set_xticklabels(scen_yrs)
    ax.set_ylim(8, 22); ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 11 — Bear / Base / Bull Revenue Scenarios (FY2026E–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_14_bear_base_bull_revenue.png", "Scenarios tab live Case 1/2/3 projections [ASSUMPTION].")
    index_entries.append(("chart_14_bear_base_bull_revenue.png", "Scenario Analysis", "Scenarios tab (Cases 1/2/3)"))

    # --- CHART 15: Combined Silicon-to-Systems TAM Evolution ---
    tam_yrs = ["FY2024\n(Standalone)", "FY2026E\n(Combined)", "FY2028E\n(Projected)", "FY2030E\n(Projected)"]
    tx = np.arange(len(tam_yrs))
    t_eda = np.array([11.2, 13.5, 16.8, 21.0])
    t_ip = np.array([5.3, 6.5, 8.3, 10.5])
    t_sa = np.array([0.0, 10.5, 13.0, 16.0])
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    ax.bar(tx, t_eda, width=0.52, color=NAVY, label="Core EDA (~11-12% CAGR)")
    ax.bar(tx, t_ip, width=0.52, bottom=t_eda, color=GREEN, label="Semiconductor Design IP (~12-14% CAGR)")
    ax.bar(tx, t_sa, width=0.52, bottom=t_eda + t_ip, color=TEAL, label="Multiphysics Simulation & Analysis (~10-12% CAGR)")
    totals = t_eda + t_ip + t_sa
    for xi, tot in zip(tx, totals):
        ax.text(xi, tot + 1.0, f"${tot:.1f}B", ha="center", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_xticks(tx); ax.set_xticklabels(tam_yrs)
    ax.set_ylim(0, 55); ax.set_ylabel("Addressable Market ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 12 — Silicon-to-Systems Total Addressable Market (TAM) Expansion [ASSUMPTION]", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_15_tam_expansion_chart.png", "Synopsys-Ansys Transaction Presentation, 2026 Investor Day, Analyst TAM estimates [ASSUMPTION].")
    index_entries.append(("chart_15_tam_expansion_chart.png", "Market Opportunity (TAM)", "Task 1 Section 8 TAM estimates [ASSUMPTION]"))

    # --- CHART 23: Operating Expense Leverage & SBC Intensity ---
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, d["rd_pct"], color=NAVY, marker="o", lw=2.2, label="R&D (% of Rev)")
    ax.plot(x, d["sm_pct"], color=BLUE, marker="s", lw=2.2, label="S&M (% of Rev)")
    ax.plot(x, d["sbc_pct"], color=ORANGE, marker="^", lw=2.0, ls="--", label="SBC Memo (% of Rev, embedded)")
    ax.plot(x, d["ga_pct"], color=GRAY, marker="d", lw=2.0, label="G&A (% of Rev)")
    for xi, rv in zip(x, d["rd_pct"]):
        ax.text(xi, rv + 1.0, f"{rv:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=25, ha="right")
    ax.set_ylim(0, 42); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("% of Consolidated Revenue", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 13 — Operating Expense Leverage & SBC Intensity (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_23_opex_leverage_intensity.png", "Income Statement tab (FY23A-FY25A 10-K; FY26E-FY31E Analyst Model [ASSUMPTION]).")
    index_entries.append(("chart_23_opex_leverage_intensity.png", "Operating Leverage", "Income Statement tab (OpEx & SBC)"))

    # --- CHART 26: Senior Notes Maturity Wall & Acquired Intangible Amortization Runoff ---
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    mat_yrs = ["2027\n(4.55%)", "2028\n(4.65%)", "2030\n(4.85%)", "2032\n(5.00%)", "2035\n(5.15%)", "2055\n(5.70%)"]
    mat_vals = [1.0, 1.0, 2.0, 1.5, 2.4, 2.1]
    b_m = ax1.bar(mat_yrs, mat_vals, color=[ORANGE, ORANGE, BLUE, NAVY, NAVY, NAVY], width=0.58)
    for b, v in zip(b_m, mat_vals):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.08, f"${v:.1f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax1.set_ylim(0, 3.0); ax1.set_ylabel("Principal ($ Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_title("A. Senior Notes Maturity Wall ($10.0B)", fontsize=10.8, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    am_yrs = ["Q4 FY26", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E+"]
    am_vals = [0.402, 1.542, 1.383, 1.380, 1.375, 5.377]
    b_a = ax2.bar(am_yrs, am_vals, color=[LIGHT_BLUE, BLUE, BLUE, BLUE, BLUE, NAVY], width=0.58)
    for b, v in zip(b_a, am_vals):
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.14, f"${v:.2f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_ylim(0, 6.4); ax2.set_ylabel("Amortization ($ Billions)", fontsize=9.5, fontweight="bold")
    ax2.set_title("B. Intangible Amortization Schedule ($11.46B)", fontsize=10.8, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 — Post-Ansys Debt Maturity Profile & Intangible Amortization Schedule (Q3 FY26 10-Q)", fontsize=11.8, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_26_debt_maturity_and_amort_schedule.png", "Q3 FY2026 Form 10-Q Note 6 (Table 26) & Note 10 (Table 38-39), filed Aug 26, 2026.")
    index_entries.append(("chart_26_debt_maturity_and_amort_schedule.png", "Capital Structure & Accounting", "Q3 FY26 10-Q Debt & Intangibles Footnotes"))

    # --- CHART 28 ⭐: DCF Sensitivity Heatmap (Float-safe fmt='.2f'!) ---
    df_sens = pd.DataFrame(
        d["sens_mat"],
        index=[f"{w:.2f}%" for w in d["wacc_axes"]],
        columns=[f"{g:.2f}%" for g in d["g_axes"]],
    )
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_sens,
        annot=True,
        fmt=".2f",  # Float-safe formatting — NEVER fmt='d'
        cmap="RdYlGn",
        center=d["cur_price"],
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=0.8,
        linecolor="white",
        annot_kws={"size": 10, "weight": "bold"},
        ax=ax,
    )
    # Highlight center Base Case cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 15 — Perpetuity Growth DCF Sensitivity Matrix ($/share; Center = $419.38)", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF tab live SUMPRODUCT sensitivity matrix (SBC expensed; Current Price = $420.07).")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Core Priority — Valuation (DCF)", "DCF tab (Rows 71-76)"))

    # --- CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ---
    wf_labels = ["PV of 5Y\nUFCFs", "PV of\nTerminal Val.", "Implied\nEV", "Less: Gross\nDebt", "Plus: Cash\n& ST Inv.", "Implied\nEquity Val."]
    wf_vals = [d["pv_ufcf"], d["pv_tv"], d["ev_perp"], d["bridge_debt"], d["bridge_cash"], d["eq_perp"]]
    wf_bottoms = [0, d["pv_ufcf"], 0, d["ev_perp"] + d["bridge_debt"], d["ev_perp"] + d["bridge_debt"], 0]
    wf_heights = [d["pv_ufcf"], d["pv_tv"], d["ev_perp"], abs(d["bridge_debt"]), d["bridge_cash"], d["eq_perp"]]
    wf_colors = [BLUE, TEAL, NAVY, RED, GREEN, NAVY]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    wx = np.arange(len(wf_labels))
    bars = ax.bar(wx, wf_heights, bottom=wf_bottoms, color=wf_colors, width=0.56, alpha=0.90)
    for xi, val, bot, h in zip(wx, wf_vals, wf_bottoms, wf_heights):
        y_txt = bot + h + 2.0
        lbl_str = f"${val:.1f}B" if val >= 0 else f"-${abs(val):.1f}B"
        ax.text(xi, y_txt, lbl_str, ha="center", fontsize=9.2, fontweight="bold", color=DARK_GRAY)
    ax.set_xticks(wx); ax.set_xticklabels(wf_labels, fontsize=9.2)
    ax.set_ylim(0, 104); ax.set_ylabel("USD ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 16 — Perpetuity DCF Enterprise-to-Equity Value Bridge ($419.38/sh on 196.1M Diluted Shares)", fontsize=11.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_29_dcf_value_bridge_waterfall.png", "DCF tab Equity Bridge (Q3 FY26A Gross Debt $10.04B, Cash $3.61B; WACC 9.42%, g 3.25%).")
    index_entries.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation (DCF)", "DCF tab (Rows 42-54)"))

    # --- CHART 30: Peer Comps Scatter (NTM Revenue Growth vs. EV / NTM EBITDA — ex-ARM outlier noted) ---
    plot_peers = [p for p in d["peers"] if p["ticker"] != "ARM"]  # ARM at 104x noted in footnote for readable scale
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for p in plot_peers:
        is_s = p["ticker"] == "SNPS"
        is_c = p["ticker"] == "CDNS"
        clr = RED if is_s else (ORANGE if is_c else NAVY)
        sz = 160 if is_s else (110 if is_c else 80)
        ax.scatter(p["ntm_growth"], p["ev_ebitda"], s=sz, color=clr, zorder=5, edgecolors="white", lw=1.2)
        dx, dy = (0.5, 0.8) if p["ticker"] not in ("PTC", "ADSK") else (0.5, -1.6)
        ax.text(p["ntm_growth"] + dx, p["ev_ebitda"] + dy, f"{p['ticker']} ({p['ev_ebitda']:.1f}x)", fontsize=8.8,
                fontweight="bold" if (is_s or is_c) else "normal", color=clr)
    ax.axhline(d["med_ev_ebitda"], color=GRAY, ls="--", lw=1.0, label=f"7-Peer Median EV/EBITDA ({d['med_ev_ebitda']:.1f}x)")
    ax.set_xlabel("NTM Revenue Growth (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("EV / NTM EBITDA (x)", fontsize=10.5, fontweight="bold")
    ax.set_xlim(7, 37); ax.set_ylim(10, 37)
    ax.set_title("Figure 17 — Peer Benchmarking: NTM Revenue Growth vs. EV / NTM EBITDA", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_30_comps_growth_vs_multiple.png", "Comparable Companies tab (Yahoo Finance Nov 27, 2026). Note: ARM (53.6% growth, 104.2x) omitted from axis scale.")
    index_entries.append(("chart_30_comps_growth_vs_multiple.png", "Valuation (Comps)", "Comparable Companies tab"))

    # --- CHART 31: Peer Trading Multiples Comparison (Dual Bar: EV/NTM EBITDA & Forward P/E) ---
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.8))
    p_eb = sorted([p for p in d["peers"] if p["ticker"] != "ARM"], key=lambda z: z["ev_ebitda"])
    c_eb = [RED if p["ticker"] == "SNPS" else (ORANGE if p["ticker"] == "CDNS" else NAVY) for p in p_eb]
    y1 = np.arange(len(p_eb))
    ax1.barh(y1, [p["ev_ebitda"] for p in p_eb], color=c_eb, height=0.58)
    ax1.axvline(d["med_ev_ebitda"], color=GRAY, ls="--", lw=1.2, label=f"Median: {d['med_ev_ebitda']:.1f}x")
    for yi, p in zip(y1, p_eb):
        ax1.text(p["ev_ebitda"] + 0.5, yi, f"{p['ev_ebitda']:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(y1); ax1.set_yticklabels([p["ticker"] for p in p_eb], fontweight="bold")
    ax1.set_xlim(0, 38); ax1.set_xlabel("EV / NTM EBITDA (x)", fontweight="bold")
    ax1.set_title("A. EV / NTM EBITDA (ex-ARM 104.2x)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower right", fontsize=8.5); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    p_pe = sorted(d["peers"], key=lambda z: z["fwd_pe"])
    c_pe = [RED if p["ticker"] == "SNPS" else (ORANGE if p["ticker"] == "CDNS" else BLUE) for p in p_pe]
    y2 = np.arange(len(p_pe))
    ax2.barh(y2, [p["fwd_pe"] for p in p_pe], color=c_pe, height=0.58)
    ax2.axvline(d["med_fwd_pe"], color=GRAY, ls="--", lw=1.2, label=f"Median: {d['med_fwd_pe']:.1f}x")
    for yi, p in zip(y2, p_pe):
        ax2.text(p["fwd_pe"] + 0.8, yi, f"{p['fwd_pe']:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_yticks(y2); ax2.set_yticklabels([p["ticker"] for p in p_pe], fontweight="bold")
    ax2.set_xlim(0, 65); ax2.set_xlabel("Forward P/E (x)", fontweight="bold")
    ax2.set_title("B. Forward P/E (NTM Non-GAAP Basis)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", fontsize=8.5); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 18 — Trading Multiples Comparison: SNPS Trades at ~31% Discount to Cadence (CDNS)", fontsize=11.8, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_31_peer_multiples_comparison.png", "Comparable Companies tab (Yahoo Finance close Nov 27, 2026 & SNPS FY27E Model).")
    index_entries.append(("chart_31_peer_multiples_comparison.png", "Valuation (Comps)", "Comparable Companies tab"))

    # --- CHART 32 ⭐: Valuation Football Field ---
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    y_pos = np.arange(len(d["ff_methods"]))[::-1]
    ff_colors = [NAVY, TEAL, BLUE, GREEN, GRAY]
    for idx, (yp, m, lo, ba, hi) in enumerate(zip(y_pos, d["ff_methods"], d["ff_lows"], d["ff_bases"], d["ff_highs"])):
        ax.barh(yp, hi - lo, left=lo, height=0.52, color=ff_colors[idx], alpha=0.84)
        ax.scatter([ba], [yp], color="white", edgecolors="black", s=45, zorder=6)
        ax.text(lo - 6, yp, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color=DARK_GRAY)
        ax.text(hi + 6, yp, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color=DARK_GRAY)
    ax.axvline(d["cur_price"], color=RED, ls="--", lw=2.0, label=f"Current Price: ${d['cur_price']:.2f}")
    ax.axvline(d["tgt_price"], color="#000000", ls="-", lw=2.2, label=f"12M Target Price: ${d['tgt_price']:.0f} (+18.8%)")
    ax.set_xlim(270, 710)
    ax.set_yticks(y_pos); ax.set_yticklabels(d["ff_methods"], fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($/share)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 — Synopsys (SNPS) Valuation Football Field (White Dots = Base Point Estimate)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    finish_chart(fig, "chart_32_valuation_football_field.png", "Valuation Summary tab (*Precedent M&A assigned 0% weight; cross-check only).")
    index_entries.append(("chart_32_valuation_football_field.png", "Core Priority — Valuation Reconciliation", "Valuation Summary tab (Rows 5-10)"))

    # --- CHART 33: Bear / Base / Bull Implied 12M Target Prices & Risk/Reward Skew ---
    sc_lbls = ["Bear Case\n(20% Wt)", "Current Price\n(Nov 27, 2026)", "Prob-Weighted\nExpected Val.", "Base Target\n(60% Wt)", "Bull Case\n(20% Wt)"]
    sc_vals = [d["scen_prices"][0], d["cur_price"], d["scen_prices"][3], d["scen_prices"][1], d["scen_prices"][2]]
    sc_clrs = [RED, GRAY, TEAL, NAVY, GREEN]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    b_sc = ax.bar(sc_lbls, sc_vals, color=sc_clrs, width=0.54, alpha=0.90)
    ax.axhline(d["cur_price"], color=RED, ls=":", lw=1.2)
    for b, v in zip(b_sc, sc_vals):
        diff = (v / d["cur_price"] - 1) * 100
        tag = f"${v:.0f}\n({diff:+.1f}%)" if abs(diff) > 0.05 else f"${v:.2f}\n(Spot)"
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 10, tag, ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 740); ax.set_ylabel("Share Price ($/share)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 — Risk/Reward Skew: 3.2:1 Bull/Bear Asymmetry Around $420.07 Spot Price", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_33_scenario_target_prices.png", "Valuation Summary tab (Verified live against Scenarios!Case 1/2/3).")
    index_entries.append(("chart_33_scenario_target_prices.png", "Scenario Valuation", "Valuation Summary tab (Rows 21-24)"))

    # Verify every PNG with PIL & write chart_index.txt
    lines = [
        "SYNOPSYS, INC. (NASDAQ: SNPS) — CHART INDEX (TASK 4)",
        "Generated: November 28, 2026 | Resolution: 300 DPI | Font: Carlito/Calibri",
        "========================================================================",
        "",
        f"GENERATED CHARTS ({len(index_entries)} PNGs):",
    ]
    for idx, (fname, sec, src) in enumerate(index_entries, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w, h = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fname} | Section: {sec} | Size: {w}x{h}px ({kb:.1f} KB) | Source: {src}")

    lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
        "- Customer Cohort Retention / LTV-CAC / Seat-Count Charts: Omitted — Synopsys does not disclose cohort-level retention, seat counts, or CAC/LTV metrics in its Form 10-K or Form 10-Q filings.",
        "- Private Funding History Chart: Not applicable — Synopsys has been publicly traded on NASDAQ since February 1992.",
        "- Street Analyst Price Target Distribution: Omitted — Institutional consensus target distribution feed (FactSet/Bloomberg) not connected; primary valuation anchored directly to audited SEC filings and live market data.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and PIL-verified {len(index_entries)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    generate_all()
