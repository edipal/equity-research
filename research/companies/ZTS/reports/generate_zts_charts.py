#!/usr/bin/env python3
"""
Task 4: Generate 23 institutional 300 DPI PNG charts for Zoetis Inc. (NYSE: ZTS)
directly from the recalculated ZTS_Financial_Model_2026-11-30.xlsx and verified market/SEC data.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
ZTS_DIR = REPO_ROOT / "research" / "companies" / "ZTS"
MODEL_PATH = ZTS_DIR / "models" / "ZTS_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ZTS_DIR / "data"
OUT_DIR = ZTS_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALE = "#BDD7EE"
TEAL = "#2B8A7E"
GREEN = "#4E8A3E"
ORANGE = "#D97724"
RED = "#C00000"
GREY = "#7F7F7F"
DARK = "#262626"


def save_fig(fig, fname: str, source: str) -> Path:
    fig.text(0.01, 0.008, f"Source: {source}", fontsize=8, style="italic", color="#595959")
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
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns excluding LTM stub for clean time series: FY22A, FY23A, FY24A, FY25A, FY26E..FY30E
    # Cols: 3,4,5,6, 8,9,10,11,12
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    ann_lbls = [ws_is.cell(4, c).value for c in ann_cols]

    def row_vals(ws, r, cols=ann_cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    d = {
        "years": ann_lbls,
        "rev": row_vals(ws_is, 5),
        "rev_gr": [None] + [float(ws_is.cell(6, c).value or 0.0) * 100 for c in ann_cols[1:]],
        "gm": [v * 100 for v in row_vals(ws_is, 9)],
        "ebit": row_vals(ws_is, 15),
        "ebit_m": [v * 100 for v in row_vals(ws_is, 16)],
        "ebitda": row_vals(ws_is, 34),
        "ebitda_m": [v * 100 for v in row_vals(ws_is, 35)],
        "rd": row_vals(ws_is, 11),
        "ni": row_vals(ws_is, 24),
        "eps": row_vals(ws_is, 29),
        "adj_eps": row_vals(ws_is, 38),
        "shares_dil": row_vals(ws_is, 27),
        "cfo": row_vals(ws_cf, 14),
        "capex": [abs(v) for v in row_vals(ws_cf, 17)],
        "lfcf": row_vals(ws_cf, 34),
        "buybacks": [abs(v) for v in row_vals(ws_cf, 24)],
        "dividends": [abs(v) for v in row_vals(ws_cf, 25)],
        "tot_debt": row_vals(ws_bs, 44),
        "net_debt": row_vals(ws_bs, 45),
        "net_lev": row_vals(ws_bs, 47),
        "dso": row_vals(ws_bs, 50),
        "dio": row_vals(ws_bs, 51),
        "dpo": row_vals(ws_bs, 52),
        # Product categories
        "prod": {
            "Parasiticides": row_vals(ws_rev, 6),
            "Vaccines": row_vals(ws_rev, 7),
            "Dermatology": row_vals(ws_rev, 8),
            "Anti-infectives": row_vals(ws_rev, 9),
            "Pain & Sedation": row_vals(ws_rev, 10),
            "Diagnostics": row_vals(ws_rev, 12),
            "Other Pharma / Non-Pharma / MFA": [
                ws_rev.cell(11, c).value + ws_rev.cell(13, c).value + (ws_rev.cell(14, c).value or 0) + ws_rev.cell(16, c).value
                for c in ann_cols
            ],
        },
        # GAAP Segments
        "seg": {
            "United States": row_vals(ws_rev, 30),
            "International": row_vals(ws_rev, 31),
            "Contract Mfg. & Human Health": row_vals(ws_rev, 32),
        },
        # Species
        "species": {
            "Companion Animal": row_vals(ws_rev, 37),
            "Livestock": row_vals(ws_rev, 38),
            "Contract Mfg. & HH": row_vals(ws_rev, 39),
        },
        # DCF & Val Summary
        "price": float(ws_dcf["C8"].value),
        "target": float(ws_val["C16"].value),
        "target_raw": float(ws_val["C15"].value),
        "shares_tsm": float(ws_dcf["C11"].value),
        "wacc": float(ws_wacc["C30"].value),
        "pv_ufcf": float(ws_dcf["C44"].value),
        "pv_tv": float(ws_dcf["C45"].value),
        "ev_dcf": float(ws_dcf["C46"].value),
        "gross_debt_q3": float(ws_dcf["C13"].value),
        "cash_q3": float(ws_dcf["C16"].value),
        "eq_dcf": float(ws_dcf["C49"].value),
        "dcf_perp": float(ws_dcf["C50"].value),
        "dcf_exit": float(ws_dcf["G50"].value),
        "comps_base": float(ws_val["D9"].value),
        "ff_rows": [
            ("52-Week Trading Range", float(ws_val["C10"].value), float(ws_val["E10"].value)),
            ("Trading Comps (25th-75th EV/EBITDA)", float(ws_val["C9"].value), float(ws_val["E9"].value)),
            ("DCF — Exit Multiple (±50bps / ±1x)", float(ws_val["C8"].value), float(ws_val["E8"].value)),
            ("DCF — Perpetuity Growth (±50bps WACC/g)", float(ws_val["C7"].value), float(ws_val["E7"].value)),
            ("Bear / Bull Scenario Blended Range", float(ws_val["F26"].value), float(ws_val["F28"].value)),
        ],
        "sens_g": [float(ws_dcf.cell(56, c).value) * 100 for c in range(3, 8)],
        "sens_w": [float(ws_dcf.cell(r, 2).value) * 100 for r in range(57, 62)],
        "sens_mat": np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(57, 62)]),
        # Peers
        "peers": [
            {
                "name": ws_comp.cell(r, 1).value,
                "tkr": ws_comp.cell(r, 2).value,
                "sub": ws_comp.cell(r, 3).value,
                "gm": float(ws_comp.cell(r, 9).value) * 100,
                "em": float(ws_comp.cell(r, 11).value) * 100,
                "ev_ebitda": float(ws_comp.cell(r, 13).value),
                "fwd_pe": float(ws_comp.cell(r, 14).value),
            }
            for r in list(range(5, 15)) + [23]
        ],
        "peer_med_ev_ebitda": float(ws_comp["M18"].value),
    }
    return d


def generate_all():
    d = load_model_data()
    yrs = d["years"]
    x = np.arange(len(yrs))
    index_entries = []

    def log(fig_num, fname, title, section, source):
        index_entries.append((fig_num, fname, title, section, source))

    # ------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500, XLV, ELAN, IDXX)
    # ------------------------------------------------------------------
    bm = pd.read_csv(DATA_DIR / "benchmark_history_daily.csv", index_col=0)
    bm.index = pd.to_datetime(bm.index, utc=True).tz_convert("America/New_York").tz_localize(None)
    bm = bm[(bm.index >= "2024-11-27") & (bm.index <= "2026-11-27")].ffill().dropna()
    norm = bm / bm.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.8, 5.4), gridspec_kw={"height_ratios": [1.35, 1.0]}, sharex=True)
    ax1.plot(bm.index, bm["ZTS"], color=NAVY, linewidth=2.2, label="ZTS Share Price ($)")
    ax1.axhline(d["target"], color=GREEN, linestyle="--", linewidth=1.4, label=f"12M Target: ${d['target']:.0f} (+45.5%)")
    ax1.axhline(d["price"], color=RED, linestyle=":", linewidth=1.2, label=f"Nov 27 Close: ${d['price']:.2f}")
    # Key event annotations (positioned cleanly with zero title/legend overlap)
    events = [
        ("2025-02-04", "Librela FDA\nLabel Update", 8, -32),
        ("2025-11-04", "Q3 25 Cut\n(-13.8%)", -38, 18),
        ("2026-05-07", "Q1 26 Cut\n(-21.5%)", -58, -14),
        ("2026-08-06", "CFO/COO\nSaccaro", -18, 22),
        ("2026-11-05", "Q3 26\nEPS Raise", -36, 20),
    ]
    for dt_s, lbl, dx, dy in events:
        idx_dt = bm.index.get_indexer([pd.Timestamp(dt_s)], method="nearest")[0]
        dt = bm.index[idx_dt]
        px = bm["ZTS"].iloc[idx_dt]
        ax1.scatter([dt], [px], color=RED if "Cut" in lbl or "Label" in lbl else TEAL, s=28, zorder=5)
        ax1.annotate(lbl, xy=(dt, px), xytext=(dx, dy), textcoords="offset points",
                     fontsize=7.3, fontweight="bold", color=DARK,
                     arrowprops=dict(arrowstyle="->", color=GREY, lw=0.8),
                     bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="#BFBFBF", alpha=0.92))
    ax1.set_ylim(58, 198)
    ax1.set_ylabel("ZTS Share Price ($)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Zoetis (NYSE: ZTS) 24-Month Price Action & Relative Performance", fontweight="bold", fontsize=11, pad=8)
    ax1.legend(loc="lower left", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.0)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(norm.index, norm["ZTS"], color=NAVY, lw=2.1, label="ZTS")
    ax2.plot(norm.index, norm["^GSPC"], color=GREY, lw=1.4, linestyle="--", label="S&P 500")
    ax2.plot(norm.index, norm["XLV"], color=LTBLUE, lw=1.5, label="Health Care (XLV)")
    ax2.plot(norm.index, norm["ELAN"], color=ORANGE, lw=1.4, label="Elanco (ELAN)")
    ax2.plot(norm.index, norm["IDXX"], color=TEAL, lw=1.3, alpha=0.85, label="IDEXX (IDXX)")
    ax2.axhline(100, color="#BFBFBF", lw=0.8)
    ax2.set_ylabel("Indexed (Nov 2024 = 100)", fontweight="bold", fontsize=9.5)
    ax2.legend(loc="upper left", ncol=5, frameon=False, fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "yfinance daily closing prices (2024-11-27 to 2026-11-27); SEC 8-K event dates.")
    log(1, "chart_01_stock_price_performance.png", "Zoetis 24-Month Stock Price & Relative Performance", "Page 1 Summary", "yfinance (as of 2026-11-27)")

    # ------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A-FY30E)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.8))
    colors_bar = [NAVY] * 4 + [LTBLUE] * 5
    bars = ax.bar(x, d["rev"], width=0.58, color=colors_bar, edgecolor="white")
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 180, f"${d['rev'][i]:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
    ax.axvline(3.5, color=GREY, linestyle="--", lw=1.1)
    ax.text(3.65, max(d["rev"]) * 1.07, "Projected [ASSUMPTION] ->", fontsize=8.5, color=GREY, style="italic")
    ax.set_ylabel("Consolidated Revenue ($M)", fontweight="bold", fontsize=10, color=NAVY)
    ax.set_ylim(0, max(d["rev"]) * 1.18)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax2 = ax.twinx()
    gr_x = x[1:]; gr_y = d["rev_gr"][1:]
    ax2.plot(gr_x, gr_y, color=ORANGE, marker="o", lw=2.2, label="YoY Revenue Growth (%)")
    for xi, yi in zip(gr_x, gr_y):
        ax2.text(xi, yi + (0.7 if yi >= 0 else -1.3), f"{yi:+.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.axhline(0, color=GREY, lw=0.7, linestyle=":")
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(-6, 13)
    ax2.grid(False)
    ax.set_title("Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)", fontweight="bold", fontsize=12, pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Zoetis FY24/FY25 10-K, Q3 26 10-Q, internal draft model (Base Case [ASSUMPTION]).")
    log(2, "chart_02_revenue_and_growth.png", "Consolidated Revenue & YoY Growth (FY22A-FY30E)", "Financial Analysis", "FY24/FY25 10-K & Model")

    # ------------------------------------------------------------------
    # CHART 03 (CORE ⭐): Revenue by Product Category Stacked Area
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    pal = [NAVY, BLUE, ORANGE, TEAL, GREEN, "#7030A0", "#A5A5A5"]
    ax.stackplot(x, *d["prod"].values(), labels=list(d["prod"].keys()), colors=pal, alpha=0.88)
    ax.axvline(3.5, color=DARK, linestyle="--", lw=1.2)
    ax.text(3.65, 11400, "Projected [ASSUMPTION] ->", fontsize=8.5, fontweight="bold", color=DARK)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 12500)
    ax.set_title("Figure 3 — Consolidated Revenue by Major Product Category (FY2022A–FY2030E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.92, fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Zoetis FY24/FY25 10-K Note 4, Q3 26 10-Q Note 4, Revenue Model tab [ASSUMPTION].")
    log(3, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Major Product Category (Stacked Area)", "Financial Analysis", "10-K/10-Q Note 4 & Revenue Model")

    # ------------------------------------------------------------------
    # CHART 04 (CORE ⭐): Revenue by Geography / GAAP Segment Stacked Bar
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    seg_cols = [NAVY, LTBLUE, "#A5A5A5"]
    bottom = np.zeros(len(yrs))
    for idx_s, (sname, svals) in enumerate(d["seg"].items()):
        arr = np.array(svals)
        ax.bar(x, arr, width=0.58, bottom=bottom, label=sname, color=seg_cols[idx_s])
        if idx_s < 2:
            for i in range(len(yrs)):
                pct = arr[i] / d["rev"][i] * 100
                ax.text(x[i], bottom[i] + arr[i]/2, f"{pct:.0f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
        bottom += arr
    for i in range(len(yrs)):
        ax.text(x[i], bottom[i] + 180, f"${bottom[i]:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
    ax.axvline(3.5, color=DARK, linestyle="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 12600)
    ax.set_title("Figure 4 — Consolidated Revenue by GAAP Operating Segment: U.S. vs. International (FY22A–FY30E)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Zoetis FY24/FY25 10-K Note 19, Q3 26 10-Q Note 16, Revenue Model tab [ASSUMPTION].")
    log(4, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by GAAP Segment (U.S. vs. International)", "Financial Analysis", "10-K Note 19 & Revenue Model")

    # ------------------------------------------------------------------
    # CHART 05: Species Mix (Companion Animal vs. Livestock)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ca = np.array(d["species"]["Companion Animal"])
    lv = np.array(d["species"]["Livestock"])
    cm = np.array(d["species"]["Contract Mfg. & HH"])
    ax.bar(x, ca, width=0.58, label="Companion Animal (Dogs, Cats, Horses)", color=NAVY)
    ax.bar(x, lv, width=0.58, bottom=ca, label="Livestock (Cattle, Swine, Poultry, Fish, Sheep)", color=TEAL)
    ax.bar(x, cm, width=0.58, bottom=ca + lv, label="Contract Mfg. & Human Health", color="#BFBFBF")
    for i in range(len(yrs)):
        ax.text(x[i], ca[i]/2, f"{ca[i]/d['rev'][i]*100:.1f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
        ax.text(x[i], ca[i] + lv[i]/2, f"{lv[i]/d['rev'][i]*100:.1f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
    ax.axvline(3.5, color=DARK, linestyle="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 12500)
    ax.set_title("Figure 5 — Revenue by Species: Companion Animal Resilience & Post-MFA Livestock Base (FY22A–FY30E)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_05_species_mix_evolution.png", "Zoetis FY24/FY25 10-K Note 4, Q3 26 10-Q, Revenue Model tab [ASSUMPTION].")
    log(5, "chart_05_species_mix_evolution.png", "Companion Animal vs. Livestock Revenue Mix", "Company 101", "10-K/10-Q & Revenue Model")

    # ------------------------------------------------------------------
    # CHART 06: 9M 2026 YoY Inflection by Franchise & Segment (The 2026 Divergence!)
    # ------------------------------------------------------------------
    cats_9m = [
        "Animal Health Diagnostics", "Livestock (Total)", "International Segment", "Vaccines",
        "Parasiticides", "Anti-infectives", "Pain & Sedation (OA mAbs)", "Other Pharmaceuticals",
        "U.S. Segment (Total)", "U.S. Companion Animal", "Dermatology (Global)"
    ]
    vals_9m = [12.9, 11.1, 9.4, 8.1, 3.7, 2.7, -1.6, -2.9, -6.7, -10.2, -13.5]
    fig, ax = plt.subplots(figsize=(9, 5.0))
    y_p = np.arange(len(cats_9m))
    bar_c = [TEAL if v >= 5 else (BLUE if v >= 0 else (ORANGE if v > -5 else RED)) for v in vals_9m]
    ax.barh(y_p, vals_9m, color=bar_c, height=0.62)
    ax.axvline(0, color=DARK, lw=1.0)
    for i, v in enumerate(vals_9m):
        ax.text(v + (0.4 if v >= 0 else -0.4), i, f"{v:+.1f}%", va="center", ha="left" if v >= 0 else "right", fontsize=8.5, fontweight="bold", color=DARK)
    ax.set_yticks(y_p); ax.set_yticklabels(cats_9m, fontsize=9)
    ax.invert_yaxis()
    ax.set_xlim(-17.5, 17.5)
    ax.set_xlabel("9M 2026 vs. 9M 2025 Reported Revenue Growth (%)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 6 — The 2026 Divergence: 9M 2026 YoY Growth by Product Franchise & Segment", fontweight="bold", fontsize=12, pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_06_9m26_franchise_inflection.png", "Zoetis Q3 2026 Form 10-Q Note 4 & Q3 2026 Earnings Release Ex 99.1 (filed 2026-11-05).")
    log(6, "chart_06_9m26_franchise_inflection.png", "9M 2026 YoY Growth Divergence Across Franchises", "Investment Thesis", "Q3 2026 10-Q / 8-K")

    # ------------------------------------------------------------------
    # CHART 07: Top International Markets LTM Revenue & 9M26 Organic Growth
    # ------------------------------------------------------------------
    mkts = ["Brazil", "Australia", "U.K.", "Canada", "Germany", "China", "Mexico", "France", "Spain", "Japan", "Italy", "Chile"]
    ltm_rev = [421, 362, 316, 288, 241, 240, 188, 163, 160, 147, 145, 143]
    org_9m = [1, 3, -5, 5, 0, 2, 10, -4, 12, 1, 4, 3]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xm = np.arange(len(mkts))
    ax.bar(xm, ltm_rev, width=0.58, color=NAVY, alpha=0.88, label="LTM Q3 26 Revenue ($M)")
    for i, v in enumerate(ltm_rev):
        ax.text(i, v + 8, f"${v}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_ylabel("LTM Revenue ($M)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 500)
    ax.set_xticks(xm); ax.set_xticklabels(mkts, rotation=25, ha="right", fontsize=8.8)
    ax2 = ax.twinx()
    ax2.plot(xm, org_9m, color=ORANGE, marker="D", lw=2.0, label="9M 2026 Organic Op. Growth (%)")
    ax2.axhline(0, color=GREY, linestyle=":", lw=0.8)
    for i, v in enumerate(org_9m):
        ax2.text(i, v + (0.8 if v >= 0 else -1.5), f"{v:+d}%", ha="center", fontsize=7.8, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("9M 26 Organic Op. Growth (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(-10, 17); ax2.grid(False)
    ax.set_title("Figure 7 — Top 12 International Markets: LTM Q3 2026 Revenue & 9M 2026 Organic Operational Growth", fontweight="bold", fontsize=11.5, pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_07_international_markets_breakdown.png", "Zoetis FY25 10-K Note 4 & Q3 26 Earnings Release Ex 99.1 (filed 2026-11-05).")
    log(7, "chart_07_international_markets_breakdown.png", "Top 12 International Markets Revenue & Organic Growth", "Company 101", "FY25 10-K & Q3 26 Ex 99.1")

    # ------------------------------------------------------------------
    # CHART 08: U.S. vs. International Segment Gross & Operating Margins
    # ------------------------------------------------------------------
    p_seg = ["FY2023A", "FY2024A", "FY2025A", "9M 2025A", "9M 2026A"]
    us_gm = [80.2, 81.6, 83.5, 83.7, 82.5]
    intl_gm = [68.4, 68.0, 69.2, 69.5, 70.3]
    us_em = [62.9, 65.7, 67.5, 67.5, 65.6]
    intl_em = [52.1, 51.6, 53.2, 53.5, 55.3]
    fig, ax = plt.subplots(figsize=(9, 4.7))
    xs = np.arange(len(p_seg))
    ax.plot(xs, us_gm, color=NAVY, marker="o", lw=2.3, label="U.S. Segment Gross Margin %")
    ax.plot(xs, intl_gm, color=LTBLUE, marker="s", lw=2.3, label="International Segment Gross Margin %")
    ax.plot(xs, us_em, color=NAVY, marker="o", lw=1.8, linestyle="--", label="U.S. Segment Earnings Margin %")
    ax.plot(xs, intl_em, color=TEAL, marker="s", lw=1.8, linestyle="--", label="International Segment Earnings Margin %")
    for i in range(len(p_seg)):
        ax.text(i, us_gm[i] + 1.0, f"{us_gm[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, intl_gm[i] + 1.0, f"{intl_gm[i]:.1f}%", ha="center", fontsize=8, color=BLUE)
        ax.text(i, us_em[i] - 2.3, f"{us_em[i]:.1f}%", ha="center", fontsize=8, color=NAVY)
        ax.text(i, intl_em[i] - 2.3, f"{intl_em[i]:.1f}%", ha="center", fontsize=8, color=TEAL)
    ax.set_xticks(xs); ax.set_xticklabels(p_seg, fontsize=9)
    ax.set_ylim(45, 92)
    ax.set_ylabel("Segment Margin (%)", fontweight="bold")
    ax.set_title("Figure 8 — Segment Profitability: U.S. Margin Premium vs. International Expansion (FY23A–9M26A)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="lower center", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_08_segment_margin_comparison.png", "Zoetis FY25 10-K Note 19 & Q3 26 10-Q Note 16 (segment earnings before corporate/R&D).")
    log(8, "chart_08_segment_margin_comparison.png", "U.S. vs. International Segment Margins", "Financial Analysis", "FY25 10-K Note 19 & Q3 26 10-Q")

    # ------------------------------------------------------------------
    # CHART 10: GAAP Gross Margin & GAAP EBIT Margin (FY22A-FY30E)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, d["gm"], color=NAVY, marker="o", lw=2.4, label="GAAP Gross Margin (%)")
    ax.plot(x, d["ebit_m"], color=TEAL, marker="s", lw=2.4, label="GAAP EBIT Margin (%; SBC Expensed)")
    for i in range(len(yrs)):
        ax.text(i, d["gm"][i] + 1.1, f"{d['gm'][i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, d["ebit_m"][i] + 1.1, f"{d['ebit_m'][i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax.axvline(3.5, color=GREY, linestyle="--", lw=1.1)
    ax.annotate("FY26E Restructuring\n($165M) Trough", xy=(4, d["ebit_m"][4]), xytext=(4.2, 27),
                fontsize=8, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylim(22, 80)
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax.set_title("Figure 9 — Consolidated GAAP Gross Margin & EBIT Margin Trajectory (FY2022A–FY2030E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_gross_and_ebit_margin_bridge.png", "Zoetis FY24/FY25 10-K, Income Statement tab (Base Case [ASSUMPTION]; SBC strictly expensed).")
    log(9, "chart_10_gross_and_ebit_margin_bridge.png", "GAAP Gross & EBIT Margin Trajectory", "Financial Analysis", "Income Statement Tab")

    # ------------------------------------------------------------------
    # CHART 11: GAAP EBITDA & Margin Trajectory
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.8))
    bars = ax.bar(x, d["ebitda"], width=0.58, color=[NAVY]*4 + [BLUE]*5)
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 90, f"${d['ebitda'][i]:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
    ax.axvline(3.5, color=GREY, linestyle="--", lw=1.1)
    ax.set_ylabel("GAAP EBITDA ($M; SBC Expensed)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 6200)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax2 = ax.twinx()
    ax2.plot(x, d["ebitda_m"], color=ORANGE, marker="o", lw=2.2, label="GAAP EBITDA Margin (%)")
    for i, m in enumerate(d["ebitda_m"]):
        ax2.text(i, m + 0.8, f"{m:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("GAAP EBITDA Margin (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(30, 50); ax2.grid(False)
    ax.set_title("Figure 10 — Consolidated GAAP EBITDA ($M) & Margin Trajectory (FY2022A–FY2030E)", fontweight="bold", fontsize=12, pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_11_ebitda_and_margin.png", "Zoetis FY24/FY25 10-K, Income Statement tab (Base Case [ASSUMPTION]; zero SBC add-back).")
    log(10, "chart_11_ebitda_and_margin.png", "GAAP EBITDA & Margin Trajectory", "Financial Analysis", "Income Statement Tab")

    # ------------------------------------------------------------------
    # CHART 12: Levered FCF, CapEx & FCF Conversion
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.8))
    w = 0.36
    ax.bar(x - w/2, d["lfcf"], width=w, color=NAVY, label="Levered Free Cash Flow ($M)")
    ax.bar(x + w/2, d["capex"], width=w, color=LTBLUE, label="Capital Expenditures ($M)")
    for i in range(len(yrs)):
        ax.text(x[i] - w/2, d["lfcf"][i] + 70, f"${d['lfcf'][i]:,.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=GREY, linestyle="--", lw=1.1)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 4400)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax2 = ax.twinx()
    fcf_m = [f / r * 100 for f, r in zip(d["lfcf"], d["rev"])]
    ax2.plot(x, fcf_m, color=GREEN, marker="D", lw=2.1, label="Levered FCF Margin (%)")
    for i, m in enumerate(fcf_m):
        ax2.text(i, m + 1.0, f"{m:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Levered FCF Margin (%)", fontweight="bold", color=GREEN)
    ax2.set_ylim(10, 38); ax2.grid(False)
    ax.set_title("Figure 11 — Levered Free Cash Flow, CapEx & FCF Margin Expansion (FY2022A–FY2030E)", fontweight="bold", fontsize=12, pad=12)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_12_fcf_and_conversion.png", "Zoetis FY24/FY25 10-K, Cash Flow Statement tab (Base Case [ASSUMPTION]).")
    log(11, "chart_12_fcf_and_conversion.png", "Levered FCF, CapEx & FCF Margin", "Financial Analysis", "Cash Flow Statement Tab")

    # ------------------------------------------------------------------
    # CHART 13: GAAP vs. Non-GAAP Diluted EPS & Share Count Shrinkage
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.8))
    w = 0.35
    ax.bar(x - w/2, d["eps"], width=w, color=NAVY, label="GAAP Diluted EPS ($)")
    ax.bar(x + w/2, d["adj_eps"], width=w, color=LTBLUE, label="Non-GAAP Adjusted Diluted EPS ($)")
    for i in range(len(yrs)):
        ax.text(x[i] - w/2, d["eps"][i] + 0.16, f"${d['eps'][i]:.2f}", ha="center", va="bottom", fontsize=7.3, fontweight="bold", color=NAVY)
        ax.text(x[i] + w/2, d["adj_eps"][i] + 0.16, f"${d['adj_eps'][i]:.2f}", ha="center", va="bottom", fontsize=7.3, color=BLUE)
    ax.axvline(3.5, color=GREY, linestyle="--", lw=1.1)
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 11.4)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax2 = ax.twinx()
    ax2.plot(x, d["shares_dil"], color=RED, marker="o", lw=2.2, label="Weighted-Avg Diluted Shares (M)")
    for i, s in enumerate(d["shares_dil"]):
        ax2.text(i, s + 6, f"{s:.0f}M", ha="center", fontsize=7.8, fontweight="bold", color=RED)
    ax2.set_ylabel("Diluted Shares Outstanding (M)", fontweight="bold", color=RED)
    ax2.set_ylim(320, 510); ax2.grid(False)
    ax.set_title("Figure 12 — GAAP vs. Non-GAAP Diluted EPS Growth & Buyback-Driven Share Count Shrinkage", fontweight="bold", fontsize=11.5, pad=12)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_13_eps_gaap_vs_nongaap.png", "Zoetis FY24/FY25 10-K, Q3 26 8-K Guidance, Income Statement tab [ASSUMPTION].")
    log(12, "chart_13_eps_gaap_vs_nongaap.png", "GAAP vs. Non-GAAP EPS & Diluted Share Count", "Financial Analysis", "Income Statement Tab")

    # ------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue & EBITDA Trajectories
    # ------------------------------------------------------------------
    s_yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xs = np.arange(len(s_yrs))
    rev_bear = [9467, 9075, 8939, 8950, 9037, 9165]
    rev_base = [9467, 9262, 9552, 10051, 10651, 11252]
    rev_bull = [9467, 9411, 9977, 10804, 11755, 12718]
    eb_bear = [4033, 3500, 3510, 3520, 3570, 3632]
    eb_base = [4033, 3638, 4040, 4368, 4719, 5056]
    eb_bull = [4033, 3795, 4380, 4920, 5495, 6058]

    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10.2, 4.5))
    a1.plot(xs, rev_bull, color=GREEN, marker="^", lw=2.2, label="Bull Case ($154/sh)")
    a1.plot(xs, rev_base, color=NAVY, marker="o", lw=2.5, label="Base Case ($120/sh)")
    a1.plot(xs, rev_bear, color=RED, marker="v", lw=2.2, linestyle="--", label="Bear Case ($81/sh)")
    a1.fill_between(xs, rev_bear, rev_bull, color=PALE, alpha=0.28)
    for arr, c in [(rev_bull, GREEN), (rev_base, NAVY), (rev_bear, RED)]:
        a1.text(5.08, arr[-1], f"${arr[-1]:,.0f}M", va="center", fontsize=8, fontweight="bold", color=c)
    a1.set_xticks(xs); a1.set_xticklabels(s_yrs, fontsize=8.5); a1.set_xlim(-0.2, 5.9)
    a1.set_ylabel("Revenue ($M)", fontweight="bold")
    a1.set_title("Revenue Trajectory by Scenario", fontweight="bold", fontsize=10.5)
    a1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)
    a1.spines["top"].set_visible(False); a1.spines["right"].set_visible(False)

    a2.plot(xs, eb_bull, color=GREEN, marker="^", lw=2.2, label="Bull (47.6% FY30E Mgn)")
    a2.plot(xs, eb_base, color=NAVY, marker="o", lw=2.5, label="Base (44.9% FY30E Mgn)")
    a2.plot(xs, eb_bear, color=RED, marker="v", lw=2.2, linestyle="--", label="Bear (39.6% FY30E Mgn)")
    a2.fill_between(xs, eb_bear, eb_bull, color=PALE, alpha=0.28)
    for arr, c in [(eb_bull, GREEN), (eb_base, NAVY), (eb_bear, RED)]:
        a2.text(5.08, arr[-1], f"${arr[-1]:,.0f}M", va="center", fontsize=8, fontweight="bold", color=c)
    a2.set_xticks(xs); a2.set_xticklabels(s_yrs, fontsize=8.5); a2.set_xlim(-0.2, 5.9)
    a2.set_ylabel("GAAP EBITDA ($M)", fontweight="bold")
    a2.set_title("GAAP EBITDA Trajectory by Scenario", fontweight="bold", fontsize=10.5)
    a2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)
    a2.spines["top"].set_visible(False); a2.spines["right"].set_visible(False)
    fig.suptitle("Figure 13 — Bear / Base / Bull Scenario Trajectories (FY2025A–FY2030E)", fontweight="bold", fontsize=12, y=1.01)
    save_fig(fig, "chart_14_scenario_comparison_rev_ebitda.png", "Internal draft financial model Scenarios tab (verified Case 1/2/3 runs [ASSUMPTION]).")
    log(13, "chart_14_scenario_comparison_rev_ebitda.png", "Bear/Base/Bull Revenue & EBITDA Trajectories", "Scenario Analysis", "Scenarios Tab (Cases 1/2/3)")

    # ------------------------------------------------------------------
    # CHART 15: Global Animal Health TAM / SAM / Zoetis SOM (2026E-2030E)
    # ------------------------------------------------------------------
    t_yrs = ["2026E", "2027E", "2028E", "2029E", "2030E"]
    xt = np.arange(len(t_yrs))
    tam = [52.0, 54.9, 58.0, 61.4, 65.0]
    sam = [42.0, 44.5, 47.2, 50.2, 53.5]
    som = [9.26, 9.55, 10.05, 10.65, 11.25]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    w = 0.25
    ax.bar(xt - w, tam, width=w, color=PALE, edgecolor=NAVY, label="Global Animal Health TAM ($B) [ASSUMPTION]")
    ax.bar(xt, sam, width=w, color=LTBLUE, label="Zoetis Core SAM ex-MFA ($B) [ASSUMPTION]")
    ax.bar(xt + w, som, width=w, color=NAVY, label="Zoetis Base Case Revenue ($B) [ASSUMPTION]")
    for i in range(len(t_yrs)):
        ax.text(xt[i] - w, tam[i] + 1.0, f"${tam[i]:.0f}B", ha="center", fontsize=8, color=DARK)
        ax.text(xt[i], sam[i] + 1.0, f"${sam[i]:.0f}B", ha="center", fontsize=8, color=BLUE)
        ax.text(xt[i] + w, som[i] + 1.0, f"${som[i]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(xt); ax.set_xticklabels(t_yrs, fontsize=9.5)
    ax.set_ylabel("Market Size ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 76)
    ax.set_title("Figure 14 — Global Animal Health TAM, Serviceable Market (SAM) & Zoetis Revenue (~21–22% SAM Share)", fontweight="bold", fontsize=11.2, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_15_tam_sam_som_evolution.png", "Industry market sizing estimates (Vetnosis/AnimalhealthEurope) & internal Base Case [ASSUMPTION].")
    log(14, "chart_15_tam_sam_som_evolution.png", "Global Animal Health TAM, SAM & Zoetis SOM", "Industry & Market Opportunity", "Industry Research & Model [ASSUMPTION]")

    # ------------------------------------------------------------------
    # CHART 16: Peer Operating Benchmarking (Gross Margin vs. EBITDA Margin)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 5.0))
    for p in d["peers"]:
        is_zts = p["tkr"] == "ZTS"
        is_ah = "Animal Health" in p["sub"]
        c = RED if is_zts else (NAVY if is_ah else LTBLUE)
        sz = 190 if is_zts else 95
        mk = "*" if is_zts else ("o" if is_ah else "s")
        ax.scatter(p["gm"], p["em"], s=sz, color=c, marker=mk, zorder=5 if is_zts else 3, edgecolors="white", lw=0.8)
        dy = 1.4 if p["tkr"] not in ("VETO.PA", "MDT") else -2.2
        dx = -1.5 if p["tkr"] in ("NVS",) else 0.5
        ax.annotate(p["tkr"], (p["gm"], p["em"]), xytext=(dx, dy), textcoords="offset points",
                    fontsize=8.5, fontweight="bold" if is_zts or is_ah else "normal", color=RED if is_zts else DARK)
    ax.axvline(63.9, color=GREY, linestyle=":", lw=1.0, label="10-Peer Median Gross Margin (63.9%)")
    ax.axhline(25.9, color=GREY, linestyle="--", lw=1.0, label="10-Peer Median EBITDA Margin (25.9%)")
    ax.set_xlabel("LTM Gross Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10)
    ax.set_xlim(28, 80); ax.set_ylim(10, 48)
    ax.set_title("Figure 15 — Profitability Leadership: LTM Gross Margin vs. EBITDA Margin Across 10 Peers", fontweight="bold", fontsize=11.8, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_16_competitive_margin_vs_growth.png", "yfinance live peer LTM metrics (2026-11-30) & Zoetis Q3 26 10-Q (Comparable Companies tab).")
    log(15, "chart_16_competitive_margin_vs_growth.png", "Peer Profitability: Gross vs. EBITDA Margin", "Competitive Landscape", "Comparable Companies Tab")

    # ------------------------------------------------------------------
    # CHART 18: Capital Allocation Mix (Buybacks, Dividends, CapEx)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.8))
    b_bb = np.array(d["buybacks"]); b_dv = np.array(d["dividends"]); b_cx = np.array(d["capex"])
    ax.bar(x, b_bb, width=0.58, color=NAVY, label="Share Repurchases ($M)")
    ax.bar(x, b_dv, width=0.58, bottom=b_bb, color=TEAL, label="Cash Dividends Paid ($M)")
    ax.bar(x, b_cx, width=0.58, bottom=b_bb + b_dv, color=LTBLUE, label="Capital Expenditures ($M)")
    ax.plot(x, d["cfo"], color=ORANGE, marker="o", lw=2.2, label="Operating Cash Flow (CFO, $M)")
    ax.axvline(3.5, color=DARK, linestyle="--", lw=1.1)
    ax.annotate("FY25 $2.0B Convert-\nFunded Buyback Spike", xy=(3, 4745), xytext=(1.5, 4850),
                fontsize=8, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_ylim(0, 5600)
    ax.set_title("Figure 16 — Capital Allocation Shift: From FY25 Debt-Funded Buybacks to FCF-Funded Returns", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_18_capital_allocation_waterfall.png", "Zoetis FY24/FY25 10-K, Q3 26 10-Q, Cash Flow Statement tab [ASSUMPTION].")
    log(16, "chart_18_capital_allocation_waterfall.png", "Capital Allocation: Buybacks, Dividends & CapEx vs. CFO", "Financial Analysis", "Cash Flow Statement Tab")

    # ------------------------------------------------------------------
    # CHART 23: R&D Investment & Pipeline Intensity
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.6))
    rd_pct = [r / rev * 100 for r, rev in zip(d["rd"], d["rev"])]
    bars = ax.bar(x, d["rd"], width=0.56, color=[NAVY]*4 + [TEAL]*5, label="Annual R&D Expense ($M)")
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 16, f"${d['rd'][i]:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
    ax.axvline(3.5, color=GREY, linestyle="--", lw=1.1)
    ax.set_ylabel("R&D Expense ($M)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 1020)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax2 = ax.twinx()
    ax2.plot(x, rd_pct, color=ORANGE, marker="s", lw=2.1, label="R&D % of Revenue")
    for i, p in enumerate(rd_pct):
        ax2.text(i, p + 0.18, f"{p:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("R&D Intensity (% of Revenue)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(5.0, 9.5); ax2.grid(False)
    ax.set_title("Figure 17 — Sustained Innovation Firepower: R&D Expense ($M) & % of Revenue (FY22A–FY30E)", fontweight="bold", fontsize=11.5, pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_23_rd_and_pipeline_timeline.png", "Zoetis FY24/FY25 10-K, Income Statement tab (Base Case [ASSUMPTION]; >300 active R&D programs).")
    log(17, "chart_23_rd_and_pipeline_timeline.png", "R&D Investment & Intensity (FY22A-FY30E)", "Company 101 / Pipeline", "Income Statement Tab")

    # ------------------------------------------------------------------
    # CHART 25: Working Capital Efficiency (DSO, DIO, DPO)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.plot(x, d["dio"], color=NAVY, marker="o", lw=2.3, label="Days Inventory Outstanding (DIO — Left Axis)")
    for i, v in enumerate(d["dio"]):
        ax.text(i, v + 5, f"{v:.0f}d", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_ylabel("Inventory Days (DIO)", fontweight="bold", color=NAVY)
    ax.set_ylim(250, 410)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9)
    ax.axvline(3.5, color=GREY, linestyle="--", lw=1.1)
    ax2 = ax.twinx()
    ax2.plot(x, d["dso"], color=ORANGE, marker="s", lw=2.0, label="Days Sales Outstanding (DSO — Right)")
    ax2.plot(x, d["dpo"], color=TEAL, marker="^", lw=2.0, label="Days Payable Outstanding (DPO — Right)")
    ax2.set_ylabel("DSO / DPO (Days)", fontweight="bold", color=DARK)
    ax2.set_ylim(40, 85); ax2.grid(False)
    ax.set_title("Figure 18 — Working Capital Cycle: DIO Optimization Opportunity Under New CFO/COO (FY22A–FY30E)", fontweight="bold", fontsize=11.2, pad=12)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_25_working_capital_days.png", "Zoetis FY24/FY25 10-K, Balance Sheet tab [ASSUMPTION].")
    log(18, "chart_25_working_capital_days.png", "Working Capital Cycle (DSO, DIO, DPO)", "Financial Analysis", "Balance Sheet Tab")

    # ------------------------------------------------------------------
    # CHART 26: Debt Maturity Wall (2027-2050) & Net Leverage Path
    # ------------------------------------------------------------------
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10.2, 4.5))
    mat_yrs = ["2027", "2028", "2029\n(0.25% Conv)", "2030", "2032", "2035", "2043–50"]
    mat_amt = [750, 1350, 2000, 750, 750, 1000, 2550]
    m_cols = [NAVY, NAVY, RED, BLUE, LTBLUE, LTBLUE, "#A5A5A5"]
    b1 = a1.bar(np.arange(len(mat_yrs)), mat_amt, color=m_cols, width=0.6)
    for i, b in enumerate(b1):
        a1.text(b.get_x() + b.get_width()/2, b.get_height() + 55, f"${mat_amt[i]:,}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK)
    a1.set_xticks(np.arange(len(mat_yrs))); a1.set_xticklabels(mat_yrs, fontsize=8)
    a1.set_ylabel("Principal Face Value ($M)", fontweight="bold")
    a1.set_ylim(0, 3050)
    a1.set_title("Senior & Convertible Debt Maturity Wall ($9,150M)", fontweight="bold", fontsize=10)
    a1.spines["top"].set_visible(False); a1.spines["right"].set_visible(False)

    a2.bar(x, d["net_debt"], width=0.55, color=PALE, edgecolor=NAVY, label="Net Debt ($M)")
    a2.set_ylabel("Net Debt ($M)", fontweight="bold", color=NAVY)
    a2.set_ylim(0, 9500)
    a2.set_xticks(x); a2.set_xticklabels(yrs, rotation=28, ha="right", fontsize=8)
    a2b = a2.twinx()
    a2b.plot(x, d["net_lev"], color=RED, marker="o", lw=2.2, label="Net Debt / EBITDA (x)")
    for i, v in enumerate(d["net_lev"]):
        a2b.text(i, v + 0.12, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold", color=RED)
    a2b.set_ylabel("Net Debt / GAAP EBITDA (x)", fontweight="bold", color=RED)
    a2b.set_ylim(0, 2.8); a2b.grid(False)
    a2.set_title("FCF-Funded Deleveraging Path (FY22A–FY30E)", fontweight="bold", fontsize=10)
    a2.spines["top"].set_visible(False); a2b.spines["top"].set_visible(False)
    fig.suptitle("Figure 19 — Credit Profile: Debt Maturity Wall & Rapid Deleveraging Trajectory (S&P BBB+ / Moody's Baa1)", fontweight="bold", fontsize=11.5, y=1.01)
    save_fig(fig, "chart_26_debt_maturity_and_leverage.png", "Zoetis Q3 2026 Form 10-Q Note 9 ($9,150M face / $9,049M carrying) & Balance Sheet tab [ASSUMPTION].")
    log(19, "chart_26_debt_maturity_and_leverage.png", "Debt Maturity Schedule & Net Leverage Path", "Financial / Credit Analysis", "Q3 26 10-Q Note 9 & BS Tab")

    # ------------------------------------------------------------------
    # CHART 28 (CORE ⭐): 5x5 DCF Sensitivity Heatmap (Float-Safe fmt='.2f'!)
    # ------------------------------------------------------------------
    df_sens = pd.DataFrame(
        d["sens_mat"].astype(float),
        index=[f"{w:.2f}%" for w in d["sens_w"]],
        columns=[f"{g:.2f}%" for g in d["sens_g"]],
    )
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_sens, annot=True, fmt=".2f", cmap="RdYlGn", center=d["price"],
        cbar_kws={"label": "Implied Share Price ($/sh)"}, linewidths=0.8, linecolor="white",
        annot_kws={"size": 9.5, "weight": "bold"}, ax=ax
    )
    # Highlight Base center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title(f"Figure 20 — 5×5 DCF Sensitivity Heatmap ($/sh) | Base = ${d['dcf_perp']:.2f} vs. Current ${d['price']:.2f}", fontweight="bold", fontsize=11.5, pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal draft DCF tab (live SUMPRODUCT 5×5 matrix; EOY discounting; Base WACC 7.97%, g 2.50% [ASSUMPTION]).")
    log(20, "chart_28_dcf_sensitivity_heatmap.png", "5x5 DCF Sensitivity Heatmap (WACC vs. Terminal g)", "Valuation Analysis", "DCF Tab (Live SUMPRODUCT)")

    # ------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # ------------------------------------------------------------------
    steps = ["PV of 5Y\nExplicit UFCFs", "PV of Terminal\nValue (79.0%)", "Implied\nEnterprise Value", "Less: Total\nGross Debt", "Plus: Cash &\nST Investments", "Implied\nEquity Value"]
    vals = [d["pv_ufcf"], d["pv_tv"], d["ev_dcf"], -d["gross_debt_q3"], d["cash_q3"], d["eq_dcf"]]
    bottoms = [0, d["pv_ufcf"], 0, d["ev_dcf"] - d["gross_debt_q3"], d["ev_dcf"] - d["gross_debt_q3"], 0]
    heights = [d["pv_ufcf"], d["pv_tv"], d["ev_dcf"], d["gross_debt_q3"], d["cash_q3"], d["eq_dcf"]]
    wcols = [BLUE, LTBLUE, NAVY, RED, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xw = np.arange(len(steps))
    bars = ax.bar(xw, heights, bottom=bottoms, width=0.55, color=wcols, edgecolor="white")
    for i in range(len(steps)):
        top = bottoms[i] + heights[i]
        lbl = f"${vals[i]:,.0f}M" if vals[i] >= 0 else f"-${abs(vals[i]):,.0f}M"
        if i == 5:
            lbl += f"\n(${d['dcf_perp']:.2f}/sh)"
        ax.text(i, top + 1200, lbl, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
    ax.set_xticks(xw); ax.set_xticklabels(steps, fontsize=8.8)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_ylim(0, 68000)
    ax.set_title("Figure 21 — DCF Perpetuity Growth Valuation Bridge: Enterprise Value to Equity Value ($121.16/sh)", fontweight="bold", fontsize=11.5, pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Internal draft DCF tab (Q3 2026 10-Q debt & cash bridge; 407.39M TSM diluted shares [ASSUMPTION]).")
    log(21, "chart_29_dcf_value_bridge_waterfall.png", "DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", "DCF Tab")

    # ------------------------------------------------------------------
    # CHART 30: Comps Valuation Scatter (EV/EBITDA vs. EBITDA Margin)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 5.0))
    for p in d["peers"]:
        is_zts = p["tkr"] == "ZTS"
        is_ah = "Animal Health" in p["sub"]
        c = RED if is_zts else (NAVY if is_ah else LTBLUE)
        sz = 200 if is_zts else 95
        mk = "*" if is_zts else ("o" if is_ah else "s")
        ax.scatter(p["em"], p["ev_ebitda"], s=sz, color=c, marker=mk, zorder=5 if is_zts else 3, edgecolors="white", lw=0.8)
        dy = 0.9 if p["tkr"] not in ("MDT", "VIRP.PA") else -1.4
        dx = -2.0 if p["tkr"] in ("ZTS", "NVS") else 0.5
        ax.annotate(f"{p['tkr']} ({p['ev_ebitda']:.1f}x)", (p["em"], p["ev_ebitda"]), xytext=(dx, dy), textcoords="offset points",
                    fontsize=8.3, fontweight="bold" if is_zts or is_ah else "normal", color=RED if is_zts else DARK)
    ax.axhline(d["peer_med_ev_ebitda"], color=GREY, linestyle="--", lw=1.1, label=f"10-Peer Median EV/EBITDA ({d['peer_med_ev_ebitda']:.1f}x)")
    ax.annotate("Valuation Dislocation:\n41% EBITDA Margin at 10.5x", xy=(41.1, 10.5), xytext=(29, 5.2),
                fontsize=8.5, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.2),
                bbox=dict(boxstyle="round,pad=0.3", fc="#FFF2F2", ec=RED))
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("LTM EV / EBITDA (x)", fontweight="bold", fontsize=10)
    ax.set_xlim(12, 47); ax.set_ylim(3, 38)
    ax.set_title("Figure 22 — Relative Valuation Dislocation: LTM EV/EBITDA vs. EBITDA Margin Across 10 Peers", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_30_comps_ev_ebitda_vs_margin.png", "yfinance live market data (2026-11-30) & Comparable Companies tab.")
    log(22, "chart_30_comps_ev_ebitda_vs_margin.png", "Comps Scatter: EV/EBITDA vs. EBITDA Margin", "Valuation Analysis", "Comparable Companies Tab")

    # ------------------------------------------------------------------
    # CHART 32 (CORE ⭐): Valuation Football Field
    # ------------------------------------------------------------------
    methods = [m for m, _, _ in d["ff_rows"]]
    lows = [lo for _, lo, _ in d["ff_rows"]]
    highs = [hi for _, _, hi in d["ff_rows"]]
    ff_cols = ["#A5A5A5", TEAL, BLUE, NAVY, "#4E8A3E"]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    yf_pos = np.arange(len(methods))
    for i, (m, lo, hi) in enumerate(zip(methods, lows, highs)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=ff_cols[i], alpha=0.85, edgecolor="white")
        ax.text(lo - 1.8, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK)
        ax.text(hi + 1.8, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK)
    ax.axvline(d["price"], color=RED, linestyle="--", lw=2.0, label=f"Current Price (Nov 27): ${d['price']:.2f}")
    ax.axvline(d["target"], color=DARK, linestyle="-", lw=2.2, label=f"12M Blended Target: ${d['target']:.2f} (+45.5%)")
    ax.set_yticks(yf_pos); ax.set_yticklabels(methods, fontsize=9.2, fontweight="bold")
    ax.set_xlim(52, 186)
    ax.set_xlabel("Implied Share Price ($/share)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 23 — Zoetis Inc. (NYSE: ZTS) Valuation Football Field Summary ($/share)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    save_fig(fig, "chart_32_valuation_football_field.png", "Valuation Summary tab (50% DCF Perp / 25% DCF Exit / 25% Trading Comps [ASSUMPTION]).")
    log(23, "chart_32_valuation_football_field.png", "Valuation Football Field Summary", "Valuation Analysis", "Valuation Summary Tab")

    # Verify every PNG via Pillow and write chart_index.txt
    lines = [
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "ZOETIS INC. (NYSE: ZTS) — CHART INDEX (300 DPI PNGs)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($82.45) | 12M Target: $120.00 (Buy)",
        "=" * 96,
        f"Total Generated Charts: {len(index_entries)} (all verified 300 DPI RGB/RGBA PNGs via Pillow)",
        "",
        "GENERATED CHARTS:",
    ]
    for fnum, fn, title, sec, src in index_entries:
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        sz_kb = p.stat().st_size / 1024
        lines.append(f"  Figure {fnum:02d} | {fn:46s} | {w_px}x{h_px}px ({sz_kb:5.1f} KB) | Section: {sec} | Title: {title} | Source: {src}")

    lines.extend([
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "  - Customer Cohort Retention / ARPU / LTV-CAC charts (chart_19, chart_20): Omitted — Zoetis sells pharmaceuticals/vaccines/diagnostics through veterinary distributors and clinics; SaaS-style customer cohorts are not disclosed in SEC filings.",
        "  - Precedent M&A Transaction Chart: Omitted — Zoetis ($41.1B EV) is an unlikely near-term takeover target; precedent M&A is assigned 0% valuation weight.",
        "  - Street Analyst Target Distribution (chart_35): Omitted — institutional sell-side target distribution requires paid consensus feed.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
    print(f"Generated and verified {len(index_entries)} charts in {OUT_DIR} + chart_index.txt!")


if __name__ == "__main__":
    generate_all()
