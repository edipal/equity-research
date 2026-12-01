#!/usr/bin/env python3
"""
Task 4: Generate 20 institutional-grade 300 DPI PNG charts for Lockheed Martin (NYSE: LMT)
strictly from the LibreOffice-recalculated Excel model and verified market CSVs.
"""

from __future__ import annotations

from pathlib import Path
import warnings
warnings.filterwarnings("ignore")

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/LMT")
MODEL_PATH = BASE / "models" / "LMT_Financial_Model_2026-11-30.xlsx"
DATA_DIR = BASE / "data"
OUT_DIR = BASE / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Color Palette (Navy / Slate / Steel / Accent Gold / Muted Red)
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
ICE = "#9DC3E6"
GOLD = "#C55A11"
AMBER = "#ED7D31"
TEAL = "#2F8F83"
SLATE = "#595959"
GRAY = "#A6A6A6"
RED = "#C00000"
GREEN = "#38761D"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Calibri", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.alpha": 0.8,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def save_fig(fig, fname: str, source: str) -> Path:
    fig.text(0.01, 0.01, f"Source: {source}", fontsize=7.5, color="#555555", style="italic")
    fig.tight_layout(rect=[0, 0.035, 1, 0.98])
    p = OUT_DIR / fname
    fig.savefig(p, dpi=300, facecolor="white")
    plt.close(fig)
    return p


def load_model_data():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns: FY22A(2), FY23A(3), FY24A(4), FY25A(5), FY26E(7), FY27E(8), FY28E(9), FY29E(10), FY30E(11)
    yr_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    yr_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    def row_vals(ws, r, cols=yr_cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    d = {
        "yrs": yr_lbls,
        "rev_total": row_vals(ws_is, 8),
        "rev_growth": [None] + [float(ws_is.cell(9, c).value or 0.0) * 100 for c in yr_cols[1:]],
        "aero_rev": row_vals(ws_rev, 6),
        "mfc_rev": row_vals(ws_rev, 9),
        "rms_rev": row_vals(ws_rev, 12),
        "spc_rev": row_vals(ws_rev, 15),
        "aero_om": [v * 100 for v in row_vals(ws_rev, 23)],
        "mfc_om": [v * 100 for v in row_vals(ws_rev, 25)],
        "rms_om": [v * 100 for v in row_vals(ws_rev, 27)],
        "spc_om": [v * 100 for v in row_vals(ws_rev, 29)],
        "seg_op": row_vals(ws_rev, 30),
        "seg_om": [v * 100 for v in row_vals(ws_rev, 31)],
        "geo_us": row_vals(ws_rev, 34),
        "geo_eu": row_vals(ws_rev, 35),
        "geo_ap": row_vals(ws_rev, 36),
        "geo_me": row_vals(ws_rev, 37),
        "geo_oth": row_vals(ws_rev, 38),
        "intl_pct": [v * 100 for v in row_vals(ws_rev, 41)],
        "bl_cols": ["FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        "bl_aero": row_vals(ws_rev, 48, [3, 4, 5, 6, 7, 8, 9, 10, 11]),
        "bl_mfc": row_vals(ws_rev, 49, [3, 4, 5, 6, 7, 8, 9, 10, 11]),
        "bl_rms": row_vals(ws_rev, 50, [3, 4, 5, 6, 7, 8, 9, 10, 11]),
        "bl_spc": row_vals(ws_rev, 51, [3, 4, 5, 6, 7, 8, 9, 10, 11]),
        "bl_tot": row_vals(ws_rev, 52, [3, 4, 5, 6, 7, 8, 9, 10, 11]),
        "gp_m": [v * 100 for v in row_vals(ws_is, 12)],
        "ebit": row_vals(ws_is, 14),
        "ebit_m": [v * 100 for v in row_vals(ws_is, 15)],
        "ebitda": row_vals(ws_is, 38),
        "ebitda_m": [v * 100 for v in row_vals(ws_is, 39)],
        "ni_m": [v * 100 for v in row_vals(ws_is, 23)],
        "eps": row_vals(ws_is, 27),
        "fascas": row_vals(ws_is, 31),
        "intang": row_vals(ws_is, 32),
        "impair": row_vals(ws_is, 33),
        "oth_un": row_vals(ws_is, 34),
        "cfo": row_vals(ws_cf, 14),
        "capex": [-v for v in row_vals(ws_cf, 19)],
        "acq": [-v for v in row_vals(ws_cf, 20)],
        "fcf": row_vals(ws_cf, 35),
        "buybacks": [-v for v in row_vals(ws_cf, 26)],
        "divs": [-v for v in row_vals(ws_cf, 27)],
        "cash": row_vals(ws_bs, 6),
        "gross_debt": row_vals(ws_bs, 40),
        "net_debt": row_vals(ws_bs, 41),
        "nd_ebitda": row_vals(ws_bs, 43),
        "wc_lbls": ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        "ca": row_vals(ws_bs, 8, list(range(2, 12))),
        "cl": row_vals(ws_bs, 23, list(range(2, 12))),
        "nwc": row_vals(ws_bs, 44, list(range(2, 12))),
        # DCF & Sensitivities
        "cur_price": float(ws_dcf.cell(6, 3).value),
        "target_price": float(ws_val.cell(8, 2).value),
        "wacc": float(ws_dcf.cell(14, 3).value),
        "term_g": float(ws_dcf.cell(15, 3).value),
        "pv_ufcf": float(ws_dcf.cell(38, 3).value),
        "pv_tv": float(ws_dcf.cell(41, 3).value),
        "imp_ev": float(ws_dcf.cell(42, 3).value),
        "b_debt": float(ws_dcf.cell(9, 3).value),
        "b_cash": float(ws_dcf.cell(12, 3).value),
        "imp_eq": float(ws_dcf.cell(48, 3).value),
        "dcf_price": float(ws_dcf.cell(50, 3).value),
        "sens_w": [float(ws_dcf.cell(r, 2).value) * 100 for r in range(55, 60)],
        "sens_g": [float(ws_dcf.cell(54, c).value) * 100 for c in range(3, 8)],
        "sens_mat": [[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(55, 60)],
        # Football Field
        "ff_rows": [
            (ws_val.cell(r, 1).value, float(ws_val.cell(r, 2).value), float(ws_val.cell(r, 3).value), float(ws_val.cell(r, 4).value))
            for r in range(14, 21)
        ],
        # Comps
        "peers": [],
    }
    for r in list(range(6, 13)) + [20]:
        name = ws_comp.cell(r, 1).value
        tk = name.split("(")[1].split(")")[0].split(" ")[0]
        d["peers"].append({
            "ticker": tk,
            "name": name,
            "ebitda_m": float(ws_comp.cell(r, 8).value) * 100,
            "ev_eb_27": float(ws_comp.cell(r, 12).value),
            "fwd_pe": float(ws_comp.cell(r, 13).value),
        })
    d["peer_med_ev_eb"] = float(ws_comp.cell(16, 12).value)
    d["peer_med_pe"] = float(ws_comp.cell(16, 13).value)
    return d


def build_all_charts():
    d = load_model_data()
    index_lines = [
        "LOCKHEED MARTIN CORPORATION (NYSE: LMT) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Data as of 2026-11-27 Close | All PNGs 300 DPI",
        "=" * 92,
        "",
    ]
    def log(num, fname, title, note=""):
        index_lines.append(f"Figure {num:2d} | {fname:48s} | {title}" + (f" [{note}]" if note else ""))

    # 1. Chart 01: Stock Performance (24M Indexed vs S&P 500 & ITA)
    lmt = pd.read_csv(DATA_DIR / "lmt_price_history.csv", parse_dates=["Date"])
    sp = pd.read_csv(DATA_DIR / "sp500_price_history.csv", parse_dates=["Date"])
    ita = pd.read_csv(DATA_DIR / "ita_price_history.csv", parse_dates=["Date"])
    for df in (lmt, sp, ita):
        df["TradeDate"] = pd.to_datetime(df["Date"], utc=True).dt.tz_convert("America/New_York").dt.normalize().dt.tz_localize(None)
    m = lmt[["TradeDate", "Close"]].rename(columns={"Close": "LMT"}).merge(
        sp[["TradeDate", "Close"]].rename(columns={"Close": "SP500"}), on="TradeDate"
    ).merge(
        ita[["TradeDate", "Close"]].rename(columns={"Close": "ITA"}), on="TradeDate"
    )
    m = m[(m["TradeDate"] >= "2024-11-27") & (m["TradeDate"] <= "2026-11-27")].sort_values("TradeDate")
    for col in ("LMT", "SP500", "ITA"):
        m[col + "_idx"] = m[col] / m[col].iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(7.0, 4.3), gridspec_kw={"height_ratios": [3, 1.45]}, sharex=True)
    ax1.plot(m["TradeDate"], m["LMT"], color=NAVY, lw=2.0, label=f"LMT Close (${d['cur_price']:.2f})")
    ax1.axhline(d["target_price"], color=GOLD, ls="--", lw=1.4, label=f"12M Target (${d['target_price']:.0f}, HOLD)")
    ax1.fill_between(m["TradeDate"], 437.25, 692.00, color=ICE, alpha=0.14, label="52W Range ($437–$692)")
    ax1.set_title("LMT 24-Month Stock Price & Relative Performance", fontsize=10.5, fontweight="bold", color=NAVY, pad=6)
    ax1.set_ylabel("LMT Price ($/sh)", fontsize=8.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", fontsize=7.5, frameon=True)

    ax2.plot(m["TradeDate"], m["LMT_idx"], color=NAVY, lw=1.6, label=f"LMT ({m['LMT_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(m["TradeDate"], m["SP500_idx"], color=SLATE, lw=1.2, ls="--", label=f"S&P 500 ({m['SP500_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(m["TradeDate"], m["ITA_idx"], color=TEAL, lw=1.2, ls=":", label=f"ITA ({m['ITA_idx'].iloc[-1]-100:+.1f}%)")
    ax2.set_ylabel("Indexed (100)", fontsize=8.0, fontweight="bold")
    ax2.legend(loc="upper left", fontsize=7.0, ncol=3, frameon=True)
    ax2.tick_params(axis="x", labelsize=7.5)
    save_fig(fig, "chart_01_stock_performance.png", "Yahoo Finance daily closes (2024-11-27 to 2026-11-27); draft 12M target ($664).")
    log(1, "chart_01_stock_performance.png", "LMT 24-Month Stock Price & Relative Performance vs. S&P 500 and ITA ETF", "Page 1 Tear Sheet")

    # 2. Chart 02: Consolidated Revenue & YoY Growth
    fig, ax1 = plt.subplots(figsize=(7.5, 4.2))
    x = np.arange(len(d["yrs"]))
    colors = [NAVY]*4 + [LTBLUE]*5
    bars = ax1.bar(x, [v/1000 for v in d["rev_total"]], color=colors, width=0.58, edgecolor="white")
    for b, v in zip(bars, d["rev_total"]):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+1.4, f"${v/1000:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["yrs"], fontsize=8.5)
    ax1.set_ylabel("Consolidated Revenue ($B)", fontsize=9, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 120)
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    ax1.text(3.6, 112, "Estimates [ASSUMPTION] →", fontsize=7.8, color=SLATE, style="italic")

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x[1:], d["rev_growth"][1:], color=GOLD, marker="o", lw=2.0, markersize=5, label="YoY Growth %")
    for xi, gv in zip(x[1:], d["rev_growth"][1:]):
        ax2.text(xi, gv+0.55, f"{gv:.1f}%", ha="center", va="bottom", fontsize=7.5, color=GOLD, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9, fontweight="bold", color=GOLD)
    ax2.set_ylim(0, 13)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    save_fig(fig, "chart_02_revenue_and_growth.png", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    log(2, "chart_02_revenue_and_growth.png", "Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)")

    # 3. Chart 03 (CORE PRIORITY): Revenue by Segment Stacked Area
    fig, ax = plt.subplots(figsize=(7.5, 4.3))
    y_aero = np.array(d["aero_rev"]) / 1000
    y_mfc = np.array(d["mfc_rev"]) / 1000
    y_rms = np.array(d["rms_rev"]) / 1000
    y_spc = np.array(d["spc_rev"]) / 1000
    ax.stackplot(
        x, y_aero, y_mfc, y_rms, y_spc,
        labels=["Aeronautics (F-35/C-130/F-16)", "Missiles & Fire Control (MFC)", "Rotary & Mission Systems (RMS)", "Space"],
        colors=[NAVY, GOLD, BLUE, TEAL], alpha=0.88,
    )
    ax.axvline(3.5, color="white", ls="--", lw=1.4)
    ax.text(3.6, 98, "Forecast [ASSUMPTION]", fontsize=8, color=NAVY, fontweight="bold")
    for xi, tot in zip(x, np.array(d["rev_total"])/1000):
        ax.text(xi, tot+2.0, f"${tot:.1f}B", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(d["yrs"], fontsize=8.5)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 118)
    ax.set_title("Revenue by Business Segment — MFC Mix Expands 19% to 28% (FY2022A–FY2030E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8, frameon=True)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "LMT FY2024/FY2025 10-K Note 3, Q3 2026 10-Q Note 4, internal draft model [ASSUMPTION].")
    log(3, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Business Segment Stacked Area (FY2022A–FY2030E)", "CORE PRIORITY")

    # 4. Chart 04 (CORE PRIORITY): Revenue by Geography Stacked Bar + International %
    fig, ax1 = plt.subplots(figsize=(7.5, 4.3))
    g_us = np.array(d["geo_us"]) / 1000
    g_eu = np.array(d["geo_eu"]) / 1000
    g_ap = np.array(d["geo_ap"]) / 1000
    g_me = np.array(d["geo_me"]) / 1000
    g_ot = np.array(d["geo_oth"]) / 1000
    w = 0.56
    ax1.bar(x, g_us, width=w, color=NAVY, label="United States")
    ax1.bar(x, g_eu, width=w, bottom=g_us, color=BLUE, label="Europe (NATO)")
    ax1.bar(x, g_ap, width=w, bottom=g_us+g_eu, color=TEAL, label="Asia Pacific")
    ax1.bar(x, g_me, width=w, bottom=g_us+g_eu+g_ap, color=AMBER, label="Middle East")
    ax1.bar(x, g_ot, width=w, bottom=g_us+g_eu+g_ap+g_me, color=GRAY, label="Other Intl")
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["yrs"], fontsize=8.5)
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=9, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 120)
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.1)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, d["intl_pct"], color=GOLD, marker="s", lw=2.0, markersize=5, label="International %")
    for xi, pv in zip(x, d["intl_pct"]):
        ax2.text(xi, pv+0.9, f"{pv:.1f}%", ha="center", fontsize=7.3, fontweight="bold", color=GOLD)
    ax2.set_ylabel("International % of Total Sales", fontsize=9, fontweight="bold", color=GOLD)
    ax2.set_ylim(18, 42)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Revenue by Geographic Region & International Share Expansion (FY2022A–FY2030E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=7.3, ncol=3, frameon=True)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "LMT FY2024/FY2025 10-K Note 3 Disaggregation of Sales, internal draft model [ASSUMPTION].")
    log(4, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geographic Region & International Mix (FY2022A–FY2030E)", "CORE PRIORITY")

    # 5. Chart 05: Segment Backlog Surge ($292.0B Q3 2026 Record!)
    fig, ax = plt.subplots(figsize=(7.5, 4.3))
    xb = np.arange(len(d["bl_cols"]))
    ba = np.array(d["bl_aero"]) / 1000
    bm = np.array(d["bl_mfc"]) / 1000
    br = np.array(d["bl_rms"]) / 1000
    bs = np.array(d["bl_spc"]) / 1000
    ax.bar(xb, ba, width=0.58, color=NAVY, label="Aeronautics")
    ax.bar(xb, bm, width=0.58, bottom=ba, color=GOLD, label="MFC ($142.5B at Q3 26A!)")
    ax.bar(xb, br, width=0.58, bottom=ba+bm, color=BLUE, label="RMS")
    ax.bar(xb, bs, width=0.58, bottom=ba+bm+br, color=TEAL, label="Space")
    for xi, tot in zip(xb, np.array(d["bl_tot"])/1000):
        ax.text(xi, tot+5, f"${tot:.0f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.annotate("$52.5B PAC-3 MSE\n7-Yr Award in Q3 26", xy=(3, 292), xytext=(0.7, 298),
                arrowprops=dict(arrowstyle="->", color=GOLD, lw=1.5), fontsize=8, fontweight="bold", color=GOLD)
    ax.set_xticks(xb)
    ax.set_xticklabels(d["bl_cols"], fontsize=8.5)
    ax.set_ylabel("Ending Backlog ($ Billions)", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 345)
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    ax.set_title("Record Backlog Expansion by Segment — MFC Triples to $142.5B (FY2023A–FY2030E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=7.8, ncol=2, frameon=True)
    save_fig(fig, "chart_05_segment_backlog_surge.png", "LMT FY2025 10-K, Q3 2026 Earnings Release p. 17, internal draft model [ASSUMPTION].")
    log(5, "chart_05_segment_backlog_surge.png", "Record Backlog Expansion by Segment (FY2023A–Q3 2026A–FY2030E)")

    # 6. Chart 06: Segment Operating Margins
    fig, ax = plt.subplots(figsize=(7.5, 4.2))
    ax.plot(x, d["mfc_om"], color=GOLD, marker="o", lw=2.2, label="MFC (14.1%–14.7%)")
    ax.plot(x, d["rms_om"], color=BLUE, marker="s", lw=2.0, label="RMS (10.8%–11.6%)")
    ax.plot(x, d["spc_om"], color=TEAL, marker="^", lw=1.8, label="Space (9.5%–10.2%)")
    ax.plot(x, d["aero_om"], color=NAVY, marker="D", lw=2.0, label="Aeronautics (9.1%–10.1%)")
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    ax.annotate("FY24 MFC\n-$1.4B Loss", xy=(2, 3.3), xytext=(1.3, 4.6), arrowprops=dict(arrowstyle="->", color=RED), fontsize=7.5, color=RED, fontweight="bold")
    ax.annotate("FY25 Aero/RMS\n-$1.6B Reset", xy=(3, 6.9), xytext=(2.05, 5.2), arrowprops=dict(arrowstyle="->", color=RED), fontsize=7.5, color=RED, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(d["yrs"], fontsize=8.5)
    ax.set_ylabel("Segment Operating Margin (%)", fontsize=9, fontweight="bold")
    ax.set_ylim(2, 17)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Business Segment Operating Margins — Clean Post-Reset Recovery (FY2022A–FY2030E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8, ncol=2, frameon=True)
    save_fig(fig, "chart_06_segment_operating_margins.png", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    log(6, "chart_06_segment_operating_margins.png", "Business Segment Operating Margin Trajectory (FY2022A–FY2030E)")

    # 7. Chart 07: Segment OP to Consolidated GAAP EBIT Bridge (FY25A vs FY26E vs FY30E)
    fig, ax = plt.subplots(figsize=(7.5, 4.2))
    cats = ["Segment OP", "FAS/CAS Op. Adj.", "Intang. Amort.", "Other Unalloc./Imp.", "GAAP EBIT"]
    y25 = [d["seg_op"][3], d["fascas"][3], d["intang"][3], d["impair"][3]+d["oth_un"][3], d["ebit"][3]]
    y26 = [d["seg_op"][4], d["fascas"][4], d["intang"][4], d["impair"][4]+d["oth_un"][4], d["ebit"][4]]
    y30 = [d["seg_op"][8], d["fascas"][8], d["intang"][8], d["impair"][8]+d["oth_un"][8], d["ebit"][8]]
    xc = np.arange(len(cats))
    bw = 0.25
    ax.bar(xc - bw, [v/1000 for v in y25], width=bw, color=GRAY, label="FY2025A")
    ax.bar(xc, [v/1000 for v in y26], width=bw, color=BLUE, label="FY2026E")
    ax.bar(xc + bw, [v/1000 for v in y30], width=bw, color=NAVY, label="FY2030E")
    ax.axhline(0, color="black", lw=0.8)
    for arr, off in [(y25, -bw), (y26, 0), (y30, bw)]:
        for xi, v in zip(xc, arr):
            va = "bottom" if v >= 0 else "top"
            dy = 0.25 if v >= 0 else -0.25
            ax.text(xi+off, v/1000+dy, f"${v/1000:.1f}B", ha="center", va=va, fontsize=6.8, fontweight="bold")
    ax.set_xticks(xc)
    ax.set_xticklabels(cats, fontsize=8.5)
    ax.set_ylabel("Operating Profit Component ($B)", fontsize=9, fontweight="bold")
    ax.set_ylim(-2.2, 14.5)
    ax.set_title("Defense Accounting Bridge: Segment OP to Consolidated GAAP EBIT", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper center", ncol=3, fontsize=8, frameon=True)
    save_fig(fig, "chart_07_fas_cas_ebit_bridge.png", "LMT FY2025 10-K, Q3 2026 Earnings Release, internal draft model [ASSUMPTION].")
    log(7, "chart_07_fas_cas_ebit_bridge.png", "Segment OP to Consolidated GAAP EBIT Reconciliation Bridge (FAS/CAS & Unallocated)")

    # 8. Chart 08: Consolidated Profitability Margins
    fig, ax = plt.subplots(figsize=(7.5, 4.1))
    ax.plot(x, d["ebitda_m"], color=NAVY, marker="o", lw=2.2, label="GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x, d["ebit_m"], color=BLUE, marker="s", lw=2.0, label="GAAP Operating (EBIT) Margin")
    ax.plot(x, d["gp_m"], color=TEAL, marker="^", lw=1.6, ls="--", label="GAAP Gross Margin")
    ax.plot(x, d["ni_m"], color=GOLD, marker="D", lw=2.0, label="GAAP Net Margin")
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    for xi in (0, 3, 4, 8):
        ax.text(xi, d["ebitda_m"][xi]+0.4, f"{d['ebitda_m'][xi]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
        ax.text(xi, d["ni_m"][xi]-0.8, f"{d['ni_m'][xi]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=GOLD)
    ax.set_xticks(x)
    ax.set_xticklabels(d["yrs"], fontsize=8.5)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=9, fontweight="bold")
    ax.set_ylim(5, 17.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Consolidated GAAP Profitability Margins (FY2022A–FY2030E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=7.8, ncol=2, frameon=True)
    save_fig(fig, "chart_08_gross_ebit_ebitda_margins.png", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    log(8, "chart_08_gross_ebit_ebitda_margins.png", "Consolidated GAAP Gross, EBIT, EBITDA & Net Margins (FY2022A–FY2030E)")

    # 9. Chart 09: Diluted EPS Trajectory
    fig, ax = plt.subplots(figsize=(7.5, 4.1))
    cols_e = [NAVY]*4 + [BLUE]*5
    bars = ax.bar(x, d["eps"], width=0.56, color=cols_e)
    for b, v in zip(bars, d["eps"]):
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.8, f"${v:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.axhspan(30.35, 30.75, xmin=0.44, xmax=0.56, color=GOLD, alpha=0.35, label="FY26E Guidance ($30.35–$30.75)")
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(d["yrs"], fontsize=8.5)
    ax.set_ylabel("GAAP Diluted EPS ($/share)", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 50)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("GAAP Diluted EPS Trajectory — 14.9% FY25A–FY30E CAGR (Base Case)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8, frameon=True)
    save_fig(fig, "chart_09_diluted_eps_trajectory.png", "LMT FY2024/FY2025 10-K, Q3 2026 Earnings Release guidance, internal draft model [ASSUMPTION].")
    log(9, "chart_09_diluted_eps_trajectory.png", "GAAP Diluted EPS Trajectory vs. FY26E Guidance (FY2022A–FY2030E)")

    # 10. Chart 10: CFO, CapEx & Free Cash Flow
    fig, ax = plt.subplots(figsize=(7.5, 4.2))
    bw = 0.27
    ax.bar(x - bw, [v/1000 for v in d["cfo"]], width=bw, color=NAVY, label="Cash Flow from Ops (CFO)")
    ax.bar(x, [v/1000 for v in d["capex"]], width=bw, color=GOLD, label="Capital Expenditures (CapEx)")
    ax.bar(x + bw, [v/1000 for v in d["fcf"]], width=bw, color=TEAL, label="Levered Free Cash Flow (FCF)")
    for xi, fv in zip(x, d["fcf"]):
        ax.text(xi + bw, fv/1000 + 0.3, f"${fv/1000:.1f}B", ha="center", fontsize=7.2, fontweight="bold", color=TEAL)
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(d["yrs"], fontsize=8.5)
    ax.set_ylabel("Cash Flow ($ Billions)", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 14.5)
    ax.set_title("Operating Cash Flow, Munitions CapEx Surge & Free Cash Flow (FY2022A–FY2030E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8, ncol=3, frameon=True)
    save_fig(fig, "chart_10_cfo_capex_fcf.png", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    log(10, "chart_10_cfo_capex_fcf.png", "CFO, CapEx Surge & Levered Free Cash Flow (FY2022A–FY2030E)")

    # 11. Chart 11: Capital Allocation Shift Under EO 14372
    fig, ax = plt.subplots(figsize=(7.5, 4.3))
    c_cap = np.array(d["capex"]) / 1000
    c_div = np.array(d["divs"]) / 1000
    c_bb = np.array(d["buybacks"]) / 1000
    c_acq = np.array(d["acq"]) / 1000
    ax.bar(x, c_cap, width=0.56, color=NAVY, label="Capital Expenditures")
    ax.bar(x, c_div, width=0.56, bottom=c_cap, color=TEAL, label="Cash Dividends (24Y Growth)")
    ax.bar(x, c_bb, width=0.56, bottom=c_cap+c_div, color=LTBLUE, label="Share Repurchases ($0 FY26-27E)")
    ax.bar(x, c_acq, width=0.56, bottom=c_cap+c_div+c_bb, color=GOLD, label="M&A ($3.45B Ultra Maritime FY26E)")
    ax.annotate("EO 14372 Pivot:\n$0 Buybacks, +33% CapEx,\n$3.45B Ultra Maritime", xy=(4, 8.9), xytext=(5.0, 11.2),
                arrowprops=dict(arrowstyle="->", color=GOLD, lw=1.4), fontsize=7.6, fontweight="bold", color=GOLD)
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(d["yrs"], fontsize=8.5)
    ax.set_ylabel("Capital Deployed ($ Billions)", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 14.5)
    ax.set_title("Capital Allocation Regime Shift Under Executive Order 14372 (FY2022A–FY2030E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=7.5, ncol=2, frameon=True)
    save_fig(fig, "chart_11_capital_allocation_eo14372.png", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q Note 13, Executive Order 14372, internal draft model [ASSUMPTION].")
    log(11, "chart_11_capital_allocation_eo14372.png", "Capital Allocation Shift Under EO 14372: CapEx, Dividends, Buybacks & M&A")

    # 12. Chart 12: Balance Sheet Leverage & Net Debt / EBITDA
    fig, ax1 = plt.subplots(figsize=(7.5, 4.1))
    bw = 0.34
    ax1.bar(x - bw/2, [v/1000 for v in d["gross_debt"]], width=bw, color=NAVY, label="Gross Debt ($B)")
    ax1.bar(x + bw/2, [v/1000 for v in d["cash"]], width=bw, color=TEAL, label="Cash & Equivalents ($B)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["yrs"], fontsize=8.5)
    ax1.set_ylabel("Debt & Cash ($ Billions)", fontsize=9, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 27)
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.1)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, d["nd_ebitda"], color=GOLD, marker="o", lw=2.2, label="Net Debt / EBITDA (x)")
    for xi, lv in zip(x, d["nd_ebitda"]):
        ax2.text(xi, lv+0.12, f"{lv:.2f}x", ha="center", fontsize=7.5, fontweight="bold", color=GOLD)
    ax2.set_ylabel("Net Debt / EBITDA (x)", fontsize=9, fontweight="bold", color=GOLD)
    ax2.set_ylim(0, 2.8)
    ax1.set_title("Balance Sheet De-Leveraging & Cash Build (FY2022A–FY2030E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", fontsize=7.8, ncol=3, frameon=True)
    save_fig(fig, "chart_12_balance_sheet_leverage.png", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    log(12, "chart_12_balance_sheet_leverage.png", "Gross Debt, Cash Balance & Net Debt / EBITDA Leverage (FY2022A–FY2030E)")

    # 13. Chart 13: Defense Working Capital — Contract Assets vs Contract Liabilities
    fig, ax = plt.subplots(figsize=(7.5, 4.1))
    xw = np.arange(len(d["wc_lbls"]))
    bw = 0.36
    ax.bar(xw - bw/2, [v/1000 for v in d["ca"]], width=bw, color=NAVY, label="Contract Assets (Unbilled)")
    ax.bar(xw + bw/2, [v/1000 for v in d["cl"]], width=bw, color=LTBLUE, label="Contract Liabilities (Advances)")
    ax.annotate("Q3 26 Spike ($16.9B)\nF-35 Lot 20 Funding Gap", xy=(4 - bw/2, 16.9), xytext=(1.2, 19.3),
                arrowprops=dict(arrowstyle="->", color=GOLD, lw=1.4), fontsize=7.6, fontweight="bold", color=GOLD)
    ax.axvline(4.5, color=SLATE, ls=":", lw=1.1)
    ax.set_xticks(xw)
    ax.set_xticklabels(d["wc_lbls"], fontsize=8)
    ax.set_ylabel("Balance Sheet Value ($ Billions)", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 22.5)
    ax.set_title("Defense Working Capital: Contract Assets vs. Customer Advances (FY22A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8, frameon=True)
    save_fig(fig, "chart_13_working_capital_contract_assets.png", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q Note 5, internal draft model [ASSUMPTION].")
    log(13, "chart_13_working_capital_contract_assets.png", "Contract Assets vs. Contract Liabilities Working Capital Dynamics")

    # 14. Chart 14: FY2025A Revenue Disaggregation (3-Panel Pie/Donut)
    fig, axes = plt.subplots(1, 3, figsize=(8.0, 3.3))
    panels = [
        ("Products vs. Services", [62654, 12394], ["Products\n83.5%", "Services\n16.5%"], [NAVY, LTBLUE]),
        ("Contract Structure", [45200, 29848], ["Fixed-Price\n60.2%", "Cost-Reimb.\n39.8%"], [GOLD, BLUE]),
        ("Customer Category", [53412, 21343, 293], ["U.S. Gov't\n71.2%", "International\n28.4%", "U.S. Comm.\n0.4%"], [NAVY, TEAL, GRAY]),
    ]
    for ax, (ttl, vals, lbls, cols) in zip(axes, panels):
        ax.pie(vals, labels=lbls, colors=cols, startangle=90, wedgeprops=dict(width=0.45, edgecolor="white"), textprops={"fontsize": 7.5, "fontweight": "bold"})
        ax.set_title(ttl, fontsize=9, fontweight="bold", color=NAVY, pad=4)
    fig.suptitle("FY2025A Consolidated Revenue Disaggregation ($75.05B Total)", fontsize=11, fontweight="bold", color=NAVY, y=0.98)
    save_fig(fig, "chart_14_contract_type_product_mix.png", "LMT FY2025 Form 10-K Note 3 Disaggregation of Sales (filed 2026-01-29).")
    log(14, "chart_14_contract_type_product_mix.png", "FY2025A Revenue Disaggregation by Offering, Contract Type & Customer")

    # 15. Chart 15: Bear / Base / Bull Revenue & Diluted EPS Comparison
    fc_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xf = np.arange(5)
    rev_bear = [79.52, 82.39, 84.89, 87.39, 89.79]
    rev_base = [v/1000 for v in d["rev_total"][4:]]
    rev_bull = [82.24, 90.25, 98.01, 105.73, 113.22]
    eps_bear = [28.32, 27.57, 28.24, 29.00, 30.08]
    eps_base = d["eps"][4:]
    eps_bull = [32.22, 37.48, 43.12, 48.89, 55.01]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.0, 3.8))
    ax1.plot(xf, rev_bull, color=TEAL, marker="^", lw=2.0, label="Bull ($818, 8.6% CAGR)")
    ax1.plot(xf, rev_base, color=NAVY, marker="o", lw=2.4, label="Base ($664, 6.5% CAGR)")
    ax1.plot(xf, rev_bear, color=RED, marker="v", lw=2.0, ls="--", label="Bear ($500, 3.7% CAGR)")
    ax1.fill_between(xf, rev_bear, rev_bull, color=ICE, alpha=0.22)
    ax1.set_xticks(xf)
    ax1.set_xticklabels(fc_yrs, fontsize=8.5)
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=8.5, fontweight="bold")
    ax1.set_title("Revenue Scenarios (FY26E–FY30E)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=7.2, frameon=True)

    ax2.plot(xf, eps_bull, color=TEAL, marker="^", lw=2.0, label="Bull (FY30E $55.01)")
    ax2.plot(xf, eps_base, color=NAVY, marker="o", lw=2.4, label="Base (FY30E $43.04)")
    ax2.plot(xf, eps_bear, color=RED, marker="v", lw=2.0, ls="--", label="Bear (FY30E $30.08)")
    ax2.fill_between(xf, eps_bear, eps_bull, color=ICE, alpha=0.22)
    ax2.set_xticks(xf)
    ax2.set_xticklabels(fc_yrs, fontsize=8.5)
    ax2.set_ylabel("GAAP Diluted EPS ($/sh)", fontsize=8.5, fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("Diluted EPS Scenarios (FY26E–FY30E)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", fontsize=7.2, frameon=True)
    fig.suptitle("Dynamic Bear / Base / Bull Scenario Analysis (Scenarios!Case Toggle)", fontsize=11, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_15_scenario_revenue_eps.png", "LMT_Financial_Model_2026-11-30.xlsx evaluated across Case=1, 2, 3 [ASSUMPTION].")
    log(15, "chart_15_scenario_revenue_eps.png", "Bear / Base / Bull Revenue & Diluted EPS Trajectories (FY2026E–FY2030E)")

    # 16. Chart 16: Peer EV/FY27E EBITDA vs LTM EBITDA Margin Scatter
    fig, ax = plt.subplots(figsize=(7.5, 4.2))
    for p in d["peers"]:
        is_lmt = p["ticker"] == "LMT"
        ax.scatter(p["ebitda_m"], p["ev_eb_27"], s=140 if is_lmt else 85, color=GOLD if is_lmt else NAVY, zorder=5, edgecolor="white", lw=1.2)
        dx, dy = (0.35, -0.55) if p["ticker"] == "LMT" else (0.3, 0.25)
        if p["ticker"] == "BAESY": dx, dy = (0.3, -0.35)
        ax.text(p["ebitda_m"]+dx, p["ev_eb_27"]+dy, f"{p['ticker']} ({p['ev_eb_27']:.1f}x)", fontsize=8.2, fontweight="bold" if is_lmt else "normal", color=GOLD if is_lmt else NAVY)
    ax.axhline(d["peer_med_ev_eb"], color=SLATE, ls="--", lw=1.1, label=f"Core Peer Median ({d['peer_med_ev_eb']:.2f}x)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=9, fontweight="bold")
    ax.set_ylabel("EV / FY2027E EBITDA (x)", fontsize=9, fontweight="bold")
    ax.set_xlim(7.5, 20.5)
    ax.set_ylim(7.5, 19.5)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Core Defense Primes: EV / FY27E EBITDA vs. LTM EBITDA Margin", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8, frameon=True)
    save_fig(fig, "chart_16_peer_ev_ebitda_vs_margin.png", "Yahoo Finance (2026-11-27 close) & LMT draft model (BA excluded as commercial turnaround outlier).")
    log(16, "chart_16_peer_ev_ebitda_vs_margin.png", "Core Defense Primes: EV / FY27E EBITDA vs. EBITDA Margin Positioning")

    # 17. Chart 17: Peer Valuation Multiples Benchmarking (Side-by-Side Horizontal Bars)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.0, 4.0))
    p_eb = sorted(d["peers"], key=lambda z: z["ev_eb_27"])
    tks1 = [z["ticker"] for z in p_eb]
    vals1 = [z["ev_eb_27"] for z in p_eb]
    cols1 = [GOLD if t == "LMT" else NAVY for t in tks1]
    y1 = np.arange(len(tks1))
    ax1.barh(y1, vals1, color=cols1, height=0.6)
    ax1.axvline(d["peer_med_ev_eb"], color=RED, ls="--", lw=1.2, label=f"Median {d['peer_med_ev_eb']:.1f}x")
    for yi, v in zip(y1, vals1):
        ax1.text(v+0.25, yi, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax1.set_yticks(y1)
    ax1.set_yticklabels(tks1, fontsize=8.5, fontweight="bold")
    ax1.set_xlim(0, 21)
    ax1.set_title("EV / FY2027E EBITDA (x)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", fontsize=7.5)

    p_pe = sorted(d["peers"], key=lambda z: z["fwd_pe"])
    tks2 = [z["ticker"] for z in p_pe]
    vals2 = [z["fwd_pe"] for z in p_pe]
    cols2 = [GOLD if t == "LMT" else BLUE for t in tks2]
    y2 = np.arange(len(tks2))
    ax2.barh(y2, vals2, color=cols2, height=0.6)
    ax2.axvline(d["peer_med_pe"], color=RED, ls="--", lw=1.2, label=f"Median {d['peer_med_pe']:.1f}x")
    for yi, v in zip(y2, vals2):
        ax2.text(v+0.35, yi, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax2.set_yticks(y2)
    ax2.set_yticklabels(tks2, fontsize=8.5, fontweight="bold")
    ax2.set_xlim(0, 29)
    ax2.set_title("FY2027E Forward P/E (x)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", fontsize=7.5)
    fig.suptitle("Core Defense Prime Trading Multiples Benchmarking (as of 2026-11-27)", fontsize=11, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_17_peer_multiples_comparison.png", "Yahoo Finance consensus & prices as of 2026-11-27; LMT model-linked.")
    log(17, "chart_17_peer_multiples_comparison.png", "Core Defense Prime EV / FY27E EBITDA & FY27E P/E Multiples Comparison")

    # 18. Chart 18: DCF Enterprise-to-Equity Value Bridge Waterfall
    fig, ax = plt.subplots(figsize=(7.5, 4.1))
    steps = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (EOY 5Y)", "Implied\nEV", "Less: Gross\nDebt", "Plus: Q3\nCash", "Implied\nEquity Value"]
    vals_b = [d["pv_ufcf"]/1000, d["pv_tv"]/1000, d["imp_ev"]/1000, -d["b_debt"]/1000, d["b_cash"]/1000, d["imp_eq"]/1000]
    bottoms = [0, vals_b[0], 0, vals_b[2]+vals_b[3], vals_b[2]+vals_b[3], 0]
    heights = [vals_b[0], vals_b[1], vals_b[2], -vals_b[3], vals_b[4], vals_b[5]]
    bcols = [BLUE, LTBLUE, NAVY, RED, TEAL, GOLD]
    xw = np.arange(len(steps))
    bars = ax.bar(xw, heights, bottom=bottoms, width=0.56, color=bcols, edgecolor="white")
    for xi, (v, bt, ht) in enumerate(zip(vals_b, bottoms, heights)):
        lbl = f"${v:,.1f}B" if v >= 0 else f"-${abs(v):,.1f}B"
        ax.text(xi, bt + ht + 3.5, lbl, ha="center", fontsize=8.2, fontweight="bold", color=NAVY if v >= 0 else RED)
    ax.text(5, vals_b[5]/2, f"${d['dcf_price']:.2f}/sh\n(232.0M sh)", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white")
    ax.set_xticks(xw)
    ax.set_xticklabels(steps, fontsize=8.2)
    ax.set_ylabel("Valuation Bridge ($ Billions)", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 205)
    ax.set_title("DCF Enterprise-to-Equity Valuation Bridge (7.68% WACC, 2.50% g, EOY t = 5.0)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    save_fig(fig, "chart_18_ufcf_pv_waterfall.png", "LMT_Financial_Model_2026-11-30.xlsx (DCF tab); Q3 2026 10-Q debt & cash [ASSUMPTION].")
    log(18, "chart_18_ufcf_pv_waterfall.png", "DCF Enterprise-to-Equity Valuation Bridge Waterfall")

    # 19. Chart 28 (CORE PRIORITY): DCF 5x5 Two-Way Sensitivity Heatmap (Float formatted!)
    fig, ax = plt.subplots(figsize=(7.2, 4.4))
    mat = np.array(d["sens_mat"])
    w_lbls = [f"{w:.2f}%" for w in d["sens_w"]]
    g_lbls = [f"{g:.2f}%" for g in d["sens_g"]]
    sns.heatmap(
        mat, annot=True, fmt=".2f", cmap="YlGnBu", cbar_kws={"label": "Implied Share Price ($/sh)"},
        xticklabels=g_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
        annot_kws={"size": 9.5, "weight": "bold"}, ax=ax,
    )
    # Prefix $ to each annotation text cleanly
    for t in ax.texts:
        t.set_text("$" + t.get_text())
    # Highlight Base center cell (2, 2)
    rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=GOLD, lw=3.0)
    ax.add_patch(rect)
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_title(f"DCF 5×5 Two-Way Sensitivity Heatmap — Base = ${d['dcf_price']:.2f} vs. Current ${d['cur_price']:.2f}", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "LMT_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid, EOY t = 5.0) [ASSUMPTION].")
    log(19, "chart_28_dcf_sensitivity_heatmap.png", "DCF 5x5 Two-Way Sensitivity Heatmap (WACC vs. Terminal Growth g)", "CORE PRIORITY")

    # 20. Chart 32 (CORE PRIORITY): Valuation Football Field
    fig, ax = plt.subplots(figsize=(7.8, 4.6))
    ff = list(reversed(d["ff_rows"]))
    short_names = [
        "Blended 12M Target\n(50/25/25 Weighted)",
        "Precedent A&D M&A\n(13x–16x LTM, 0% Wt)",
        "52-Week Trading Range\n(NYSE Reference)",
        "Comps: FY27E Fwd P/E\n(16.8x–19.5x, 25% Wt)",
        "Comps: EV/FY27E EBITDA\n(11.4x–15.2x, 25% Wt)",
        "DCF — Exit Multiple\n(13.5x ±1x, 0% Cross-Chk)",
        "DCF — Perpetuity Growth\n(7.68% WACC, 2.5% g, 50% Wt)",
    ]
    y_pos = np.arange(len(ff))
    bar_cols = [GOLD, GRAY, "#B4C7E7", BLUE, LTBLUE, TEAL, NAVY]
    for idx, ((_, lo, ba, hi), lbl, col) in enumerate(zip(ff, short_names, bar_cols)):
        ax.barh(idx, hi - lo, left=lo, height=0.52, color=col, alpha=0.88, edgecolor=NAVY, lw=0.7)
        ax.plot(ba, idx, "o", color="white", markeredgecolor=NAVY, markersize=6.5, zorder=6)
        ax.text(lo - 7, idx, f"${lo:.0f}", ha="right", va="center", fontsize=8, fontweight="bold", color=SLATE)
        ax.text(hi + 7, idx, f"${hi:.0f}", ha="left", va="center", fontsize=8, fontweight="bold", color=SLATE)
        ax.text(ba, idx + 0.31, f"${ba:.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)

    ax.axvline(d["cur_price"], color=RED, ls="--", lw=1.7, label=f"Current Price: ${d['cur_price']:.2f}")
    ax.axvline(d["target_price"], color=GOLD, ls="-", lw=2.0, label=f"12M Price Target: ${d['target_price']:.0f} (HOLD, +9.6%)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(short_names, fontsize=8.2, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($/share)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xlim(380, 885)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Lockheed Martin (NYSE: LMT) — Multi-Methodology Valuation Football Field", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8.2, frameon=True)
    save_fig(fig, "chart_32_valuation_football_field.png", "LMT_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) & Yahoo Finance (2026-11-27 close).")
    log(20, "chart_32_valuation_football_field.png", "Multi-Methodology Valuation Football Field (Current $605.88 vs. Target $664)", "CORE PRIORITY")

    index_lines += [
        "",
        "OMISSIONS / DISCLOSURE NOTES (NO-FABRICATION COMPLIANCE):",
        "- Unit/cohort retention, SaaS ARR, and sub-platform F-35 Block 4 unit pricing charts omitted as not applicable or undisclosed in LMT Form 10-K/10-Q filings.",
        "- Historical P/E and EV/EBITDA multi-year daily time-series omitted because yfinance provides point-in-time consensus multiples rather than audited historical forward consensus series.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n")
    print(f"Generated 20 charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    build_all_charts()
