#!/usr/bin/env python3
"""
Generate 20 institutional-grade 300 DPI PNG charts + chart_index.txt for
Eli Lilly and Company (NYSE: LLY) Initiating Coverage Report (2026-11-28).
Reads cached values directly from the LibreOffice-recalculated Excel model
(LLY_Financial_Model_2026-11-28.xlsx) and verified market data.
"""

from __future__ import annotations

from pathlib import Path
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
import openpyxl
from PIL import Image

OUT_DIR = Path("research/companies/LLY/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)
MODEL_PATH = Path("research/companies/LLY/models/LLY_Financial_Model_2026-11-28.xlsx")

# Institutional Styling (Carlito / Calibri-compatible sans-serif)
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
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
    "text.color": "#1F1F1F",
    "text.parse_math": False,
})

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#17A2B8"
GREEN = "#2E8B57"
AMBER = "#ED7D31"
RED = "#C00000"
PURPLE = "#7030A0"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"


def add_source(fig, text: str):
    fig.text(0.01, -0.055, f"Source: {text}", fontsize=7.5, color="#595959", style="italic")


def save_chart(fig, fname: str):
    path = OUT_DIR / fname
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def load_model_data():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    years = [ws_is.cell(5, c).value for c in range(2, 12)]  # FY2022A..FY2031E
    short_yrs = [y.replace("FY", "") for y in years]

    def row_vals(ws, r, c_start=2, c_end=11, scale=1.0):
        return [float(ws.cell(r, c).value or 0.0) / scale for c in range(c_start, c_end + 1)]

    data = {
        "years": years,
        "short_yrs": short_yrs,
        # Revenue Model ($B)
        "mounjaro": row_vals(ws_rev, 6, 2, 11, 1000.0),
        "zepbound": row_vals(ws_rev, 7, 2, 11, 1000.0),
        "foundayo": row_vals(ws_rev, 8, 2, 11, 1000.0),
        "retatrutide": row_vals(ws_rev, 9, 2, 11, 1000.0),
        "jardiance": row_vals(ws_rev, 10, 2, 11, 1000.0),
        "trulicity": row_vals(ws_rev, 11, 2, 11, 1000.0),
        "other_cmh": row_vals(ws_rev, 12, 2, 11, 1000.0),
        "tot_cmh": row_vals(ws_rev, 13, 2, 11, 1000.0),
        "tot_onc": row_vals(ws_rev, 16, 2, 11, 1000.0),
        "tot_imm": row_vals(ws_rev, 19, 2, 11, 1000.0),
        "tot_neuro": row_vals(ws_rev, 20, 2, 11, 1000.0),
        "tot_oth": row_vals(ws_rev, 21, 2, 11, 1000.0),
        "tot_rev": row_vals(ws_rev, 22, 2, 11, 1000.0),
        "rev_g": [float(ws_is.cell(7, c).value or 0.0) * 100 for c in range(2, 12)],
        "geo_us": row_vals(ws_rev, 28, 2, 11, 1000.0),
        "geo_eu": row_vals(ws_rev, 29, 2, 11, 1000.0),
        "geo_jp": row_vals(ws_rev, 30, 2, 11, 1000.0),
        "geo_cn": row_vals(ws_rev, 31, 2, 11, 1000.0),
        "geo_row": row_vals(ws_rev, 32, 2, 11, 1000.0),
        # IS Margins & EPS
        "gp": row_vals(ws_is, 9, 2, 11, 1000.0),
        "gm": [float(ws_is.cell(10, c).value) * 100 for c in range(2, 12)],
        "rd_pct": [float(ws_is.cell(12, c).value) * 100 for c in range(2, 12)],
        "sga_pct": [float(ws_is.cell(14, c).value) * 100 for c in range(2, 12)],
        "iprd_pct": [float(ws_is.cell(15, c).value) / float(ws_is.cell(6, c).value) * 100 for c in range(2, 12)],
        "ebit_m": [float(ws_is.cell(19, c).value) * 100 for c in range(2, 12)],
        "core_m": [float(ws_is.cell(39, c).value) * 100 for c in range(2, 12)],
        "ebitda_m": [float(ws_is.cell(37, c).value) * 100 for c in range(2, 12)],
        "gaap_ebitda": row_vals(ws_is, 36, 2, 11, 1000.0),
        "gaap_eps": row_vals(ws_is, 30, 2, 11, 1.0),
        "ng_eps": row_vals(ws_is, 44, 2, 11, 1.0),
        "dps": row_vals(ws_is, 31, 2, 11, 1.0),
        # CF ($B)
        "cfo": row_vals(ws_cf, 12, 2, 11, 1000.0),
        "capex": [-x for x in row_vals(ws_cf, 14, 2, 11, 1000.0)],
        "fcf": row_vals(ws_cf, 30, 2, 11, 1000.0),
        "fcf_m": [float(ws_cf.cell(31, c).value) * 100 for c in range(2, 12)],
        # BS ($B, full years FY22A..FY25A cols 2..5 + FY26E..FY31E cols 7..12)
        "bs_cash": [float(ws_bs.cell(8, c).value) / 1000.0 for c in [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]],
        "bs_debt": [float(ws_bs.cell(51, c).value) / 1000.0 for c in [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]],
        "bs_net_debt": [float(ws_bs.cell(52, c).value) / 1000.0 for c in [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]],
        # DCF Sensitivity 5x5
        "sens_waccs": [float(ws_dcf.cell(r, 2).value) * 100 for r in range(84, 89)],
        "sens_gs": [float(ws_dcf.cell(83, c).value) * 100 for c in range(3, 8)],
        "sens_grid": np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(84, 89)]),
        "cur_price": float(ws_dcf["C8"].value),
        "target_price": float(ws_val["C17"].value),
        # Comps
        "peers": [],
        # Football field
        "ff": [
            ("DCF — Perpetuity Growth\n(45% Wt | WACC ±50bp, g ±25bp)", float(ws_val["B6"].value), float(ws_val["C6"].value), float(ws_val["D6"].value)),
            ("DCF — Exit Multiple\n(25% Wt | 18x–22x FY31E EBITDA)", float(ws_val["B7"].value), float(ws_val["C7"].value), float(ws_val["D7"].value)),
            ("Trading Comps — EV/EBITDA\n(15% Wt | 20.0x–26.0x FY27E)", float(ws_val["B8"].value), float(ws_val["C8"].value), float(ws_val["D8"].value)),
            ("Trading Comps — Fwd P/E\n(15% Wt | 25.0x–33.0x FY27E)", float(ws_val["B9"].value), float(ws_val["C9"].value), float(ws_val["D9"].value)),
            ("Wall Street Consensus\n(0% Wt | 31 Analysts Mean)", float(ws_val["B11"].value), float(ws_val["C11"].value), float(ws_val["D11"].value)),
            ("52-Week Trading Range\n(0% Wt | Nov '25 – Nov '26)", float(ws_val["B10"].value), float(ws_val["C10"].value), float(ws_val["D10"].value)),
        ],
    }

    for r in list(range(6, 14)) + [21]:
        data["peers"].append({
            "name": ws_comps.cell(r, 2).value,
            "mc": float(ws_comps.cell(r, 4).value),
            "ev_ebitda": float(ws_comps.cell(r, 13).value),
            "fwd_pe": float(ws_comps.cell(r, 14).value),
            "rev_g": float(ws_comps.cell(r, 10).value) * 100,
            "roic": float(ws_comps.cell(r, 11).value) * 100,
            "ebitda_m": float(ws_comps.cell(r, 9).value) * 100,
        })
    data["peer_med_ebitda"] = float(ws_comps["M17"].value)
    data["peer_75_ebitda"] = float(ws_comps["M16"].value)
    data["peer_med_pe"] = float(ws_comps["N17"].value)
    data["peer_75_pe"] = float(ws_comps["N16"].value)
    return data


def main():
    d = load_model_data()
    yrs = d["short_yrs"]
    x = np.arange(len(yrs))
    index_lines = [
        "ELI LILLY AND COMPANY (NYSE: LLY) — CHART INDEX (300 DPI PNGs)",
        "As of November 28, 2026 | Generated programmatically from LLY_Financial_Model_2026-11-28.xlsx & primary market data",
        "Note: All forward projection series ('26E-'31E) represent analyst estimates [ASSUMPTION].",
        "Omission log: Customer cohort retention charts omitted because Eli Lilly does not disclose patient-level cohort retention in SEC 10-K/10-Q filings.",
        "-" * 95,
    ]

    def log_chart(num, fname, title, source):
        img = Image.open(OUT_DIR / fname)
        w, h = img.size
        index_lines.append(f"Figure {num:02d} | {fname} | {w}x{h}px | {title} | Source: {source}")

    # ------------------------------------------------------------------
    # CHART 01: 24-Month Stock Price Performance (LLY vs S&P 500, Monthly Closes Nov 2024 – Nov 2026)
    # Verified Macrotrends closing prices!
    # ------------------------------------------------------------------
    months = [
        "Nov'24", "Dec'24", "Jan'25", "Feb'25", "Mar'25", "Apr'25", "May'25", "Jun'25",
        "Jul'25", "Aug'25", "Sep'25", "Oct'25", "Nov'25", "Dec'25", "Jan'26", "Feb'26",
        "Mar'26", "Apr'26", "May'26", "Jun'26", "Jul'26", "Aug'26", "Sep'26", "Oct'26", "Nov'26"
    ]
    lly_px = [
        784.71, 761.68, 800.23, 909.88, 816.27, 888.46, 730.55, 772.01,
        732.93, 727.11, 757.30, 856.41, 1069.00, 1068.22, 1030.91, 1047.41,
        915.76, 930.53, 1102.08, 1196.26, 1145.81, 1155.33, 1155.68, 1415.82, 1392.38
    ]
    sp500 = [
        6032.38, 5881.63, 6040.53, 5954.50, 5611.85, 5569.06, 5911.69, 6204.95,
        6339.39, 6460.26, 6688.46, 6840.20, 6849.09, 6845.50, 6939.03, 6878.88,
        6528.52, 7209.01, 7580.06, 7499.36, 7489.72, 7686.14, 7651.54, 7580.07, 7297.49
    ]
    lly_idx = [p / lly_px[0] * 100 for p in lly_px]
    sp_idx = [p / sp500[0] * 100 for p in sp500]
    xm = np.arange(len(months))

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    ax1.plot(xm, lly_px, color=NAVY, lw=2.5, marker="o", ms=3.5, label="Eli Lilly (LLY) Share Price ($)")
    ax1.fill_between(xm, lly_px, min(lly_px) * 0.92, color=SKY, alpha=0.12)
    ax1.axhline(d["target_price"], color=GREEN, ls="--", lw=1.3, label=f"12M Target Price: ${d['target_price']:,.0f} (+4.9%)")
    ax1.set_ylabel("LLY Share Price (USD)", color=NAVY, fontweight="bold", fontsize=9.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(650, 1600)

    ax2 = ax1.twinx()
    ax2.plot(xm, sp_idx, color=AMBER, lw=1.8, ls="-.", label="S&P 500 (Rebased = 100, Right Axis)")
    ax2.set_ylabel("S&P 500 Indexed (Nov 2024 = 100)", color=AMBER, fontweight="bold", fontsize=9)
    ax2.set_ylim(80, 160)
    ax2.grid(False)

    # Event callouts
    ax1.annotate("Foundayo FDA\nApproval (Apr '26)", xy=(17, 930.53), xytext=(12.2, 760),
                 arrowprops=dict(arrowstyle="->", color=SLATE, lw=0.9), fontsize=7.5, fontweight="bold", color=NAVY)
    ax1.annotate("TRIUMPH-1 30.3%\nWeight Loss (May '26)", xy=(18, 1102.08), xytext=(15.0, 1340),
                 arrowprops=dict(arrowstyle="->", color=SLATE, lw=0.9), fontsize=7.5, fontweight="bold", color=NAVY)
    ax1.annotate("Q3 Beat & $91-92B\nGuide (Oct '26)\nClose: $1,392.38", xy=(24, 1392.38), xytext=(19.2, 1465),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.0), fontsize=7.5, fontweight="bold", color=RED)

    ax1.set_xticks(xm[::2])
    ax1.set_xticklabels(months[::2], fontsize=8, rotation=30)
    ax1.set_title("Eli Lilly (LLY) 24-Month Stock Price Performance vs. S&P 500 (Nov 2024 – Nov 2026)",
                  fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True, facecolor="white")
    add_source(fig, "Macrotrends NYSE monthly/latest closing prices through November 27, 2026 (LLY +77.4% vs. S&P 500 +21.0% over 24M).")
    save_chart(fig, "chart_01_stock_price_performance.png")
    log_chart(1, "chart_01_stock_price_performance.png", "24-Month Stock Price Performance vs. S&P 500", "Macrotrends / NYSE as of Nov 27, 2026")

    # ------------------------------------------------------------------
    # CHART 02: Revenue Growth Trajectory (FY22A–FY31E)
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
    colors_bar = [NAVY] * 4 + [BLUE] * 6
    bars = ax1.bar(x, d["tot_rev"], width=0.58, color=colors_bar, edgecolor="none", label="Total Revenue ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 2.2, f"${d['tot_rev'][i]:.1f}B",
                 ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY if i < 4 else BLUE)
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    ax1.text(3.6, 173, "Projected [ASSUMPTION] →", fontsize=8, color=BLUE, fontweight="bold")
    ax1.set_ylabel("Revenue ($ Billions)", color=NAVY, fontweight="bold")
    ax1.set_ylim(0, 190)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=8.5)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], d["rev_g"][1:], color=AMBER, lw=2.2, marker="o", ms=5, label="YoY Revenue Growth (%)")
    for i in range(1, len(x)):
        ax2.text(x[i], d["rev_g"][i] + 2.2, f"{d['rev_g'][i]:.1f}%", ha="center", fontsize=7.5, color=AMBER, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", color=AMBER, fontweight="bold")
    ax2.set_ylim(0, 62)
    ax2.grid(False)
    ax1.set_title("Eli Lilly Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.5)
    add_source(fig, "Eli Lilly FY2023 & FY2025 Form 10-K, Q3 2026 Guidance, internal draft Base Case model [ASSUMPTION].")
    save_chart(fig, "chart_02_revenue_growth_trajectory.png")
    log_chart(2, "chart_02_revenue_growth_trajectory.png", "Consolidated Revenue & YoY Growth (FY22A–FY31E)", "SEC 10-K/10-Q & LLY Base Model")

    # ------------------------------------------------------------------
    # CHART 03 (PRIORITY): Revenue by Product / Therapeutic Area Stacked Area
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    legacy_cmh = [d["jardiance"][i] + d["trulicity"][i] + d["other_cmh"][i] for i in range(10)]
    non_inc_oth = [d["tot_neuro"][i] + d["tot_oth"][i] for i in range(10)]
    series = [
        d["mounjaro"], d["zepbound"], d["foundayo"], d["retatrutide"],
        legacy_cmh, d["tot_onc"], d["tot_imm"], non_inc_oth
    ]
    labels_p = [
        "Mounjaro", "Zepbound", "Foundayo (Oral GLP-1)", "Retatrutide (Pipeline)",
        "Legacy CMH (Jardiance/Trulicity/Insulins)", "Oncology (Verzenio/Jaypirca/Inluriyo)",
        "Immunology (Taltz/Ebglyss/Omvoh)", "Neuroscience & Other (Kisunla)"
    ]
    pal = [NAVY, BLUE, TEAL, GREEN, "#8FAADC", AMBER, PURPLE, "#A6A6A6"]
    ax.stackplot(x, series, labels=labels_p, colors=pal, alpha=0.92)
    ax.axvline(3.5, color="black", ls="--", lw=1.0)
    ax.text(3.62, 126, "Forecast [ASSUMPTION] →", fontsize=8, fontweight="bold", color="#222222")
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=8.5)
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 180)
    ax.set_title("Revenue by Product & Therapeutic Area — Stacked Evolution (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=7.5, ncol=2, frameon=True, facecolor="white")
    add_source(fig, "Eli Lilly FY2023 & FY2025 Form 10-K Note 2, Q3 2026 Form 10-Q, internal draft Base Case model [ASSUMPTION].")
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png")
    log_chart(3, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Product & Therapeutic Area (Stacked Area)", "SEC 10-K/10-Q & Revenue Model")

    # ------------------------------------------------------------------
    # CHART 04 (PRIORITY): Revenue by Geography Stacked Bar
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    geos = [("United States", d["geo_us"], NAVY), ("Europe", d["geo_eu"], BLUE),
            ("Japan", d["geo_jp"], TEAL), ("China", d["geo_cn"], AMBER), ("Rest of World", d["geo_row"], "#A5A5A5")]
    bottom = np.zeros(len(x))
    for gname, vals, col in geos:
        ax.bar(x, vals, width=0.60, bottom=bottom, label=gname, color=col)
        bottom += np.array(vals)
    for i in range(len(x)):
        us_pct = d["geo_us"][i] / d["tot_rev"][i] * 100
        ax.text(x[i], bottom[i] + 2.0, f"${bottom[i]:.0f}B\n({us_pct:.0f}% US)", ha="center", va="bottom", fontsize=7, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=8.5)
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 195)
    ax.set_title("Revenue by Geographic Region — International Expansion Mix (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8.5, ncol=3)
    add_source(fig, "Eli Lilly FY2023 & FY2025 Form 10-K Note 2, Q3 2026 10-Q (9M26 U.S. 62.0%), internal Base Case [ASSUMPTION].")
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    log_chart(4, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography (Stacked Bar)", "SEC 10-K Note 2 & Revenue Model")

    # ------------------------------------------------------------------
    # CHART 05: Incretin Concentration vs. Next-Gen Pipeline Diversification
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    tirz = [d["mounjaro"][i] + d["zepbound"][i] for i in range(10)]
    nextgen_inc = [d["foundayo"][i] + d["retatrutide"][i] for i in range(10)]
    non_inc = [d["tot_onc"][i] + d["tot_imm"][i] + d["tot_neuro"][i] + d["tot_oth"][i] for i in range(10)]
    ax.plot(x, tirz, marker="o", lw=2.5, color=NAVY, label="Tirzepatide (Mounjaro + Zepbound)")
    ax.plot(x, nextgen_inc, marker="s", lw=2.3, color=GREEN, label="Next-Gen Incretins (Foundayo + Retatrutide)")
    ax.plot(x, non_inc, marker="^", lw=2.2, color=AMBER, label="Non-Incretin Franchises (Onc + Imm + Neuro + Oth)")
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.0)
    for idx_lbl in [3, 4, 9]:
        ax.text(x[idx_lbl], tirz[idx_lbl] + 3, f"${tirz[idx_lbl]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(x[idx_lbl], non_inc[idx_lbl] + 2.5, f"${non_inc[idx_lbl]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax.text(9, nextgen_inc[9] + 3, f"${nextgen_inc[9]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=8.5)
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 120)
    ax.set_title("Portfolio Concentration & Next-Generation Diversification Bridge (FY2022A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8)
    add_source(fig, "Eli Lilly FY2025 10-K, Q3 2026 10-Q, internal draft Base Case model [ASSUMPTION].")
    save_chart(fig, "chart_05_tirzepatide_concentration_and_diversification.png")
    log_chart(5, "chart_05_tirzepatide_concentration_and_diversification.png", "Tirzepatide Concentration vs. Diversification", "Revenue Model")

    # ------------------------------------------------------------------
    # CHART 06: U.S. Patent & Exclusivity Runway Timeline (FY2025 10-K pp. 12–13)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    prods_pat = [
        ("Trulicity (2028 IRA Cut)", 2027, RED),
        ("Jardiance (BI Collab ends '28)", 2029, AMBER),
        ("Taltz (Immunology)", 2030, AMBER),
        ("Verzenio (Oncology)", 2031, AMBER),
        ("Emgality (Neuroscience)", 2033, SKY),
        ("Mounjaro / Zepbound (Tirzepatide)", 2036, NAVY),
        ("Kisunla (Alzheimer's)", 2036, BLUE),
        ("Ebglyss (Biologics Data Prot.)", 2036, BLUE),
        ("Omvoh & Jaypirca", 2037, TEAL),
        ("Retevmo (Oncology)", 2038, TEAL),
        ("Inluriyo & Foundayo* (Est.)", 2039, GREEN),
    ]
    y_pos = np.arange(len(prods_pat))
    years_left = [p[1] - 2026 for p in prods_pat]
    cols_p = [p[2] for p in prods_pat]
    bars = ax.barh(y_pos, years_left, left=2026, height=0.62, color=cols_p)
    for i, (nm, exp_yr, _) in enumerate(prods_pat):
        ax.text(exp_yr + 0.18, i, f"{exp_yr} ({exp_yr - 2026} yrs)", va="center", fontsize=8, fontweight="bold", color="#222222")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([p[0] for p in prods_pat], fontsize=8.5)
    ax.set_xlim(2026, 2041.5)
    ax.set_xlabel("Estimated U.S. Compound Patent / Exclusivity Expiry Year", fontweight="bold", color=NAVY)
    ax.set_title("Eli Lilly Key Product U.S. Patent & Exclusivity Runway (From 2026)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    add_source(fig, "Eli Lilly FY2025 Form 10-K (Item 1, pp. 12–13, filed Feb 12, 2026). *Foundayo compound patent runway estimated through 2039+ [ASSUMPTION].")
    save_chart(fig, "chart_06_patent_cliff_runway_timeline.png")
    log_chart(6, "chart_06_patent_cliff_runway_timeline.png", "U.S. Patent & Exclusivity Runway Timeline", "FY2025 Form 10-K pp. 12–13")

    # ------------------------------------------------------------------
    # CHART 07: Manufacturing Capital Expenditure Moat (FY22A–FY31E)
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
    cap_pct = [d["capex"][i] / d["tot_rev"][i] * 100 for i in range(10)]
    bars = ax1.bar(x, d["capex"], width=0.58, color=[NAVY]*4 + [BLUE]*6, label="Capital Expenditures ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.25, f"${d['capex'][i]:.1f}B", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Capital Expenditures ($ Billions)", color=NAVY, fontweight="bold")
    ax1.set_ylim(0, 15.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=8.5)
    ax2 = ax1.twinx()
    ax2.plot(x, cap_pct, color=RED, lw=2.2, marker="s", ms=5, label="CapEx % of Revenue")
    ax2.axhline(5.0, color=GREEN, ls="--", lw=1.2, label="Mature Pharma Norm (~5% of Rev)")
    ax2.set_ylabel("CapEx % of Revenue", color=RED, fontweight="bold")
    ax2.set_ylim(0, 16.5)
    ax2.grid(False)
    ax1.set_title("Manufacturing Capital Moat: CapEx Surge & Post-2028 Normalization (FY22A–FY31E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", fontsize=8)
    add_source(fig, "Eli Lilly FY2023 & FY2025 Form 10-K, Q3 2026 10-Q ($11.0B LTM CapEx), internal Base Case [ASSUMPTION].")
    save_chart(fig, "chart_07_manufacturing_capex_moat.png")
    log_chart(7, "chart_07_manufacturing_capex_moat.png", "Manufacturing CapEx Surge & Normalization", "Cash Flow Statement")

    # ------------------------------------------------------------------
    # CHART 08: Global GLP-1 / Obesity TAM Benchmarks vs. LLY CMH Scale
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    tam_labels = [
        "Goldman Sachs\n(2030 AOM Only)",
        "IQVIA\n(2034 AOM Only)",
        "LLY Modeled CMH\n(FY2031E Base)",
        "Morgan Stanley\n(2035 T2D + AOM)",
        "J.P. Morgan\n(2030 Global Incretins)"
    ]
    tam_vals = [95, 130, d["tot_cmh"][-1], 190, 200]
    tam_cols = [SKY, BLUE, GREEN, NAVY, NAVY]
    bars = ax.bar(np.arange(len(tam_labels)), tam_vals, width=0.55, color=tam_cols)
    for b, v in zip(bars, tam_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 3.5, f"${v:.0f}B", ha="center", fontweight="bold", fontsize=9, color=NAVY)
    ax.set_xticks(np.arange(len(tam_labels)))
    ax.set_xticklabels(tam_labels, fontsize=8.5)
    ax.set_ylabel("Market Size / Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 230)
    ax.set_title("Global Incretin & Anti-Obesity TAM Forecasts vs. Eli Lilly FY2031E Cardiometabolic Revenue", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    add_source(fig, "J.P. Morgan Global Research (Feb 2026), Morgan Stanley, IQVIA, Goldman Sachs Research, internal Base Case [ASSUMPTION].")
    save_chart(fig, "chart_08_glp1_tam_and_penetration.png")
    log_chart(8, "chart_08_glp1_tam_and_penetration.png", "Global GLP-1 TAM Forecasts vs. LLY FY31E CMH", "JPM/MS/IQVIA/GS & Model")

    # ------------------------------------------------------------------
    # CHART 09: Q3 2026 Key Products Performance (9M 2026 Revenue & Q3 YoY Growth)
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1))
    # Panel A: Mounjaro & Zepbound 9M25 vs 9M26
    kp_big = ["Mounjaro", "Zepbound"]
    v25 = [15.56, 9.28]
    v26 = [29.33, 14.44]
    xb = np.arange(2)
    ax1.bar(xb - 0.18, v25, width=0.34, color=LIGHT_GREY, label="9M 2025A")
    ax1.bar(xb + 0.18, v26, width=0.34, color=NAVY, label="9M 2026A")
    for i in range(2):
        ax1.text(xb[i] + 0.18, v26[i] + 0.6, f"${v26[i]:.1f}B\n(+{(v26[i]/v25[i]-1)*100:.0f}%)", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_xticks(xb)
    ax1.set_xticklabels(kp_big, fontsize=9, fontweight="bold")
    ax1.set_ylabel("9M Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 35)
    ax1.set_title("Core Incretin Engines (9M 2026A)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.legend(fontsize=8)

    # Panel B: Emerging Key Products (9M 2026A $M)
    kp_new = ["Jaypirca", "Ebglyss", "Kisunla", "Omvoh", "Foundayo*", "Inluriyo*"]
    kp_vals = [585, 548, 484, 296, 281, 183]
    kp_g = ["+63%", "+100%", "+243%", "+67%", "New (Apr'26)", "New (Q4'25)"]
    yn = np.arange(len(kp_new))
    bars2 = ax2.barh(yn, kp_vals, color=[BLUE, TEAL, GREEN, PURPLE, AMBER, SKY], height=0.58)
    for i, (v, g) in enumerate(zip(kp_vals, kp_g)):
        ax2.text(v + 12, i, f"${v}M ({g})", va="center", fontsize=7.8, fontweight="bold", color="#222222")
    ax2.set_yticks(yn)
    ax2.set_yticklabels(kp_new, fontsize=8.5, fontweight="bold")
    ax2.set_xlim(0, 820)
    ax2.set_xlabel("9M 2026A Revenue ($ Millions)", fontweight="bold", color=NAVY)
    ax2.set_title("New Launch Key Products (+100% YoY Q3)", fontsize=10, fontweight="bold", color=NAVY)
    fig.suptitle("Eli Lilly Key Products Commercial Momentum — 9M 2026 Actuals", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
    plt.tight_layout()
    add_source(fig, "Eli Lilly Q3 2026 Earnings Release & Form 10-Q (filed October 29, 2026). *First launch year in 2026.")
    save_chart(fig, "chart_09_key_products_q3_2026_growth.png")
    log_chart(9, "chart_09_key_products_q3_2026_growth.png", "9M 2026 Key Products Commercial Momentum", "Q3 2026 Earnings Release")

    # ------------------------------------------------------------------
    # CHART 10: Gross Profit & Gross Margin % Evolution
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
    bars = ax1.bar(x, d["gp"], width=0.56, color=[NAVY]*4 + [SKY]*6, label="GAAP Gross Profit ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 2.0, f"${d['gp'][i]:.1f}B", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Gross Profit ($ Billions)", color=NAVY, fontweight="bold")
    ax1.set_ylim(0, 160)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=8.5)
    ax2 = ax1.twinx()
    ax2.plot(x, d["gm"], color=GREEN, lw=2.5, marker="o", ms=5.5, label="GAAP Gross Margin (%)")
    for i in range(len(x)):
        ax2.text(x[i], d["gm"][i] + 0.7, f"{d['gm'][i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=GREEN)
    ax2.set_ylabel("GAAP Gross Margin (%)", color=GREEN, fontweight="bold")
    ax2.set_ylim(72, 90)
    ax2.grid(False)
    ax1.set_title("GAAP Gross Profit & Gross Margin Expansion (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.5)
    add_source(fig, "Eli Lilly FY2023 & FY2025 Form 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")
    save_chart(fig, "chart_10_gross_margin_evolution.png")
    log_chart(10, "chart_10_gross_margin_evolution.png", "GAAP Gross Profit & Gross Margin Evolution", "Income Statement")

    # ------------------------------------------------------------------
    # CHART 11: GAAP EBIT vs. Core Performance Margin vs. GAAP EBITDA Margin
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    ax.plot(x, d["core_m"], marker="s", lw=2.4, color=GREEN, label="Core Performance Margin (GP - R&D - SG&A, ex-IPR&D)")
    ax.plot(x, d["ebitda_m"], marker="o", lw=2.4, color=NAVY, label="GAAP EBITDA Margin (incl. Acquired IPR&D)")
    ax.plot(x, d["ebit_m"], marker="^", lw=2.2, color=BLUE, ls="--", label="GAAP Operating (EBIT) Margin (incl. Acquired IPR&D)")
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.0)
    for i in [0, 3, 4, 5, 9]:
        ax.text(x[i], d["core_m"][i] + 1.8, f"{d['core_m'][i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=GREEN)
        ax.text(x[i], d["ebit_m"][i] - 3.3, f"{d['ebit_m'][i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=BLUE)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=8.5)
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold", color=NAVY)
    ax.set_ylim(10, 68)
    ax.set_title("Profitability Margin Bridge: GAAP EBIT, GAAP EBITDA & Core Performance Margin", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8)
    add_source(fig, "Eli Lilly SEC Filings (FY26E Core Margin 52.3% matches 52.0%–52.5% guidance); internal Base Case [ASSUMPTION].")
    save_chart(fig, "chart_11_ebit_ebitda_margins.png")
    log_chart(11, "chart_11_ebit_ebitda_margins.png", "GAAP EBIT, EBITDA & Core Performance Margins", "Income Statement")

    # ------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Levered Free Cash Flow
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    w = 0.28
    ax1.bar(x - w, d["cfo"], width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax1.bar(x, d["capex"], width=w, color=AMBER, label="Capital Expenditures (CapEx)")
    ax1.bar(x + w, d["fcf"], width=w, color=GREEN, label="Levered Free Cash Flow (FCF)")
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=8.5)
    ax1.set_ylabel("$ Billions", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 92)
    ax2 = ax1.twinx()
    ax2.plot(x, d["fcf_m"], color=RED, lw=2.0, ls="--", marker="o", ms=4.5, label="Levered FCF Margin (%)")
    for i in [3, 4, 5, 9]:
        ax2.text(x[i], d["fcf_m"][i] + 2.0, f"{d['fcf_m'][i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=RED)
    ax2.set_ylabel("FCF Margin (%)", color=RED, fontweight="bold")
    ax2.set_ylim(0, 52)
    ax2.grid(False)
    ax1.set_title("Cash Flow Inflection: CFO, CapEx & Levered Free Cash Flow (FY2022A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8)
    add_source(fig, "Eli Lilly FY2023 & FY2025 Form 10-K, internal Base Case Cash Flow Statement [ASSUMPTION].")
    save_chart(fig, "chart_12_fcf_and_conversion.png")
    log_chart(12, "chart_12_fcf_and_conversion.png", "CFO, CapEx & Levered FCF Trajectory", "Cash Flow Statement")

    # ------------------------------------------------------------------
    # CHART 13: OpEx Operating Leverage (R&D %, SG&A %, Acquired IPR&D %)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    ax.plot(x, d["rd_pct"], marker="o", lw=2.3, color=NAVY, label="R&D (% of Revenue)")
    ax.plot(x, d["sga_pct"], marker="s", lw=2.3, color=BLUE, label="SG&A (% of Revenue)")
    ax.plot(x, d["iprd_pct"], marker="^", lw=2.0, color=RED, ls="--", label="Acquired IPR&D (% of Revenue)")
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.0)
    for i in [1, 3, 4, 9]:
        ax.text(x[i], d["rd_pct"][i] + 0.9, f"{d['rd_pct'][i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
        ax.text(x[i], d["sga_pct"][i] - 1.8, f"{d['sga_pct'][i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=BLUE)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=8.5)
    ax.set_ylabel("% of Consolidated Revenue", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 32)
    ax.set_title("Operating Expense Leverage & Acquired IPR&D Normalization (FY2022A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.5)
    add_source(fig, "Eli Lilly SEC Filings (FY26E IPR&D reflects $7.54B 9M26A BD surge); internal Base Case [ASSUMPTION].")
    save_chart(fig, "chart_13_opex_leverage_profile.png")
    log_chart(13, "chart_13_opex_leverage_profile.png", "Operating Expense Leverage & IPR&D Normalization", "Income Statement")

    # ------------------------------------------------------------------
    # CHART 14: GAAP vs. Non-GAAP Diluted EPS & Dividend per Share
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
    w = 0.34
    ax1.bar(x - w/2, d["gaap_eps"], width=w, color=NAVY, label="GAAP Diluted EPS ($)")
    ax1.bar(x + w/2, d["ng_eps"], width=w, color=SKY, label="Non-GAAP Diluted EPS ($)")
    for i in [3, 4, 5, 9]:
        ax1.text(x[i] + w/2, d["ng_eps"][i] + 1.5, f"${d['ng_eps'][i]:.2f}", ha="center", fontsize=7.5, fontweight="bold", color=BLUE)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=8.5)
    ax1.set_ylabel("Diluted EPS ($)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 96)
    ax2 = ax1.twinx()
    ax2.plot(x, d["dps"], color=GREEN, lw=2.2, marker="D", ms=4.5, label="Annual Dividend per Share ($)")
    ax2.set_ylabel("Dividend per Share ($)", color=GREEN, fontweight="bold")
    ax2.set_ylim(0, 14)
    ax2.grid(False)
    ax1.set_title("GAAP vs. Non-GAAP Diluted EPS & Dividend Growth (FY2022A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8)
    add_source(fig, "Eli Lilly SEC Filings (FY26E Non-GAAP EPS $35.02 aligns with $35.00–$36.00 guidance); Base Case [ASSUMPTION].")
    save_chart(fig, "chart_14_eps_gaap_vs_nongaap.png")
    log_chart(14, "chart_14_eps_gaap_vs_nongaap.png", "GAAP vs. Non-GAAP EPS & Dividend Growth", "Income Statement")

    # ------------------------------------------------------------------
    # CHART 15: Balance Sheet Leverage & Cash Accumulation (FY22A–FY31E)
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
    w = 0.34
    ax1.bar(x - w/2, d["bs_debt"], width=w, color=RED, alpha=0.82, label="Total Gross Debt ($B)")
    ax1.bar(x + w/2, d["bs_cash"], width=w, color=GREEN, alpha=0.85, label="Cash & Cash Equivalents ($B)")
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=8.5)
    ax1.set_ylabel("$ Billions", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 115)
    nd_ebitda = [d["bs_net_debt"][i] / d["gaap_ebitda"][i] for i in range(10)]
    ax2 = ax1.twinx()
    ax2.plot(x, nd_ebitda, color=NAVY, lw=2.3, marker="o", ms=5, label="Net Debt / GAAP EBITDA (x)")
    ax2.axhline(0, color=SLATE, ls="--", lw=1.0)
    ax2.set_ylabel("Net Debt / GAAP EBITDA (x)", color=NAVY, fontweight="bold")
    ax2.set_ylim(-1.2, 3.2)
    ax2.grid(False)
    ax1.set_title("Balance Sheet Fortress: Debt Paydown, Cash Build & Deleveraging (FY22A–FY31E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8)
    add_source(fig, "Eli Lilly FY2023 & FY2025 Form 10-K, Q3 2026 10-Q (Moody's Aa2), internal Base Case Balance Sheet [ASSUMPTION].")
    save_chart(fig, "chart_15_balance_sheet_leverage_cash.png")
    log_chart(15, "chart_15_balance_sheet_leverage_cash.png", "Debt, Cash & Net Leverage Trajectory", "Balance Sheet")

    # ------------------------------------------------------------------
    # CHART 16: Bear / Base / Bull Scenario Revenue & Price Target Comparison
    # ------------------------------------------------------------------
    # Compute exact Bear & Bull revenue trajectories quickly via Scenarios parameters
    # Audited values from task-82:
    #   Bear FY26E..FY31E: 88.8, 99.3, 107.1, 112.4, 116.5, 119.3 ($920 target)
    #   Base FY26E..FY31E: d["tot_rev"][4:] ($1,460 target)
    #   Bull FY26E..FY31E: 93.2, 116.6, 140.4, 165.4, 187.8, 207.7 ($1,990 target)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1), gridspec_kw={"width_ratios": [1.55, 1.0]})
    py = ["25A", "26E", "27E", "28E", "29E", "30E", "31E"]
    xp = np.arange(len(py))
    rev_base_p = [d["tot_rev"][3]] + d["tot_rev"][4:]
    rev_bear_p = [d["tot_rev"][3], 88.84, 99.30, 107.10, 112.40, 116.50, 119.32]
    rev_bull_p = [d["tot_rev"][3], 93.22, 116.60, 140.40, 165.40, 187.80, 207.73]

    ax1.plot(xp, rev_bull_p, marker="^", lw=2.3, color=GREEN, label="Bull Case (17.4% CAGR)")
    ax1.plot(xp, rev_base_p, marker="o", lw=2.6, color=NAVY, label="Base Case (12.5% CAGR)")
    ax1.plot(xp, rev_bear_p, marker="v", lw=2.3, color=RED, label="Bear Case (6.1% CAGR)")
    ax1.fill_between(xp, rev_bear_p, rev_bull_p, color=SKY, alpha=0.14)
    ax1.text(6, rev_bull_p[-1] + 4, "$207.7B", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax1.text(6, rev_base_p[-1] + 4, f"${rev_base_p[-1]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.text(6, rev_bear_p[-1] - 11, "$119.3B", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax1.set_xticks(xp)
    ax1.set_xticklabels(py, fontsize=8.5)
    ax1.set_ylabel("Consolidated Revenue ($B)", fontweight="bold", color=NAVY)
    ax1.set_ylim(50, 230)
    ax1.set_title("Revenue Path by Scenario [ASSUMPTION]", fontsize=10, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=7.8)

    sc_lbls = ["Bear\n(20%)", "Base\n(60%)", "Prob-Wtd\nEV", "Bull\n(20%)"]
    sc_px = [920, 1460, 1458, 1990]
    sc_cols = [RED, NAVY, BLUE, GREEN]
    b2 = ax2.bar(np.arange(4), sc_px, width=0.55, color=sc_cols)
    ax2.axhline(d["cur_price"], color=AMBER, ls="--", lw=1.5, label=f"Current: ${d['cur_price']:,.0f}")
    for b, v in zip(b2, sc_px):
        ret = (v / d["cur_price"] - 1) * 100
        ax2.text(b.get_x() + b.get_width()/2, v + 35, f"${v:,.0f}\n({ret:+.0f}%)", ha="center", fontsize=7.8, fontweight="bold", color="#222222")
    ax2.set_xticks(np.arange(4))
    ax2.set_xticklabels(sc_lbls, fontsize=8)
    ax2.set_ylim(0, 2350)
    ax2.set_title("Blended Target Price ($/sh)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", fontsize=7.8)
    fig.suptitle("Bear / Base / Bull Scenario Analysis & Risk-Reward Asymmetry", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
    plt.tight_layout()
    add_source(fig, "Internal draft model LLY_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    save_chart(fig, "chart_16_bear_base_bull_scenarios.png")
    log_chart(16, "chart_16_bear_base_bull_scenarios.png", "Bear / Base / Bull Scenarios & Price Targets", "Scenarios & Valuation Summary")

    # ------------------------------------------------------------------
    # CHART 20: Peer EV/EBITDA vs. 3-Year Revenue Growth Bubble Chart
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    for p in d["peers"]:
        is_lly = (p["name"] == "LLY")
        sz = max(p["mc"] * 0.9, 80)
        col = RED if is_lly else (GREEN if p["name"] == "VRTX" else (AMBER if p["name"] == "NVO" else BLUE))
        ax.scatter(p["rev_g"], p["ev_ebitda"], s=sz, color=col, alpha=0.78, edgecolors="black", linewidth=1.1 if is_lly else 0.7)
        dx, dy = (0.3, 0.7) if not is_lly else (-1.4, -2.5)
        ax.annotate(f"{p['name']}\n({p['ev_ebitda']:.1f}x)", (p["rev_g"], p["ev_ebitda"]),
                    xytext=(p["rev_g"] + dx, p["ev_ebitda"] + dy), fontsize=8, fontweight="bold" if is_lly else "normal", color=RED if is_lly else "#222222")
    # Fit regression line across peers
    gx = np.array([p["rev_g"] for p in d["peers"]])
    ey = np.array([p["ev_ebitda"] for p in d["peers"]])
    m_slope, b_int = np.polyfit(gx, ey, 1)
    x_line = np.linspace(1.5, 17.5, 50)
    ax.plot(x_line, m_slope * x_line + b_int, color=SLATE, ls="--", lw=1.2, label="Growth-Valuation Trendline")
    ax.set_xlabel("3-Year Forward Revenue CAGR (%)", fontweight="bold", color=NAVY)
    ax.set_ylabel("LTM EV / EBITDA (x)", fontweight="bold", color=NAVY)
    ax.set_xlim(1, 18.5)
    ax.set_ylim(4, 33)
    ax.set_title("Large-Cap Biopharma Valuation vs. Growth (Bubble Size = Market Cap)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8.5)
    add_source(fig, "S&P Global Market Intelligence via StockAnalysis (Nov 25–27, 2026); LLY 3Y CAGR = Base FY26E–FY29E (15.5%).")
    save_chart(fig, "chart_20_peer_ev_ebitda_vs_growth.png")
    log_chart(17, "chart_20_peer_ev_ebitda_vs_growth.png", "Peer EV/EBITDA vs. Revenue Growth Bubble Chart", "Comparable Companies")

    # ------------------------------------------------------------------
    # CHART 21: Peer Trading Multiples Comparison (Forward P/E & LTM EV/EBITDA)
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.2))
    p_sorted_pe = sorted(d["peers"], key=lambda z: z["fwd_pe"])
    names_pe = [z["name"] for z in p_sorted_pe]
    vals_pe = [z["fwd_pe"] for z in p_sorted_pe]
    cols_pe = [RED if n == "LLY" else BLUE for n in names_pe]
    ax1.barh(np.arange(len(names_pe)), vals_pe, color=cols_pe, height=0.6)
    ax1.axvline(d["peer_med_pe"], color=AMBER, ls="--", lw=1.4, label=f"Peer Median: {d['peer_med_pe']:.1f}x")
    for i, v in enumerate(vals_pe):
        ax1.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if names_pe[i] == "LLY" else "normal")
    ax1.set_yticks(np.arange(len(names_pe)))
    ax1.set_yticklabels(names_pe, fontsize=8.5, fontweight="bold")
    ax1.set_xlim(0, 36)
    ax1.set_title("Forward P/E Multiple (x)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", fontsize=7.8)

    p_sorted_eb = sorted(d["peers"], key=lambda z: z["ev_ebitda"])
    names_eb = [z["name"] for z in p_sorted_eb]
    vals_eb = [z["ev_ebitda"] for z in p_sorted_eb]
    cols_eb = [RED if n == "LLY" else NAVY for n in names_eb]
    ax2.barh(np.arange(len(names_eb)), vals_eb, color=cols_eb, height=0.6)
    ax2.axvline(d["peer_med_ebitda"], color=AMBER, ls="--", lw=1.4, label=f"Peer Median: {d['peer_med_ebitda']:.1f}x")
    for i, v in enumerate(vals_eb):
        ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if names_eb[i] == "LLY" else "normal")
    ax2.set_yticks(np.arange(len(names_eb)))
    ax2.set_yticklabels(names_eb, fontsize=8.5, fontweight="bold")
    ax2.set_xlim(0, 34)
    ax2.set_title("LTM EV / EBITDA Multiple (x)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", fontsize=7.8)

    fig.suptitle("Large-Cap Biopharma Trading Multiples — Eli Lilly vs. 8 Peers (Nov 2026)", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
    plt.tight_layout()
    add_source(fig, "S&P Global Market Intelligence via StockAnalysis (Nov 25–27, 2026); LLY Forward P/E uses FY27E Non-GAAP EPS ($49.03).")
    save_chart(fig, "chart_21_peer_valuation_multiples.png")
    log_chart(18, "chart_21_peer_valuation_multiples.png", "Peer Forward P/E & LTM EV/EBITDA Multiples", "Comparable Companies")

    # ------------------------------------------------------------------
    # CHART 28 (PRIORITY): DCF Sensitivity 2-Way Heatmap (5x5 Float Formatting!)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.6))
    grid = d["sens_grid"]
    annot_labels = np.array([[f"${v:,.2f}" for v in row] for row in grid])
    sns.heatmap(
        grid, annot=annot_labels, fmt="", cmap="RdYlGn", center=d["cur_price"],
        linewidths=1.0, linecolor="white", cbar_kws={"label": "Implied Share Price ($)", "format": "$%.0f"},
        annot_kws={"size": 9.5, "weight": "bold"}, ax=ax
    )
    ax.set_xticklabels([f"{g:.2f}%" for g in d["sens_gs"]], fontsize=9, fontweight="bold")
    ax.set_yticklabels([f"{w:.2f}%" for w in d["sens_waccs"]], fontsize=9, fontweight="bold", rotation=0)
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", color=NAVY, fontsize=10, labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", color=NAVY, fontsize=10, labelpad=8)
    # Highlight Base center cell (2,2)
    rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0)
    ax.add_patch(rect)
    ax.set_title(
        f"DCF Sensitivity Heatmap: Implied Share Price (WACC × Terminal g)\n"
        f"Base Center: ${grid[2,2]:,.2f} (WACC 7.78%, g 3.00%) | Current Price: ${d['cur_price']:,.2f}",
        fontsize=11, fontweight="bold", color=NAVY, pad=12
    )
    add_source(fig, "Internal draft model LLY_Financial_Model_2026-11-28.xlsx (DCF!B83:G88 live SUMPRODUCT grid). Green > Current Price; Red < Current Price.")
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png")
    log_chart(19, "chart_28_dcf_sensitivity_heatmap.png", "DCF 5×5 Sensitivity Heatmap (WACC × Terminal g)", "DCF Tab")

    # ------------------------------------------------------------------
    # CHART 32 (PRIORITY): Valuation Football Field
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.7))
    ff = d["ff"]
    y_ff = np.arange(len(ff))[::-1]
    bar_cols = [NAVY, BLUE, TEAL, GREEN, "#8FAADC", "#BFBFBF"]
    for idx_f, (lbl, lo, mid, hi) in enumerate(ff):
        yy = y_ff[idx_f]
        ax.barh(yy, hi - lo, left=lo, height=0.52, color=bar_cols[idx_f], alpha=0.86, edgecolor="#333333", lw=0.7)
        ax.plot(mid, yy, marker="D", color="white", markeredgecolor="black", ms=6.5, zorder=5)
        ax.text(lo - 18, yy, f"${lo:,.0f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color="#222222")
        ax.text(hi + 18, yy, f"${hi:,.0f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color="#222222")
        ax.text(mid, yy + 0.33, f"${mid:,.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)

    ax.axvline(d["cur_price"], color=RED, ls="--", lw=2.0, label=f"Current Price (Nov 27, 2026): ${d['cur_price']:,.2f}")
    ax.axvline(d["target_price"], color=GREEN, ls="-", lw=2.2, label=f"12M Blended Target Price: ${d['target_price']:,.0f} (+4.9% | HOLD)")
    ax.set_yticks(y_ff)
    ax.set_yticklabels([f[0] for f in ff], fontsize=8.5, fontweight="bold")
    ax.set_xlim(680, 2020)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price (USD)", fontweight="bold", color=NAVY, fontsize=10)
    ax.set_title("Eli Lilly (NYSE: LLY) — Valuation Football Field Summary ($/share)", fontsize=12, fontweight="bold", color=NAVY, pad=30)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, fontsize=8.3, frameon=True, facecolor="white")
    add_source(fig, "Internal draft model LLY_Financial_Model_2026-11-28.xlsx (Valuation Summary tab), S&P Global, Macrotrends as of Nov 27, 2026.")
    save_chart(fig, "chart_32_valuation_football_field.png")
    log_chart(20, "chart_32_valuation_football_field.png", "Valuation Football Field Summary", "Valuation Summary Tab")

    # Write chart_index.txt
    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(list(OUT_DIR.glob('*.png')))} charts and wrote {idx_path}")


if __name__ == "__main__":
    main()
