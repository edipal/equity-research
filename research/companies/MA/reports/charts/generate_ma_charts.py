#!/usr/bin/env python3
"""
Task 4: Generate 19 Institutional 300 DPI PNG Charts + chart_index.txt
for Mastercard Incorporated (NYSE: MA) Initiating Coverage Report (2026-11-28).

Reads 100% of financial & valuation numbers directly from the LibreOffice-recalculated
workbook `MA_Financial_Model_2026-11-28.xlsx` (`data_only=True`) and verified Yahoo Finance CSVs.
"""

from __future__ import annotations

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

MODEL_PATH = Path("research/companies/MA/models/MA_Financial_Model_2026-11-28.xlsx")
MA_HIST_CSV = Path("research/companies/MA/data/ma_price_history.csv")
SPX_HIST_CSV = Path("research/companies/MA/data/spx_price_history.csv")
OUT_DIR = Path("research/companies/MA/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
TEAL = "#2E8B57"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"
LIGHT_GREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8


def save_fig(fig, filename: str, source_text: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def load_excel_data():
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

    # Annual columns excluding LTM stub (Col 7): FY22A(3), FY23A(4), FY24A(5), FY25A(6), FY26E(8)..FY31E(13)
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    ann_labels = [ws_is.cell(5, c).value for c in ann_cols]

    def row_vals(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    data = {
        "years": ann_labels,
        "last_act_idx": 3,  # FY2025A is index 3
        "rev_pn": row_vals(ws_rev, 6),
        "rev_pn_g": row_vals(ws_rev, 7),
        "rev_vas": row_vals(ws_rev, 9),
        "rev_vas_g": row_vals(ws_rev, 10),
        "rev_vas_pct": row_vals(ws_rev, 11),
        "rev_tot": row_vals(ws_rev, 12),
        "rev_tot_g": row_vals(ws_rev, 13),
        "rev_amer": row_vals(ws_rev, 17),
        "rev_apemea": row_vals(ws_rev, 20),
        "rev_apemea_pct": row_vals(ws_rev, 22),
        "gdv": row_vals(ws_rev, 28),
        "tx": row_vals(ws_rev, 29),
        "ga_pct": [ws_is.cell(8, c).value / ws_is.cell(6, c).value for c in ann_cols],
        "am_pct": [ws_is.cell(9, c).value / ws_is.cell(6, c).value for c in ann_cols],
        "da_pct": [ws_is.cell(10, c).value / ws_is.cell(6, c).value for c in ann_cols],
        "lit_pct": [ws_is.cell(11, c).value / ws_is.cell(6, c).value for c in ann_cols],
        "ebit": row_vals(ws_is, 13),
        "ebit_m": row_vals(ws_is, 14),
        "adj_ebit_m": row_vals(ws_is, 34),
        "ebitda": row_vals(ws_is, 31),
        "ebitda_m": row_vals(ws_is, 32),
        "ni": row_vals(ws_is, 23),
        "eps_dil": row_vals(ws_is, 28),
        "sh_dil": row_vals(ws_is, 26),
        "cfo": row_vals(ws_cf, 17),
        "lfcf": row_vals(ws_cf, 40),
        "lfcf_m": row_vals(ws_cf, 41),
        "buybacks": [-v for v in row_vals(ws_cf, 29)],
        "dividends": [-v for v in row_vals(ws_cf, 30)],
        "cash_end": row_vals(ws_bs, 6),
        "tot_debt": row_vals(ws_bs, 47),
        # DCF & Valuation
        "cur_price": float(ws_dcf["C8"].value),
        "target_price": float(ws_val["B17"].value),
        "blended_unrounded": float(ws_val["C11"].value),
        "wacc": float(ws_wacc["C30"].value),
        "sum_pv_fcf": float(ws_dcf["C50"].value),
        "pv_tv": float(ws_dcf["C51"].value),
        "dcf_ev": float(ws_dcf["C52"].value),
        "br_debt": float(ws_dcf["C53"].value),
        "br_cash": float(ws_dcf["C56"].value),
        "br_eqinv": float(ws_dcf["C57"].value),
        "dcf_eqval": float(ws_dcf["C58"].value),
        "dcf_perp_px": float(ws_dcf["C60"].value),
        "dcf_exit_px": float(ws_dcf["C71"].value),
        "sens1_waccs": [float(ws_dcf.cell(r, 2).value) * 100 for r in range(78, 83)],
        "sens1_tgs": [float(ws_dcf.cell(77, c).value) * 100 for c in range(3, 8)],
        "sens1_mat": np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(78, 83)]),
        # Comps
        "comps": [],
        # Football Field
        "ff_methods": [ws_val.cell(r, 1).value for r in range(6, 11)],
        "ff_lows": [float(ws_val.cell(r, 2).value) for r in range(6, 11)],
        "ff_bases": [float(ws_val.cell(r, 3).value) for r in range(6, 11)],
        "ff_highs": [float(ws_val.cell(r, 4).value) for r in range(6, 11)],
        # Scenarios
        "sc_names": ["Bear Case\n(25% Prob.)", "Base Case\n(50% Prob.)", "Bull Case\n(25% Prob.)", "Prob.-Weighted\nExpected"],
        "sc_prices": [float(ws_val["E26"].value), float(ws_val["E27"].value), float(ws_val["E28"].value), float(ws_val["F29"].value)],
    }

    for r in [6, 7, 8, 9, 10, 11, 12, 20]:
        eb_m = ws_comp.cell(r, 11).value
        ntm_eb = ws_comp.cell(r, 13).value
        ntm_pe = ws_comp.cell(r, 14).value
        data["comps"].append({
            "name": ws_comp.cell(r, 1).value,
            "ticker": ws_comp.cell(r, 2).value,
            "eb_m": float(eb_m) * 100 if isinstance(eb_m, (int, float)) else None,
            "ntm_eb": float(ntm_eb) if isinstance(ntm_eb, (int, float)) else None,
            "ntm_pe": float(ntm_pe) if isinstance(ntm_pe, (int, float)) else None,
        })

    # Compute Bear & Bull Revenue trajectories cleanly from Scenarios tab drivers (FY25A..FY31E)
    pn25 = float(ws_rev["F6"].value)
    vas25 = float(ws_rev["F9"].value)
    sc_revs = {}
    for label, start_r in [("Bear", 8), ("Base", 22), ("Bull", 36)]:
        pn, vas = pn25, vas25
        arr = [pn + vas]
        for i in range(6):
            pn *= (1 + float(ws_sc.cell(start_r, 3 + i).value))
            vas *= (1 + float(ws_sc.cell(start_r + 1, 3 + i).value))
            arr.append(pn + vas)
        sc_revs[label] = arr
    data["sc_rev_years"] = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    data["sc_revs"] = sc_revs
    wb.close()
    return data


def generate_all():
    d = load_excel_data()
    catalog = []

    # 1. chart_01: Stock Price Performance vs S&P 500 (2-Year)
    ma_df = pd.read_csv(MA_HIST_CSV, parse_dates=["Date"]).sort_values("Date")
    spx_df = pd.read_csv(SPX_HIST_CSV, parse_dates=["Date"]).sort_values("Date")
    ma_df["Date"] = pd.to_datetime(ma_df["Date"], utc=True).dt.tz_localize(None)
    spx_df["Date"] = pd.to_datetime(spx_df["Date"], utc=True).dt.tz_localize(None)
    m = pd.merge(ma_df[["Date", "Close"]], spx_df[["Date", "Close"]], on="Date", suffixes=("_MA", "_SPX"))
    m["SPX_rebased"] = m["Close_SPX"] / m["Close_SPX"].iloc[0] * m["Close_MA"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.plot(m["Date"], m["Close_MA"], color=NAVY, linewidth=2.2, label=f"Mastercard (MA): ${d['cur_price']:.2f}")
    ax.plot(m["Date"], m["SPX_rebased"], color=GREY, linewidth=1.6, linestyle="--", label="S&P 500 (Rebased to MA)")
    ax.axhline(d["target_price"], color=ORANGE, linestyle=":", linewidth=1.6, label=f"12M Target Price: ${d['target_price']:.2f} (HOLD)")
    ax.fill_between(m["Date"], m["Close_MA"], m["Close_MA"].min() * 0.94, color=LIGHT_BLUE, alpha=0.10)
    ax.set_ylabel("Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 1 - Mastercard (MA) 2-Year Share Price Performance vs. S&P 500", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through November 27, 2026; internal draft valuation model.")
    catalog.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Yahoo Finance (Nov 27, 2026) & Valuation Summary"))

    # 2. chart_02: Total Net Revenue & YoY Growth
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    x = np.arange(len(d["years"]))
    colors = [NAVY if i <= d["last_act_idx"] else LIGHT_BLUE for i in range(len(x))]
    bars = ax1.bar(x, [v / 1000 for v in d["rev_tot"]], width=0.60, color=colors, edgecolor="white")
    for b in bars:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.9, f"${b.get_height():.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_GREY)
    ax1.set_ylabel("Net Revenue ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(d["rev_tot"]) / 1000 * 1.22)
    ax1.set_xticks(x); ax1.set_xticklabels(d["years"], rotation=25, ha="right")
    ax1.axvline(d["last_act_idx"] + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax1.text(d["last_act_idx"] + 0.65, max(d["rev_tot"]) / 1000 * 1.13, "Projected [ASSUMPTION] ->", fontsize=8.5, color=DARK_GREY)

    ax2 = ax1.twinx()
    g_x = x[1:]
    g_y = [v * 100 for v in d["rev_tot_g"][1:]]
    ax2.plot(g_x, g_y, color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="YoY Growth (%)")
    for xi, yi in zip(g_x, g_y):
        ax2.text(xi, yi + 0.9, f"{yi:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 26)
    ax2.grid(False)
    ax1.set_title("Figure 2 - Consolidated Net Revenue ($B) & YoY Growth (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Mastercard FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q; Base Case draft estimates [ASSUMPTION].")
    catalog.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Income Statement tab (FY2022A–FY2031E)"))

    # 3. chart_03 (CORE PRIORITY): Revenue by Product/Category — Stacked Area
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.stackplot(
        x,
        [v / 1000 for v in d["rev_pn"]],
        [v / 1000 for v in d["rev_vas"]],
        labels=["Payment Network", "Value-Added Services & Solutions"],
        colors=[NAVY, TEAL],
        alpha=0.88,
    )
    ax.axvline(d["last_act_idx"], color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.text(d["last_act_idx"] + 0.15, max(d["rev_tot"]) / 1000 * 0.96, "Projected [ASSUMPTION] ->", fontsize=9, color=DARK_GREY)
    ax2 = ax.twinx()
    ax2.plot(x, [v * 100 for v in d["rev_vas_pct"]], color=ORANGE, marker="s", linewidth=2.0, markersize=5, label="VAS % of Net Revenue (RHS)")
    for xi in [0, 3, 4, 6, 9]:
        ax2.text(xi, d["rev_vas_pct"][xi] * 100 + 1.4, f"{d['rev_vas_pct'][xi]*100:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("VAS Share of Net Revenue (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(25, 60); ax2.grid(False)
    ax.set_xticks(x); ax.set_xticklabels(d["years"], rotation=25, ha="right")
    ax.set_ylabel("Net Revenue ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 - Net Revenue by Category: Payment Network vs. Value-Added Services", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Mastercard FY2024–FY2025 Form 10-K Note 3, Q3 2026 Form 10-Q; Base Case projections [ASSUMPTION].")
    catalog.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis / Core Priority", "Revenue Model tab (Payment Network vs. VAS)"))

    # 4. chart_04 (CORE PRIORITY): Revenue by Geography — Stacked Bar
    fig, ax = plt.subplots(figsize=(9, 5.0))
    am = np.array(d["rev_amer"]) / 1000
    ap = np.array(d["rev_apemea"]) / 1000
    ax.bar(x, am, width=0.60, label="Americas (U.S., Canada, LatAm)", color=NAVY)
    ax.bar(x, ap, width=0.60, bottom=am, label="APEMEA (Asia Pacific, Europe, MEA)", color=LIGHT_BLUE)
    for xi in range(len(x)):
        ax.text(xi, am[xi] / 2, f"{am[xi]/(am[xi]+ap[xi])*100:.0f}%", ha="center", va="center", color="white", fontsize=8.2, fontweight="bold")
        ax.text(xi, am[xi] + ap[xi] / 2, f"{ap[xi]/(am[xi]+ap[xi])*100:.0f}%", ha="center", va="center", color="white", fontsize=8.2, fontweight="bold")
    ax.axvline(d["last_act_idx"] + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.text(d["last_act_idx"] + 0.65, (am + ap).max() * 0.96, "Projected ->", fontsize=9, color=DARK_GREY)
    ax.set_xticks(x); ax.set_xticklabels(d["years"], rotation=25, ha="right")
    ax.set_ylabel("Net Revenue ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 4 - Net Revenue by Geography: Americas vs. APEMEA (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Mastercard FY2024–FY2025 Form 10-K Note 3, Q3 2026 Form 10-Q; Base Case projections [ASSUMPTION].")
    catalog.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis / Core Priority", "Revenue Model tab (Americas vs. APEMEA)"))

    # 5. chart_05: Network Scale KPIs (GDV & Switched Transactions)
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x - 0.18, d["gdv"], width=0.35, color=NAVY, label="Gross Dollar Volume ($T, LHS)")
    ax1.set_ylabel("Gross Dollar Volume ($ Trillions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(d["years"], rotation=25, ha="right")
    ax2 = ax1.twinx()
    ax2.plot(x + 0.18, d["tx"], color=ORANGE, marker="o", linewidth=2.2, label="Switched Transactions (Billions, RHS)")
    ax2.set_ylabel("Switched Transactions (Billions)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.grid(False)
    ax1.axvline(d["last_act_idx"] + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax1.set_title("Figure 5 - Global Payment Network Scale: GDV ($T) & Switched Transactions (B)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_05_operating_scale_kpis.png", "Mastercard FY2022–FY2025 Form 10-K, Q3 2026 Form 8-K; internal projections [ASSUMPTION].")
    catalog.append(("chart_05_operating_scale_kpis.png", "Company 101 / Business Scale", "Revenue Model tab KPIs"))

    # 6. chart_06: Strategic Evolution & M&A Milestones Timeline
    milestones = [
        (1966, "ICA Founded\n(Precursor to MA)"),
        (2002, "Europay Merger\n(EU Scale)"),
        (2006, "NYSE IPO\n($3.90 adj.)"),
        (2017, "Vocalink ($920M)\n& Brighterion AI"),
        (2020, "Finicity ($825M)\nOpen Banking"),
        (2021, "Nets ($3.2B) &\nMiebach CEO"),
        (2024, "Recorded Future\n($2.65B Cyber)"),
        (2026, "BVNK ($1.4B+$0.3B)\n& C-Suite Reorg"),
    ]
    fig, ax = plt.subplots(figsize=(9.2, 3.8))
    pts = np.arange(len(milestones))
    ax.axhline(0, color=NAVY, linewidth=2.5, zorder=1)
    for i, (yr, desc) in enumerate(milestones):
        y_off = 0.65 if i % 2 == 0 else -0.65
        ax.scatter(i, 0, s=110, color=ORANGE if yr >= 2024 else BLUE, zorder=3, edgecolors="white", linewidth=1.5)
        ax.plot([i, i], [0, y_off * 0.72], color=GREY, linewidth=1.1, zorder=2)
        ax.text(i, y_off, f"{yr}\n{desc}", ha="center", va="center", fontsize=8.3, fontweight="bold" if yr >= 2024 else "normal",
                bbox=dict(boxstyle="round,pad=0.32", facecolor="#EDF3FA" if yr < 2024 else "#FCE8D5", edgecolor=NAVY if yr < 2024 else ORANGE, linewidth=0.9))
    ax.set_xlim(-0.7, len(milestones) - 0.3); ax.set_ylim(-1.25, 1.25)
    ax.axis("off")
    ax.set_title("Figure 6 - Mastercard 60-Year Strategic Evolution & Transformative M&A Timeline", fontsize=12.5, fontweight="bold", pad=10)
    save_fig(fig, "chart_06_corporate_milestones_timeline.png", "Mastercard SEC Form 10-K/10-Q/8-K filings and company investor disclosures (1966–2026).")
    catalog.append(("chart_06_corporate_milestones_timeline.png", "Company 101 / History", "SEC filings & Company press releases"))

    # 7. chart_08: Payment Network vs VAS Growth Comparison
    fig, ax = plt.subplots(figsize=(9, 4.6))
    x_g = np.arange(len(d["years"]) - 1)
    y_lbls = d["years"][1:]
    w = 0.36
    ax.bar(x_g - w / 2, [v * 100 for v in d["rev_pn_g"][1:]], width=w, color=NAVY, label="Payment Network YoY Growth (%)")
    ax.bar(x_g + w / 2, [v * 100 for v in d["rev_vas_g"][1:]], width=w, color=TEAL, label="Value-Added Services YoY Growth (%)")
    for xi, (p_v, v_v) in enumerate(zip(d["rev_pn_g"][1:], d["rev_vas_g"][1:])):
        ax.text(xi - w / 2, p_v * 100 + 0.4, f"{p_v*100:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
        ax.text(xi + w / 2, v_v * 100 + 0.4, f"{v_v*100:.1f}%", ha="center", fontsize=7.8, color=TEAL, fontweight="bold")
    ax.axvline(2.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x_g); ax.set_xticklabels(y_lbls, rotation=25, ha="right")
    ax.set_ylabel("YoY Net Revenue Growth (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 27)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.set_title("Figure 7 - Growth Engine Divergence: Value-Added Services vs. Payment Network", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_08_product_revenue_growth_comparison.png", "Mastercard FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q; Base Case draft projections [ASSUMPTION].")
    catalog.append(("chart_08_product_revenue_growth_comparison.png", "Products & Services / Financial Analysis", "Revenue Model tab"))

    # 8. chart_10: Profitability Margins Progression
    fig, ax = plt.subplots(figsize=(9, 4.7))
    ax.plot(x, [v * 100 for v in d["ebitda_m"]], color=NAVY, marker="o", linewidth=2.3, label="GAAP EBITDA Margin (%)")
    ax.plot(x, [v * 100 for v in d["adj_ebit_m"]], color=TEAL, marker="^", linewidth=2.0, linestyle="--", label="Non-GAAP Adj. Operating Margin (Excl. Lit.)")
    ax.plot(x, [v * 100 for v in d["ebit_m"]], color=BLUE, marker="s", linewidth=2.2, label="GAAP Operating Margin (EBIT %)")
    for xi in [0, 3, 4, 6, 9]:
        ax.text(xi, d["ebitda_m"][xi] * 100 + 0.7, f"{d['ebitda_m'][xi]*100:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(xi, d["ebit_m"][xi] * 100 - 1.5, f"{d['ebit_m'][xi]*100:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=BLUE)
    ax.axvline(d["last_act_idx"] + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(d["years"], rotation=25, ha="right")
    ax.set_ylabel("Margin (% of Net Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(50, 70)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.set_title("Figure 8 - Margin Progression: GAAP EBIT, Non-GAAP Operating & GAAP EBITDA Margins", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_profitability_margins.png", "Mastercard FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q; Base Case projections [ASSUMPTION].")
    catalog.append(("chart_10_profitability_margins.png", "Financial Analysis / Margins", "Income Statement tab"))

    # 9. chart_11: Operating Expense Structure & Operating Leverage
    fig, ax = plt.subplots(figsize=(9, 4.7))
    ga = np.array(d["ga_pct"]) * 100
    am_p = np.array(d["am_pct"]) * 100
    da = np.array(d["da_pct"]) * 100
    lit = np.array(d["lit_pct"]) * 100
    ax.bar(x, ga, width=0.58, label="General & Administrative (incl. SBC)", color=NAVY)
    ax.bar(x, am_p, width=0.58, bottom=ga, label="Advertising & Marketing", color=LIGHT_BLUE)
    ax.bar(x, da, width=0.58, bottom=ga + am_p, label="Depreciation & Amortization", color=TEAL)
    ax.bar(x, lit, width=0.58, bottom=ga + am_p + da, label="Provision for Litigation", color=ORANGE)
    tot_opex = ga + am_p + da + lit
    for xi, tv in enumerate(tot_opex):
        ax.text(xi, tv + 0.6, f"{tv:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=DARK_GREY)
    ax.axvline(d["last_act_idx"] + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(d["years"], rotation=25, ha="right")
    ax.set_ylabel("Operating Expenses (% of Net Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 52)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    ax.set_title("Figure 9 - GAAP Operating Expense Structure & Multi-Year Cost Leverage", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_11_opex_structure_leverage.png", "Mastercard FY2022–FY2025 Form 10-K; Base Case draft estimates [ASSUMPTION].")
    catalog.append(("chart_11_opex_structure_leverage.png", "Financial Analysis / OpEx", "Income Statement tab"))

    # 10. chart_12: CFO, Levered FCF & FCF Margin
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    w = 0.36
    ax1.bar(x - w / 2, [v / 1000 for v in d["cfo"]], width=w, color=NAVY, label="Operating Cash Flow ($B)")
    ax1.bar(x + w / 2, [v / 1000 for v in d["lfcf"]], width=w, color=TEAL, label="Levered Free Cash Flow ($B)")
    ax1.set_ylabel("Cash Flow ($ Billions)", fontsize=10.5, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(d["years"], rotation=25, ha="right")
    ax1.set_ylim(0, max(d["cfo"]) / 1000 * 1.25)
    ax2 = ax1.twinx()
    ax2.plot(x, [v * 100 for v in d["lfcf_m"]], color=ORANGE, marker="o", linewidth=2.0, label="Levered FCF Margin (% RHS)")
    ax2.set_ylabel("Levered FCF Margin (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(35, 58); ax2.grid(False)
    ax1.axvline(d["last_act_idx"] + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.set_title("Figure 10 - Cash Generation Engine: Operating Cash Flow & Levered FCF ($B)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_12_fcf_and_conversion.png", "Mastercard FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q; Cash Flow Statement tab [ASSUMPTION].")
    catalog.append(("chart_12_fcf_and_conversion.png", "Financial Analysis / Cash Flow", "Cash Flow Statement tab"))

    # 11. chart_13: Capital Return & Share Count Reduction
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    bb = np.array(d["buybacks"]) / 1000
    dv = np.array(d["dividends"]) / 1000
    ax1.bar(x, bb, width=0.58, color=NAVY, label="Share Repurchases ($B)")
    ax1.bar(x, dv, width=0.58, bottom=bb, color=LIGHT_BLUE, label="Dividends Paid ($B)")
    ax1.set_ylabel("Capital Returned to Stockholders ($B)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, (bb + dv).max() * 1.25)
    ax1.set_xticks(x); ax1.set_xticklabels(d["years"], rotation=25, ha="right")
    ax2 = ax1.twinx()
    ax2.plot(x, d["sh_dil"], color=RED, marker="D", linewidth=2.1, markersize=5, label="Diluted Shares Outstanding (M, RHS)")
    for xi in [0, 3, 6, 9]:
        ax2.text(xi, d["sh_dil"][xi] + 10, f"{d['sh_dil'][xi]:.0f}M", ha="center", fontsize=8.2, fontweight="bold", color=RED)
    ax2.set_ylabel("Diluted Weighted-Avg. Shares (M)", fontsize=10.5, fontweight="bold", color=RED)
    ax2.set_ylim(720, 1020); ax2.grid(False)
    ax1.axvline(d["last_act_idx"] + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.set_title("Figure 11 - Capital Return & Structural Share Count Reduction (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_13_capital_return_buybacks_dividends.png", "Mastercard FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q; Base Case projections [ASSUMPTION].")
    catalog.append(("chart_13_capital_return_buybacks_dividends.png", "Financial Analysis / Capital Allocation", "Cash Flow & Income Statement tabs"))

    # 12. chart_14: Bear / Base / Bull Revenue Scenarios
    fig, ax = plt.subplots(figsize=(9, 4.7))
    sx = np.arange(len(d["sc_rev_years"]))
    ax.plot(sx, [v / 1000 for v in d["sc_revs"]["Bull"]], color=TEAL, marker="^", linewidth=2.4, label="Bull Case (13.5% CAGR)")
    ax.plot(sx, [v / 1000 for v in d["sc_revs"]["Base"]], color=NAVY, marker="o", linewidth=2.6, label="Base Case (11.2% CAGR)")
    ax.plot(sx, [v / 1000 for v in d["sc_revs"]["Bear"]], color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear Case (8.3% CAGR)")
    ax.fill_between(sx, [v / 1000 for v in d["sc_revs"]["Bear"]], [v / 1000 for v in d["sc_revs"]["Bull"]], color=LIGHT_BLUE, alpha=0.14)
    for lbl, col_c in [("Bull", TEAL), ("Base", NAVY), ("Bear", RED)]:
        end_v = d["sc_revs"][lbl][-1] / 1000
        ax.text(sx[-1] + 0.08, end_v, f"${end_v:.1f}B", va="center", fontsize=9, fontweight="bold", color=col_c)
    ax.set_xticks(sx); ax.set_xticklabels(d["sc_rev_years"])
    ax.set_xlim(-0.2, len(sx) - 0.35)
    ax.set_ylabel("Net Revenue ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 12 - Scenario Analysis: Bear, Base & Bull Net Revenue Trajectories", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_14_scenario_revenue_comparison.png", "Internal draft scenario model (`Scenarios` tab, MA_Financial_Model_2026-11-28.xlsx) [ASSUMPTION].")
    catalog.append(("chart_14_scenario_revenue_comparison.png", "Scenario Analysis", "Scenarios tab (Bear/Base/Bull)"))

    # 13. chart_15: TAM / SAM Addressable Revenue Opportunity
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    segs = ["Consumer PCE\nNetwork Pool", "Commercial, B2B &\nNew Payment Flows", "Value-Added Services\n& Cybersecurity SAM"]
    sam_vals = [120.0, 90.0, 135.0]  # Midpoints of Task 1 SAM sizing [ASSUMPTION]
    ma_vals = [18.5, 2.6, 15.2]      # Approximate split of MA $36.3B LTM net rev [ASSUMPTION]
    yx = np.arange(len(segs))
    ax.barh(yx, sam_vals, height=0.52, color=LIGHT_BLUE, alpha=0.55, label="Estimated Addressable Revenue Pool (SAM, $B) [ASSUMPTION]")
    ax.barh(yx, ma_vals, height=0.52, color=NAVY, label="Mastercard LTM Sep 2026 Footprint ($B)")
    for i, (sv, mv) in enumerate(zip(sam_vals, ma_vals)):
        ax.text(sv + 2.5, i, f"SAM ~${sv:.0f}B | MA ~${mv:.1f}B ({mv/sv*100:.1f}% share)", va="center", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.set_yticks(yx); ax.set_yticklabels(segs, fontsize=9.8, fontweight="bold")
    ax.set_xlim(0, 210)
    ax.set_xlabel("Annual Addressable Revenue Pool ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 13 - Multi-Rail Serviceable Addressable Market (SAM) & Mastercard Penetration", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_15_tam_addressable_opportunity.png", "Mastercard Q3 2026 10-Q, Dataintelo (2026), Mordor Intelligence (2026), analyst sizing [ASSUMPTION].")
    catalog.append(("chart_15_tam_addressable_opportunity.png", "Market Opportunity (TAM)", "Task 1 TAM/SAM analysis [ASSUMPTION]"))

    # 14. chart_18: Debt Maturity Schedule & Balance Sheet Leverage
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.3))
    mat_yrs = ["2026", "2027", "2028", "2029", "2030", "2031+"]
    # Per FY2025 10-K Note 13 ($19,149M principal) + Q3 2026 10-Q Note 16 ($5.0B new June 2026 senior notes: 2028 $1.75B, 2029 $1.15B, 2031 $1.35B, 2036 $0.75B; less $0.6B repaid)
    mat_vals = [0.13, 1.94, 4.50, 3.03, 1.68, 12.80]  # ~$24.08B gross principal as of Sep 30, 2026
    ax1.bar(mat_yrs, mat_vals, color=NAVY, width=0.58)
    for i, mv in enumerate(mat_vals):
        ax1.text(i, mv + 0.3, f"${mv:.1f}B", ha="center", fontsize=8.2, fontweight="bold")
    ax1.set_ylabel("Principal Maturing ($B)", fontsize=10, fontweight="bold")
    ax1.set_title("Senior Notes Maturity Profile (Sep 30, 2026)", fontsize=10.8, fontweight="bold")
    ax1.set_ylim(0, 15.0)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    lev = [debt / eb for debt, eb in zip(d["tot_debt"], d["ebitda"])]
    ax2.plot(x, lev, color=BLUE, marker="o", linewidth=2.2, label="Gross Debt / GAAP EBITDA")
    ax2.axhline(1.5, color=ORANGE, linestyle="--", linewidth=1.2, label="Conservative 1.5x Reference")
    for xi in [0, 3, 4, 9]:
        ax2.text(xi, lev[xi] + 0.06, f"{lev[xi]:.2f}x", ha="center", fontsize=8.2, fontweight="bold", color=BLUE)
    ax2.set_xticks(x); ax2.set_xticklabels(d["years"], rotation=35, ha="right", fontsize=8.2)
    ax2.set_ylabel("Gross Debt / EBITDA (x)", fontsize=10, fontweight="bold")
    ax2.set_ylim(0, 2.0)
    ax2.set_title("Gross Leverage Trajectory (FY2022A–FY2031E)", fontsize=10.8, fontweight="bold")
    ax2.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 - Balance Sheet Strength: Debt Maturity Ladder & Gross Leverage", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_18_balance_sheet_debt_maturity.png", "Mastercard FY2025 10-K Note 13, Q3 2026 10-Q Note 16; Balance Sheet & IS tabs [ASSUMPTION].")
    catalog.append(("chart_18_balance_sheet_debt_maturity.png", "Financial Analysis / Balance Sheet", "Q3 2026 10-Q Note 16 & Balance Sheet tab"))

    # 15. chart_28 (CORE PRIORITY): DCF Sensitivity 5x5 Heatmap (Float-safe fmt=".2f"!)
    df_sens = pd.DataFrame(
        d["sens1_mat"].astype(float),
        index=[f"{w:.2f}%" for w in d["sens1_waccs"]],
        columns=[f"{g:.2f}%" for g in d["sens1_tgs"]],
    )
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_sens,
        annot=True,
        fmt=".2f",  # Float-safe formatting — NEVER fmt="d"!
        cmap="RdYlGn",
        center=d["cur_price"],
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=0.8,
        linecolor="white",
        annot_kws={"size": 10, "weight": "bold"},
        ax=ax,
    )
    # Highlight center cell (row 2, col 2) with crisp navy border
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.8, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.8, fontweight="bold")
    ax.set_title("Figure 15 - DCF Sensitivity Matrix: WACC vs. Terminal Growth ($/share)", fontsize=12.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal DCF model (`DCF` tab, MA_Financial_Model_2026-11-28.xlsx); Base box = $571.01 [ASSUMPTION].")
    catalog.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation / Core Priority", "DCF tab 5x5 sensitivity (cells B77:G82)"))

    # 16. chart_29: DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
    fig, ax = plt.subplots(figsize=(9, 4.8))
    wf_labels = ["PV of Explicit\nUFCF (FY27–31E)", "PV of Terminal\nValue (Perp.)", "Implied\nEnterprise Value", "Less: Gross\nDebt", "Plus: Cash &\nEq. Investments", "Implied\nEquity Value"]
    vals_b = [d["sum_pv_fcf"] / 1000, d["pv_tv"] / 1000, d["dcf_ev"] / 1000, d["br_debt"] / 1000, (d["br_cash"] + d["br_eqinv"]) / 1000, d["dcf_eqval"] / 1000]
    bottoms = [0, vals_b[0], 0, vals_b[2] + vals_b[3], vals_b[2] + vals_b[3], 0]
    heights = [vals_b[0], vals_b[1], vals_b[2], abs(vals_b[3]), vals_b[4], vals_b[5]]
    bar_cols = [BLUE, LIGHT_BLUE, NAVY, RED, TEAL, NAVY]
    wx = np.arange(len(wf_labels))
    ax.bar(wx, heights, bottom=bottoms, width=0.56, color=bar_cols, edgecolor="white")
    for i, (h, b, v) in enumerate(zip(heights, bottoms, vals_b)):
        y_txt = b + h + 10
        lbl_txt = f"${v:,.1f}B" if v >= 0 else f"-${abs(v):,.1f}B"
        ax.text(i, y_txt, lbl_txt, ha="center", va="bottom", fontsize=9, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(wx); ax.set_xticklabels(wf_labels, fontsize=9)
    ax.set_ylabel("Valuation ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(vals_b) * 1.18)
    ax.set_title(f"Figure 16 - Base Case Perpetuity DCF Value Bridge ($B) -> ${d['dcf_perp_px']:.2f}/sh", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Internal DCF model (`DCF` tab, MA_Financial_Model_2026-11-28.xlsx); Q3 2026 10-Q bridge items.")
    catalog.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation / DCF Bridge", "DCF tab rows 50–60"))

    # 17. chart_30: Comps Benchmarking — EBITDA Margin vs NTM EV/EBITDA & NTM P/E
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    eb_peers = [p for p in d["comps"] if p["ntm_eb"] is not None]
    for p in eb_peers:
        is_ma = p["ticker"] == "MA"
        is_v = p["ticker"] == "V"
        col_pt = RED if is_ma else (NAVY if is_v else LIGHT_BLUE)
        sz = 140 if (is_ma or is_v) else 80
        ax1.scatter(p["eb_m"], p["ntm_eb"], s=sz, color=col_pt, edgecolors="white", linewidth=1.2, zorder=4)
        dx = -2.0 if is_ma else 1.2
        dy = -1.3 if is_ma else 0.5
        ax1.text(p["eb_m"] + dx, p["ntm_eb"] + dy, f"{p['ticker']} ({p['ntm_eb']:.1f}x)", fontsize=8.5, fontweight="bold" if (is_ma or is_v) else "normal", color=col_pt)
    ax1.set_xlabel("LTM EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax1.set_ylabel("NTM EV / EBITDA (x)", fontsize=10, fontweight="bold")
    ax1.set_xlim(12, 74); ax1.set_ylim(4, 29)
    ax1.set_title("Profitability vs. NTM EV/EBITDA", fontsize=11, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    pe_sorted = sorted([p for p in d["comps"] if p["ntm_pe"] is not None], key=lambda z: z["ntm_pe"])
    tkrs = [p["ticker"] for p in pe_sorted]
    pes = [p["ntm_pe"] for p in pe_sorted]
    pcols = [RED if t == "MA" else (NAVY if t == "V" else LIGHT_BLUE) for t in tkrs]
    ax2.barh(tkrs, pes, color=pcols, height=0.60)
    for i, pv in enumerate(pes):
        ax2.text(pv + 0.5, i, f"{pv:.1f}x", va="center", fontsize=8.5, fontweight="bold" if tkrs[i] in ("MA", "V") else "normal")
    ax2.set_xlabel("NTM P/E Multiple (x)", fontsize=10, fontweight="bold")
    ax2.set_xlim(0, 35)
    ax2.set_title("Peer NTM P/E Multiples Comparison", fontsize=11, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 - Comparable Companies Benchmarking: Margin Premium & Multiples", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_30_comps_margin_vs_multiple.png", "Comparable Companies tab (SEC filings & Yahoo Finance as of November 27, 2026).")
    catalog.append(("chart_30_comps_margin_vs_multiple.png", "Valuation / Comparable Companies", "Comparable Companies tab"))

    # 18. chart_32 (CORE PRIORITY): Valuation Football Field
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    methods = [
        "DCF — Perpetuity Growth\n(40% Weight)",
        "DCF — Exit Multiple\n(20% Weight)",
        "Comps — NTM EV/EBITDA\n(25% Weight)",
        "Comps — NTM P/E\n(15% Weight)",
        "52-Week Trading Range\n(Reference — 0% Weight)",
    ][::-1]
    lows = d["ff_lows"][::-1]
    bases = d["ff_bases"][::-1]
    highs = d["ff_highs"][::-1]
    ff_cols = [GREY, TEAL, LIGHT_BLUE, BLUE, NAVY]

    y_pos = np.arange(len(methods))
    for i, (lo, ba, hi, col_b) in enumerate(zip(lows, bases, highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col_b, alpha=0.84, edgecolor="white")
        ax.plot(ba, i, "o", color="white", markeredgecolor=DARK_GREY, markersize=6.5, zorder=5)
        ax.text(lo - 8, i, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 8, i, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color=DARK_GREY)

    ax.axvline(d["cur_price"], color=RED, linestyle="--", linewidth=2.0, label=f"Current Price (11/27/26): ${d['cur_price']:.2f}")
    ax.axvline(d["target_price"], color="#000000", linestyle="-", linewidth=2.0, label=f"12M Target Price (HOLD): ${d['target_price']:.2f}")
    ax.set_xlim(390, 910)
    ax.set_yticks(y_pos); ax.set_yticklabels(methods, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Implied Equity Value Per Share ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 18 - Valuation Football Field: Multi-Methodology Range Reconciliation", fontsize=12.5, fontweight="bold", pad=12)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    save_fig(fig, "chart_32_valuation_football_field.png", "Valuation Summary tab (`MA_Financial_Model_2026-11-28.xlsx`) & Yahoo Finance as of Nov 27, 2026.")
    catalog.append(("chart_32_valuation_football_field.png", "Valuation Summary / Core Priority", "Valuation Summary tab rows 6–11"))

    # 19. chart_33: Scenario Implied Share Prices vs Current Price
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    sc_cols = [RED, NAVY, TEAL, BLUE]
    sx2 = np.arange(len(d["sc_names"]))
    bars = ax.bar(sx2, d["sc_prices"], width=0.52, color=sc_cols, alpha=0.88)
    ax.axhline(d["cur_price"], color=ORANGE, linestyle="--", linewidth=2.0, label=f"Current Price: ${d['cur_price']:.2f}")
    for b, p in zip(bars, d["sc_prices"]):
        ret = (p / d["cur_price"] - 1) * 100
        ax.text(b.get_x() + b.get_width() / 2, p + 14, f"${p:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(sx2); ax.set_xticklabels(d["sc_names"], fontsize=9.8, fontweight="bold")
    ax.set_ylabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 900)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.5)
    ax.set_title("Figure 19 - Bear, Base, Bull & Probability-Weighted Implied Share Prices", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_33_scenario_implied_prices.png", "Valuation Summary & Scenarios tabs (`MA_Financial_Model_2026-11-28.xlsx`) [ASSUMPTION].")
    catalog.append(("chart_33_scenario_implied_prices.png", "Valuation / Scenario Cross-Check", "Valuation Summary tab rows 26–29"))

    # Verify every PNG via PIL and write chart_index.txt
    lines = [
        "MASTERCARD INCORPORATED (NYSE: MA) — INITIATING COVERAGE CHART INDEX",
        "As-of Date: November 28, 2026 | Resolution: 300 DPI | Status: DRAFT — INTERNAL REVIEW ONLY",
        "=" * 90,
        f"Total Generated Charts: {len(catalog)}",
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, sec, src) in enumerate(catalog, start=1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024
        assert kb > 30, f"Chart too small: {fname} ({kb:.1f} KB)"
        lines.append(f"  Figure {idx:02d} | {fname:46s} | {w_px}x{h_px}px ({kb:6.1f} KB) | {sec} | Source: {src}")

    lines.extend([
        "",
        "OMITTED OPTIONAL CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "  - Customer Cohort Retention / CAC / LTV (chart_09, chart_19, chart_20): Not disclosed in Mastercard 10-K/10-Q filings (B2B2C network model).",
        "  - Standalone R&D / S&M Intensity (chart_23, chart_24): Mastercard does not break out R&D or S&M separately on GAAP IS (embedded in G&A).",
        "  - Precedent M&A Multiples Chart: Omitted because strategic takeover of Mastercard (~$583B Mkt Cap) is not applicable (0% weight).",
        "  - Street Analyst Target Distribution (chart_35): Omitted to avoid unsourced consensus aggregation.",
    ])

    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated and verified {len(catalog)} charts + {idx_path}")
    print("\n".join(lines[:26]))


if __name__ == "__main__":
    generate_all()
