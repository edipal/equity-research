#!/usr/bin/env python3
"""
MSCI Inc. (NYSE: MSCI) — Publication-Grade Chart Generation Script (20 Charts @ 300 DPI)
Reads reconciled values directly from recalculated MSCI_Financial_Model_2026-11-28.xlsx (data_only=True).
Outputs 20 PNG charts + chart_index.txt into research/companies/MSCI/reports/charts/.
"""

from pathlib import Path
import numpy as np
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
from matplotlib.patches import FancyBboxPatch
import seaborn as sns
from PIL import Image

MODEL_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/MSCI/models/MSCI_Financial_Model_2026-11-28.xlsx")
OUT_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/MSCI/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Cohesive Institutional Color Palette
NAVY   = "#1F4E79"
STEEL  = "#2E75B6"
TEAL   = "#008080"
GOLD   = "#C59B27"
CORAL  = "#C0504D"
GRAY   = "#7F7F7F"
LGRAY  = "#D9D9D9"
BGRAY  = "#F5F7FA"
GREEN  = "#2E7D32"
DARK   = "#1C2833"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 9.5,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.titlecolor": NAVY,
    "axes.labelsize": 9.5,
    "axes.labelcolor": DARK,
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "xtick.color": DARK,
    "ytick.color": DARK,
    "grid.color": "#E5E8EC",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.18,
})

def add_source(fig, text):
    fig.text(0.01, -0.02, f"Source: {text} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.5, color="#666666", style="italic")

def save_fig(fig, fname):
    path = OUT_DIR / fname
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path

def load_model_data():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_wa  = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns (skip LTM col G=7 so timeline is clean annual FY22A-FY31E!)
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    years = [ws_is.cell(4, c).value for c in ann_cols]

    def row_vals(ws, r, cols=ann_cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    data = {
        "years": years,
        "rev_total": row_vals(ws_rev, 23),
        "rev_idx":   row_vals(ws_rev, 9),
        "rev_ana":   row_vals(ws_rev, 13),
        "rev_sc":    row_vals(ws_rev, 17),
        "rev_pa":    row_vals(ws_rev, 21),
        "rev_rec":   row_vals(ws_rev, 27),
        "rev_abf":   row_vals(ws_rev, 28),
        "rev_nr":    row_vals(ws_rev, 29),
        "rev_amer":  row_vals(ws_rev, 35),
        "rev_emea":  row_vals(ws_rev, 36),
        "rev_apac":  row_vals(ws_rev, 37),
        "gm_pct":    [v * 100 for v in row_vals(ws_is, 10)],
        "ebit_m":    [v * 100 for v in row_vals(ws_is, 18)],
        "ebitda_m":  [v * 100 for v in row_vals(ws_is, 20)],
        "ebit":      row_vals(ws_is, 17),
        "ebitda":    row_vals(ws_is, 19),
        "gaap_eps":  row_vals(ws_is, 29),
        "adj_eps":   row_vals(ws_is, 37),
        "dil_shs":   row_vals(ws_is, 28),
        "cfo":       row_vals(ws_cf, 14),
        "fcf":       row_vals(ws_cf, 23),
        "fcf_m":     [v * 100 for v in row_vals(ws_cf, 24)],
        "capex":     [abs(a + b) for a, b in zip(row_vals(ws_cf, 18), row_vals(ws_cf, 19))],
        "acq":       [abs(v) for v in row_vals(ws_cf, 20)],
        "buybacks":  [abs(v) for v in row_vals(ws_cf, 27)],
        "dividends": [abs(v) for v in row_vals(ws_cf, 28)],
        "cur_px":    float(ws_wa["C7"].value),
        "wacc":      float(ws_wa["C24"].value),
        "dil_tsm":   float(ws_wa["C11"].value),
        "target_px": float(ws_val["D10"].value),
        "rating":    str(ws_val["D13"].value),
        "dcf_pv_ufcf": float(ws_dcf["C30"].value),
        "dcf_pv_tv_p": float(ws_dcf["C31"].value),
        "dcf_pv_tv_e": float(ws_dcf["E31"].value),
        "dcf_ev_p":    float(ws_dcf["C32"].value),
        "dcf_ev_e":    float(ws_dcf["E32"].value),
        "dcf_ev_b":    float(ws_dcf["G32"].value),
        "dcf_debt":    float(ws_dcf["C34"].value),
        "dcf_cash":    float(ws_dcf["C36"].value),
        "dcf_eq_b":    float(ws_dcf["G38"].value),
        "dcf_px_p":    float(ws_dcf["C40"].value),
        "dcf_px_e":    float(ws_dcf["E40"].value),
        "dcf_px_b":    float(ws_dcf["G40"].value),
    }

    # Sensitivity grids 3A (Perp) and 3B (Exit)
    data["sens_wacc"] = [float(ws_dcf.cell(52 + j, 1).value) * 100 for j in range(5)]
    data["sens_g"]    = [float(ws_dcf.cell(51, 3 + i).value) * 100 for i in range(5)]
    data["sens_perp"] = np.array([[float(ws_dcf.cell(52 + j, 3 + i).value) for i in range(5)] for j in range(5)])
    data["sens_mult"] = [float(ws_dcf.cell(59, 3 + i).value) for i in range(5)]
    data["sens_exit"] = np.array([[float(ws_dcf.cell(60 + j, 3 + i).value) for i in range(5)] for j in range(5)])

    # Peers + MSCI from Comparable Companies tab
    peers = []
    for r in list(range(6, 13)) + [20]:
        peers.append({
            "name":   str(ws_cmp.cell(r, 1).value),
            "ticker": str(ws_cmp.cell(r, 2).value),
            "ev":     float(ws_cmp.cell(r, 6).value) / 1000.0, # $B
            "rev_g":  float(ws_cmp.cell(r, 8).value) * 100.0,
            "eb_m":   float(ws_cmp.cell(r, 10).value) * 100.0,
            "ev_rev": float(ws_cmp.cell(r, 11).value),
            "ev_eb":  float(ws_cmp.cell(r, 12).value),
            "fwd_pe": float(ws_cmp.cell(r, 13).value),
        })
    data["peers"] = peers
    data["peer_med_eveb"] = float(ws_cmp["L16"].value)
    data["peer_med_pe"]   = float(ws_cmp["M16"].value)

    # Football field from Valuation Summary rows 17-23
    ff = []
    for r in range(17, 24):
        ff.append({
            "label": str(ws_val.cell(r, 1).value),
            "low":   float(ws_val.cell(r, 2).value),
            "mid":   float(ws_val.cell(r, 3).value),
            "high":  float(ws_val.cell(r, 4).value),
        })
    data["ff"] = ff
    return data

def generate_all():
    d = load_model_data()
    manifest = []

    # -------------------------------------------------------------------------
    # CHART 01: 3-Year Stock Price Performance vs. S&P 500 (SPY Indexed)
    # -------------------------------------------------------------------------
    months = [
        "Dec-23","Jan-24","Feb-24","Mar-24","Apr-24","May-24","Jun-24","Jul-24","Aug-24","Sep-24","Oct-24","Nov-24",
        "Dec-24","Jan-25","Feb-25","Mar-25","Apr-25","May-25","Jun-25","Jul-25","Aug-25","Sep-25","Oct-25","Nov-25",
        "Dec-25","Jan-26","Feb-26","Mar-26","Apr-26","May-26","Jun-26","Jul-26","Aug-26","Sep-26","Oct-26","Nov-26"
    ]
    msci_px = [
        565.65, 598.62, 560.97, 560.45, 465.79, 495.18, 481.75, 540.76, 580.59, 582.93, 571.20, 609.63,
        600.01, 596.77, 590.51, 565.50, 545.11, 564.02, 576.74, 561.36, 567.72, 567.41, 588.55, 563.72,
        573.73, 609.22, 571.83, 539.01, 591.41, 631.38, 560.04, 572.24, 570.64, 538.66, 623.38, 637.41
    ]
    spy_px = [
        475.31, 482.88, 508.08, 523.07, 501.98, 527.37, 544.22, 550.81, 563.68, 573.76, 568.64, 602.55,
        586.08, 601.82, 594.18, 559.39, 554.54, 589.39, 617.85, 632.08, 645.05, 666.18, 682.06, 683.39,
        681.92, 691.97, 685.99, 650.34, 718.66, 756.48, 746.77, 747.03, 767.05, 762.63, 755.72, 718.78
    ]
    spy_rebased = [p / spy_px[0] * msci_px[0] for p in spy_px]

    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    x = np.arange(len(months))
    ax.plot(x, msci_px, color=NAVY, linewidth=2.3, label="MSCI Inc. (NYSE: MSCI) — $637.41")
    ax.plot(x, spy_rebased, color=GRAY, linewidth=1.6, linestyle="--", label="S&P 500 (SPY Rebased to MSCI Dec-23)")
    ax.axhline(d["target_px"], color=TEAL, linestyle=":", linewidth=1.5, label=f"12M Price Target: ${d['target_px']:.2f} (HOLD)")
    ax.axhspan(550, 565, color=GREEN, alpha=0.10, label="Preferred Buy Entry Zone ($550–$565)")
    ax.scatter([len(x)-1], [msci_px[-1]], color=NAVY, s=45, zorder=5)
    ax.annotate(f"Nov 27, 2026\n$637.41", xy=(len(x)-1, msci_px[-1]), xytext=(len(x)-6.5, 675),
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0), fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x[::3])
    ax.set_xticklabels(months[::3], rotation=35, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(430, 920)
    ax.grid(True, axis="y")
    ax.set_title("MSCI Inc. — 3-Year Share Price Performance vs. S&P 500 (Dec 2023 – Nov 2026)")
    ax.set_ylabel("Share Price (USD)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.5)
    add_source(fig, "Digrin Monthly Closes & Finviz/Investing.com Close as of Nov 27, 2026")
    save_fig(fig, "chart_01_stock_price_performance.png")
    manifest.append(("chart_01_stock_price_performance.png", "Figure 1: MSCI 3-Year Stock Price Performance vs. S&P 500 (Dec 2023 – Nov 2026)"))

    # -------------------------------------------------------------------------
    # CHART 02: Revenue & YoY Growth (FY2022A – FY2031E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
    x = np.arange(len(d["years"]))
    rev = d["rev_total"]
    yoy = [None] + [(rev[i]/rev[i-1]-1)*100 for i in range(1, len(rev))]
    colors = [NAVY]*4 + [STEEL]*6
    bars = ax1.bar(x, rev, color=colors, width=0.58, zorder=3)
    ax1.axvline(3.5, color=GRAY, linestyle="--", linewidth=1.0)
    ax1.text(1.5, max(rev)*1.05, "Historical Actuals", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.text(6.5, max(rev)*1.05, "Base Case Projections (9.7% 5Y CAGR)", ha="center", fontsize=8.5, fontweight="bold", color=STEEL)
    for b in bars:
        h = b.get_height()
        ax1.text(b.get_x()+b.get_width()/2, h + 85, f"${h:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=GOLD, marker="o", linewidth=2.2, markersize=5.5, label="YoY Growth (%)", zorder=4)
    for xi, yi in zip(x[1:], yoy[1:]):
        ax2.text(xi, yi + 0.7, f"{yi:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color="#8A690E")
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["years"], fontsize=8.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_ylim(0, max(rev)*1.18)
    ax2.set_ylim(0, 22)
    ax1.grid(True, axis="y", zorder=0)
    ax1.set_title("MSCI Consolidated Operating Revenues ($M) & YoY Growth (%) — FY2022A–FY2031E")
    ax1.set_ylabel("Operating Revenues ($M)")
    ax2.set_ylabel("YoY Revenue Growth (%)")
    add_source(fig, "SEC Form 10-K/10-Q & Analyst Base Case Financial Model (MSCI_Financial_Model_2026-11-28.xlsx)")
    save_fig(fig, "chart_02_revenue_and_growth.png")
    manifest.append(("chart_02_revenue_and_growth.png", "Figure 2: Consolidated Operating Revenues ($M) & YoY Growth (%) (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 03: Revenue by Operating Segment (Stacked Area)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    x = np.arange(len(d["years"]))
    ax.stackplot(x, d["rev_idx"], d["rev_ana"], d["rev_sc"], d["rev_pa"],
                 labels=["Index (58.8% LTM)", "Analytics (21.9% LTM)", "Sustainability & Climate (10.7% LTM)", "All Other — Private Assets (8.5% LTM)"],
                 colors=[NAVY, STEEL, TEAL, GOLD], alpha=0.92)
    ax.axvline(3.5, color="white", linestyle="--", linewidth=1.3)
    ax.set_xticks(x)
    ax.set_xticklabels(d["years"], fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax.set_ylim(0, 6200)
    ax.grid(True, axis="y")
    ax.set_title("Operating Revenue Trajectory by Segment ($M) — FY2022A–FY2031E")
    ax.set_ylabel("Operating Revenues ($M)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.5)
    add_source(fig, "SEC Form 10-K/10-Q & Analyst Base Case Model")
    save_fig(fig, "chart_03_revenue_by_segment.png")
    manifest.append(("chart_03_revenue_by_segment.png", "Figure 3: Revenue by Operating Segment Stacked Area (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 04: Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    x = np.arange(len(d["years"]))
    amer = np.array(d["rev_amer"])
    emea = np.array(d["rev_emea"])
    apac = np.array(d["rev_apac"])
    ax.bar(x, amer, color=NAVY, width=0.58, label="Americas (~44–45%)")
    ax.bar(x, emea, bottom=amer, color=STEEL, width=0.58, label="EMEA (~39–40%)")
    ax.bar(x, apac, bottom=amer+emea, color=TEAL, width=0.58, label="Asia & Australia (~15–16%)")
    for xi, tot in zip(x, amer+emea+apac):
        ax.text(xi, tot + 75, f"${tot:,.0f}", ha="center", fontsize=7.8, fontweight="bold", color=DARK)
    ax.axvline(3.5, color=GRAY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(d["years"], fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax.set_ylim(0, 6300)
    ax.grid(True, axis="y")
    ax.set_title("Geographic Revenue Disaggregation ($M) — 55%+ Non-Americas Footprint")
    ax.set_ylabel("Operating Revenues ($M)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.5)
    add_source(fig, "FY2023 & FY2025 Form 10-K Note 13 & Analyst Model")
    save_fig(fig, "chart_04_revenue_by_geography.png")
    manifest.append(("chart_04_revenue_by_geography.png", "Figure 4: Geographic Revenue Disaggregation (Americas, EMEA, Asia & Australia)"))

    # -------------------------------------------------------------------------
    # CHART 05: Revenue Mix — Recurring Subscriptions vs. Asset-Based Fees
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    x = np.arange(len(d["years"]))
    tot = np.array(d["rev_total"])
    p_rec = np.array(d["rev_rec"]) / tot * 100
    p_abf = np.array(d["rev_abf"]) / tot * 100
    p_nr  = np.array(d["rev_nr"])  / tot * 100
    ax.bar(x, p_rec, color=NAVY, width=0.58, label="Recurring Subscriptions (~69–74%)")
    ax.bar(x, p_abf, bottom=p_rec, color=GOLD, width=0.58, label="Asset-Based Fees / ABF (~23–29%)")
    ax.bar(x, p_nr, bottom=p_rec+p_abf, color=LGRAY, width=0.58, label="Non-Recurring (~2–3%)")
    for xi in x:
        ax.text(xi, p_rec[xi]/2, f"{p_rec[xi]:.1f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
        ax.text(xi, p_rec[xi] + p_abf[xi]/2, f"{p_abf[xi]:.1f}%", ha="center", va="center", color=DARK, fontsize=8, fontweight="bold")
    ax.axvline(3.5, color="white", linestyle="--", linewidth=1.2)
    ax.set_xticks(x)
    ax.set_xticklabels(d["years"], fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 108)
    ax.set_title("Revenue Mix by Monetization Type (%) — Recurring Core + Scalable ABF Engine")
    ax.set_ylabel("Share of Operating Revenues (%)")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.10), ncol=3, frameon=False, fontsize=8.5)
    add_source(fig, "SEC Form 10-K/10-Q & Analyst Base Case Model")
    save_fig(fig, "chart_05_revenue_type_mix.png")
    manifest.append(("chart_05_revenue_type_mix.png", "Figure 5: Revenue Composition — Recurring Subscriptions vs. Asset-Based Fees (%)"))

    # -------------------------------------------------------------------------
    # CHART 06: Company Strategic Evolution & M&A Milestones Timeline (1969–2026)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.5, 4.0))
    events = [
        (1969, "Capital Int'l\nGlobal Indexes", 1),
        (1986, "Morgan Stanley\nAcquires Rights", -1),
        (1988, "MSCI EM Index\nLaunched", 1),
        (1998, "Henry Fernandez\nAppointed CEO", -1),
        (2004, "Barra Acquired\n($816M)", 1),
        (2007, "NYSE IPO\n($18/sh)", -1),
        (2010, "RiskMetrics\n($1.55B)", 1),
        (2012, "IPD Real Estate\n($125M)", -1),
        (2021, "Real Capital\nAnalytics ($950M)", 1),
        (2023, "Burgiss ($697M)\n& Trove", -1),
        (2024, "Foxberry Custom\nIndexing", 1),
        (2026, "AI-First & 4 Deals\n(First Street $123M)", -1),
    ]
    xs = np.linspace(0, 11, len(events))
    ax.hlines(0, -0.3, 11.3, color=NAVY, linewidth=2.5, zorder=2)
    for xi, (yr, lbl, side) in zip(xs, events):
        y_off = side * 0.65
        ax.vlines(xi, 0, y_off * 0.72, color=STEEL, linewidth=1.2, zorder=1)
        ax.scatter([xi], [0], color=GOLD if yr in (2007, 2023, 2026) else NAVY, s=65, zorder=4, edgecolors="white", linewidth=1.2)
        ax.text(xi, y_off, f"{yr}\n{lbl}", ha="center", va="bottom" if side > 0 else "top",
                fontsize=7.6, fontweight="bold" if yr >= 2021 else "normal",
                bbox=dict(boxstyle="round,pad=0.25", facecolor=BGRAY if side > 0 else "#EBF3FA", edgecolor=STEEL, lw=0.7))
    ax.set_ylim(-1.45, 1.45)
    ax.set_xlim(-0.7, 11.7)
    ax.axis("off")
    ax.set_title("MSCI Inc. — Six Decades of Institutional Benchmark & M&A Expansion (1969–2026)", pad=10)
    add_source(fig, "MSCI Form 10-K Filings (FY2008–FY2025) & Q3 2026 Form 10-Q Note 5")
    save_fig(fig, "chart_06_company_milestones.png")
    manifest.append(("chart_06_company_milestones.png", "Figure 6: MSCI Strategic Evolution & Landmark M&A Timeline (1969–2026)"))

    # -------------------------------------------------------------------------
    # CHART 07: Segment Run Rate ($M) & Retention Rate (%) as of Q3 2026
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.4))
    segs = ["Index", "Analytics", "Sustainability\n& Climate", "Private Assets\n(PCS + Real Assets)", "Consolidated\nTotal"]
    rr_vals = [2082.7, 793.5, 384.8, 310.9, 3571.9]
    ret_vals = [97.1, 94.3, 91.0, 94.2, 95.0]
    x = np.arange(len(segs))
    bars = ax1.bar(x, rr_vals, color=[NAVY, STEEL, TEAL, GOLD, "#34495E"], width=0.52, zorder=3)
    for b in bars:
        h = b.get_height()
        ax1.text(b.get_x()+b.get_width()/2, h + 70, f"${h:,.0f}M", ha="center", fontsize=8.5, fontweight="bold", color=DARK)
    ax2 = ax1.twinx()
    ax2.plot(x, ret_vals, color=CORAL, marker="D", linewidth=2.2, markersize=7, label="Q3 2026 Retention Rate (%)", zorder=5)
    for xi, rv in zip(x, ret_vals):
        ax2.text(xi, rv + 0.55, f"{rv:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=CORAL)
    ax1.set_xticks(x)
    ax1.set_xticklabels(segs, fontsize=8.8)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_ylim(0, 4200)
    ax2.set_ylim(85, 101)
    ax1.grid(True, axis="y")
    ax1.set_title("Q3 2026 Run Rate ($M) & Retention Rate (%) by Segment — 95.0% Consolidated Stickiness")
    ax1.set_ylabel("Annualized Run Rate ($M)")
    ax2.set_ylabel("Retention Rate (%)")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.5)
    add_source(fig, "MSCI Q3 2026 Earnings Release & Supplement (as of Sep 30, 2026; Oct 20, 2026)")
    save_fig(fig, "chart_07_retention_and_run_rate.png")
    manifest.append(("chart_07_retention_and_run_rate.png", "Figure 7: Q3 2026 Run Rate ($M) & Retention Rate (%) by Operating Segment"))

    # -------------------------------------------------------------------------
    # CHART 08: Equity ETF AUM Linked to MSCI ($B) & Average Fee (bps)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.5))
    qtrs = ["Q1 24","Q2 24","Q3 24","Q4 24","Q1 25","Q2 25","Q3 25","Q4 25","Q1 26","Q2 26","Q3 26"]
    aum  = [1582.6, 1631.9, 1761.8, 1724.7, 1783.1, 2024.6, 2211.0, 2340.7, 2403.0, 2818.0, 2905.0]
    bps  = [2.49, 2.47, 2.45, 2.44, 2.43, 2.42, 2.41, 2.38, 2.35, 2.31, 2.28]
    x = np.arange(len(qtrs))
    bars = ax1.bar(x, aum, color=NAVY, width=0.58, alpha=0.90, label="Period-End Linked Equity ETF AUM ($B)")
    for b in bars:
        h = b.get_height()
        ax1.text(b.get_x()+b.get_width()/2, h + 45, f"${h:,.0f}B", ha="center", fontsize=7.6, fontweight="bold", color=DARK)
    ax2 = ax1.twinx()
    ax2.plot(x, bps, color=CORAL, marker="o", linewidth=2.2, markersize=5.5, label="Period-End Avg Fee (bps)")
    for xi, bv in zip(x[::2], bps[::2]):
        ax2.text(xi, bv + 0.025, f"{bv:.2f}", ha="center", fontsize=8, fontweight="bold", color=CORAL)
    ax1.set_xticks(x)
    ax1.set_xticklabels(qtrs, fontsize=8.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.set_ylim(0, 3450)
    ax2.set_ylim(1.90, 2.75)
    ax1.grid(True, axis="y")
    ax1.set_title("Equity ETF AUM Linked to MSCI Indexes ($B) vs. Fee Realization (bps) — Q1 2024–Q3 2026")
    ax1.set_ylabel("Period-End Equity ETF AUM ($B)")
    ax2.set_ylabel("Average Fee Realization (bps)")
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1+lines2, labels1+labels2, loc="upper left", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.5)
    add_source(fig, "MSCI Quarterly Earnings Releases (Q1 2024 – Q3 2026; Oct 20, 2026); bps interim points interpolated between disclosed periods")
    save_fig(fig, "chart_08_etf_aum_and_bps_fee.png")
    manifest.append(("chart_08_etf_aum_and_bps_fee.png", "Figure 8: Equity ETF AUM Linked to MSCI ($B) & Average Fee Realization (bps)"))

    # -------------------------------------------------------------------------
    # CHART 10: Profitability Margins (Gross, GAAP EBITDA, GAAP EBIT)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.5))
    x = np.arange(len(d["years"]))
    ax.plot(x, d["gm_pct"], color=NAVY, marker="s", linewidth=2.2, label="Gross Margin (excl. D&A)")
    ax.plot(x, d["ebitda_m"], color=TEAL, marker="o", linewidth=2.4, label="GAAP EBITDA Margin (Incl. SBC)")
    ax.plot(x, d["ebit_m"], color=GOLD, marker="^", linewidth=2.2, label="GAAP Operating Margin (EBIT)")
    for xi in [0, 3, 4, 9]:
        ax.text(xi, d["gm_pct"][xi]+1.2, f"{d['gm_pct'][xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(xi, d["ebitda_m"][xi]+1.2, f"{d['ebitda_m'][xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=TEAL)
        ax.text(xi, d["ebit_m"][xi]-2.6, f"{d['ebit_m'][xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#8A690E")
    ax.axvline(3.5, color=GRAY, linestyle="--", linewidth=1.0)
    ax.text(6.5, 48.0, "Disciplined AI Reinvestment Policy:\nModest +20 bps/yr Operating Leverage", ha="center",
            fontsize=8.2, style="italic", color=DARK, bbox=dict(boxstyle="round,pad=0.3", facecolor=BGRAY, edgecolor=LGRAY))
    ax.set_xticks(x)
    ax.set_xticklabels(d["years"], fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(44, 90)
    ax.grid(True, axis="y")
    ax.set_title("MSCI Profitability Margin Profile (%) — Best-in-Class Operating Leverage (FY2022A–FY2031E)")
    ax.set_ylabel("Margin (% of Operating Revenue)")
    ax.legend(loc="lower left", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.5)
    add_source(fig, "SEC Form 10-K/10-Q & Analyst Base Case Model (SBC explicitly retained as expense)")
    save_fig(fig, "chart_10_profitability_margins.png")
    manifest.append(("chart_10_profitability_margins.png", "Figure 9: Gross, GAAP EBITDA & GAAP Operating Margin Trajectory (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 11: Segment Adjusted EBITDA Margin Comparison (FY2025 vs. 9M 2026)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    segs = ["Index", "Consolidated", "Analytics", "Sustainability\n& Climate", "Private Assets"]
    fy25_m = [76.4, 60.8, 47.9, 36.3, 24.9]
    m9_26  = [77.0, 61.2, 45.0, 38.5, 22.2]
    y = np.arange(len(segs))
    h = 0.35
    b1 = ax.barh(y + h/2, fy25_m, height=h, color=STEEL, label="FY2025A")
    b2 = ax.barh(y - h/2, m9_26, height=h, color=NAVY, label="9M 2026A")
    for bars, col in [(b1, STEEL), (b2, NAVY)]:
        for bar in bars:
            w = bar.get_width()
            ax.text(w + 0.9, bar.get_y() + bar.get_height()/2, f"{w:.1f}%", va="center", fontsize=8.3, fontweight="bold", color=col)
    ax.set_yticks(y)
    ax.set_yticklabels(segs, fontsize=9, fontweight="bold")
    ax.invert_yaxis()
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlim(0, 90)
    ax.grid(True, axis="x")
    ax.set_title("Segment Non-GAAP Adjusted EBITDA Margins (%) — Index Generates ~73% of Group EBITDA")
    ax.set_xlabel("Adjusted EBITDA Margin (% of Segment Revenue; Includes SBC)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.5)
    add_source(fig, "MSCI FY2025 Form 10-K & Q3 2026 Earnings Release (Oct 20, 2026)")
    save_fig(fig, "chart_11_segment_ebitda_margins.png")
    manifest.append(("chart_11_segment_ebitda_margins.png", "Figure 10: Segment Adjusted EBITDA Margin Comparison (FY2025A vs. 9M 2026A)"))

    # -------------------------------------------------------------------------
    # CHART 12: Free Cash Flow ($M) & FCF Margin (%) (FY2022A–FY2031E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.5))
    x = np.arange(len(d["years"]))
    w = 0.36
    ax1.bar(x - w/2, d["cfo"], width=w, color=STEEL, alpha=0.85, label="Operating Cash Flow (CFO)")
    b_fcf = ax1.bar(x + w/2, d["fcf"], width=w, color=NAVY, label="Free Cash Flow (FCF)")
    for b in b_fcf:
        h = b.get_height()
        ax1.text(b.get_x()+b.get_width()/2, h + 45, f"${h:,.0f}", ha="center", fontsize=7.4, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, d["fcf_m"], color=TEAL, marker="o", linewidth=2.2, label="FCF Margin (%)")
    for xi, fm in zip(x, d["fcf_m"]):
        ax2.text(xi, fm + 1.3, f"{fm:.1f}%", ha="center", fontsize=7.6, fontweight="bold", color=TEAL)
    ax1.axvline(3.5, color=GRAY, linestyle="--", linewidth=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["years"], fontsize=8.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_ylim(0, 3500)
    ax2.set_ylim(25, 62)
    ax1.grid(True, axis="y")
    ax1.set_title("Operating Cash Flow, Free Cash Flow ($M) & FCF Margin (%) — Structural Cash Engine")
    ax1.set_ylabel("Cash Flow ($M)")
    ax2.set_ylabel("FCF Margin (% of Revenue)")
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.3)
    add_source(fig, "SEC Form 10-K/10-Q & Analyst Base Case Model (FY2026E FCF $1,485M within $1,485–$1,545M guidance)")
    save_fig(fig, "chart_12_fcf_and_conversion.png")
    manifest.append(("chart_12_fcf_and_conversion.png", "Figure 11: Operating Cash Flow, Free Cash Flow ($M) & FCF Margin (%) (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 13: Capital Allocation & Share Count Reduction (FY2022A–FY2031E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.5))
    x = np.arange(len(d["years"]))
    bb  = np.array(d["buybacks"])
    div = np.array(d["dividends"])
    acq = np.array(d["acq"])
    cap = np.array(d["capex"])
    ax1.bar(x, bb, color=NAVY, width=0.56, label="Share Repurchases")
    ax1.bar(x, div, bottom=bb, color=STEEL, width=0.56, label="Cash Dividends")
    ax1.bar(x, acq, bottom=bb+div, color=GOLD, width=0.56, label="Acquisitions (Net)")
    ax1.bar(x, cap, bottom=bb+div+acq, color=LGRAY, width=0.56, label="CapEx & Cap. Software")
    ax2 = ax1.twinx()
    ax2.plot(x, d["dil_shs"], color=CORAL, marker="D", linewidth=2.3, markersize=5.5, label="Diluted Shares (M)")
    for xi in [0, 3, 4, 9]:
        ax2.text(xi, d["dil_shs"][xi] + 1.0, f"{d['dil_shs'][xi]:.1f}M", ha="center", fontsize=8, fontweight="bold", color=CORAL)
    ax1.axvline(3.5, color=GRAY, linestyle="--", linewidth=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["years"], fontsize=8.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax1.set_ylim(0, 3700)
    ax2.set_ylim(58, 86)
    ax1.grid(True, axis="y")
    ax1.set_title("Capital Deployment ($M) & Diluted Share Count Contraction (FY2022A–FY2031E)")
    ax1.set_ylabel("Capital Deployed ($M)")
    ax2.set_ylabel("Weighted-Average Diluted Shares (M)")
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper right", ncol=2, frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8)
    add_source(fig, "SEC Form 10-K/10-Q & Analyst Base Case Model ($4.4B repurchased since Jan 2024)")
    save_fig(fig, "chart_13_capital_allocation.png")
    manifest.append(("chart_13_capital_allocation.png", "Figure 12: Capital Allocation Mix ($M) & Diluted Share Count Contraction"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Trajectories (Revenue & EPS)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.2))
    yrs_sc = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xs = np.arange(len(yrs_sc))
    # Exact trajectories verified from live model Scenarios Case 1 / 2 / 3
    rev_base = d["rev_total"][4:]
    rev_bear = [3542.0, 3609.3, 3751.4, 3891.1, 4027.8, 4160.4]
    rev_bull = [3542.0, 4056.1, 4633.2, 5277.6, 5984.9, 6745.5]
    eps_base = d["gaap_eps"][4:]
    eps_bear = [20.13, 18.21, 19.34, 20.41, 21.46, 22.46]
    eps_bull = [20.13, 24.48, 29.21, 34.60, 40.75, 47.58]

    for ax, b_arr, m_arr, u_arr, title, ylabel, fmt in [
        (ax1, rev_bear, rev_base, rev_bull, "Revenue Scenarios ($M)", "Operating Revenue ($M)", "${x:,.0f}"),
        (ax2, eps_bear, eps_base, eps_bull, "GAAP Diluted EPS Scenarios ($/sh)", "GAAP Diluted EPS ($)", "${x:,.0f}"),
    ]:
        ax.plot(xs, u_arr, color=GREEN, marker="^", linewidth=2.2, label=f"Bull (${u_arr[-1]:,.0f})" if "Rev" in title else f"Bull (${u_arr[-1]:.2f})")
        ax.plot(xs, m_arr, color=NAVY, marker="o", linewidth=2.5, label=f"Base (${m_arr[-1]:,.0f})" if "Rev" in title else f"Base (${m_arr[-1]:.2f})")
        ax.plot(xs, b_arr, color=CORAL, marker="v", linewidth=2.2, linestyle="--", label=f"Bear (${b_arr[-1]:,.0f})" if "Rev" in title else f"Bear (${b_arr[-1]:.2f})")
        ax.fill_between(xs, b_arr, u_arr, color=STEEL, alpha=0.08)
        ax.set_xticks(xs)
        ax.set_xticklabels(yrs_sc, fontsize=8.5)
        ax.yaxis.set_major_formatter(mtick.StrMethodFormatter(fmt))
        ax.grid(True, axis="y")
        ax.set_title(title, fontsize=11)
        ax.set_ylabel(ylabel)
        ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.3)
    fig.suptitle("MSCI Bear / Base / Bull Scenario Trajectories (FY2026E–FY2031E)", fontsize=12.5, fontweight="bold", color=NAVY, y=1.02)
    plt.tight_layout()
    add_source(fig, "MSCI_Financial_Model_2026-11-28.xlsx (Live Case Selector 1=Bear, 2=Base, 3=Bull)")
    save_fig(fig, "chart_14_scenario_revenue_eps.png")
    manifest.append(("chart_14_scenario_revenue_eps.png", "Figure 13: Bear / Base / Bull Scenario Projections — Revenue & GAAP Diluted EPS"))

    # -------------------------------------------------------------------------
    # CHART 15: Long-Term Addressable Market Opportunity (TAM vs. LTM Penetration)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.3))
    cats = ["Global Indexing\n(Equity, FI, Custom)", "Multi-Asset Portfolio\n& Risk Analytics", "Private Markets Data\n& Benchmarks (PCS/RA)", "Sustainability &\nPhysical Climate Risk"]
    tam = [12.0, 10.0, 10.0, 6.0] # $B
    msci_ltm = [2.019, 0.753, 0.293, 0.368]
    y = np.arange(len(cats))
    ax.barh(y, tam, color=LGRAY, height=0.52, label="Estimated Addressable TAM ($B) [ASSUMPTION]")
    ax.barh(y, msci_ltm, color=NAVY, height=0.52, label="MSCI LTM Q3 2026 Revenue ($B)")
    for yi, t, m in zip(y, tam, msci_ltm):
        pen = m / t * 100
        ax.text(t + 0.2, yi, f"TAM: ${t:.0f}B  |  MSCI: ${m:.2f}B ({pen:.1f}% Share)", va="center", fontsize=8.5, fontweight="bold", color=DARK)
    ax.set_yticks(y)
    ax.set_yticklabels(cats, fontsize=8.8, fontweight="bold")
    ax.invert_yaxis()
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_xlim(0, 19.5)
    ax.grid(True, axis="x")
    ax.set_title("MSCI Long-Term Addressable Market Opportunity (~$38B TAM; ~9.0% Current Penetration)")
    ax.set_xlabel("Annual Revenue Opportunity (USD Billions)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.5)
    add_source(fig, "MSCI Investor Presentations, Q3 2026 10-Q & Analyst TAM Estimates [ASSUMPTION]")
    save_fig(fig, "chart_15_tam_penetration.png")
    manifest.append(("chart_15_tam_penetration.png", "Figure 14: Total Addressable Market (TAM) & MSCI Penetration Across Core Franchises"))

    # -------------------------------------------------------------------------
    # CHART 16: Competitive Positioning Scatter (LTM Rev Growth vs. EBITDA Margin)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    for p in d["peers"]:
        is_msci = (p["ticker"] == "MSCI")
        col = NAVY if is_msci else STEEL
        sz = max(90, p["ev"] * 4.5)
        ax.scatter(p["rev_g"], p["eb_m"], s=sz, color=col, alpha=0.88 if is_msci else 0.58,
                   edgecolors=GOLD if is_msci else NAVY, linewidth=2.2 if is_msci else 1.0, zorder=5 if is_msci else 3)
        ox, oy = (0.35, 1.3) if not is_msci else (-1.1, 2.0)
        if p["ticker"] == "ICE": ox, oy = (-0.8, -3.2)
        if p["ticker"] == "SPGI": ox, oy = (0.3, -2.5)
        ax.text(p["rev_g"] + ox, p["eb_m"] + oy, f"{p['ticker']}\n({p['ev_eb']:.1f}x)",
                fontsize=8.5 if is_msci else 8.0, fontweight="bold" if is_msci else "normal",
                color=NAVY if is_msci else DARK, ha="center")
    ax.axhline(51.9, color=GRAY, linestyle=":", linewidth=1.1, label="Peer Median EBITDA Margin (51.9%)")
    ax.axvline(9.0, color=GRAY, linestyle="--", linewidth=1.1, label="Peer Median LTM Rev Growth (9.0%)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlim(3.0, 15.5)
    ax.set_ylim(26, 68)
    ax.grid(True)
    ax.set_title("Competitive Positioning Matrix — Growth vs. Profitability (Bubble = EV; Label = EV/EBITDA)")
    ax.set_xlabel("LTM Operating Revenue Growth (%)")
    ax.set_ylabel("LTM EBITDA Margin (%)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.3)
    add_source(fig, "Finviz Market Data (Nov 27, 2026) & MSCI Q3 2026 Form 10-Q")
    save_fig(fig, "chart_16_competitive_positioning.png")
    manifest.append(("chart_16_competitive_positioning.png", "Figure 15: Competitive Positioning Matrix — LTM Revenue Growth vs. EBITDA Margin"))

    # -------------------------------------------------------------------------
    # CHART 26: Debt Maturity Wall (2027 – 2036, $6,760M Principal)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.2))
    mat_yrs = ["2027", "2028", "2029", "2030", "2031", "2032", "2033", "2034", "2035", "2036"]
    fixed_notes = [0, 0, 1000, 900, 1600, 0, 700, 0, 1250, 500]
    revolver    = [0, 0, 0, 810, 0, 0, 0, 0, 0, 0]
    coupons     = ["", "", "4.000%", "3.625% +\nRevolver", "3.875% /\n3.625%", "", "3.250%", "", "5.250%", "5.150%"]
    x = np.arange(len(mat_yrs))
    ax.bar(x, fixed_notes, color=NAVY, width=0.58, label="Fixed-Rate Senior Notes ($5,950M)")
    ax.bar(x, revolver, bottom=fixed_notes, color=GOLD, width=0.58, label="Revolving Credit Facility ($810M due Aug 2030)")
    for xi, f, r, cp in zip(x, fixed_notes, revolver, coupons):
        tot = f + r
        if tot > 0:
            ax.text(xi, tot + 45, f"${tot:,.0f}M\n{cp}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK)
    ax.annotate("Zero Debt Maturities\nPrior to 2029", xy=(0.5, 100), xytext=(0.5, 1050),
                ha="center", fontsize=8.8, fontweight="bold", color=GREEN,
                bbox=dict(boxstyle="round,pad=0.35", facecolor="#E8F5E9", edgecolor=GREEN),
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.2))
    ax.set_xticks(x)
    ax.set_xticklabels(mat_yrs, fontsize=9)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax.set_ylim(0, 2150)
    ax.grid(True, axis="y")
    ax.set_title("MSCI Debt Maturity Schedule ($6,760M Principal as of Sep 30, 2026) — Fitch BBB- (Positive)")
    ax.set_ylabel("Principal Maturing ($M)")
    ax.legend(loc="upper right", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.3)
    add_source(fig, "MSCI Q3 2026 Form 10-Q Note 7 (Sep 30, 2026) & Fitch Ratings (2026)")
    save_fig(fig, "chart_26_debt_maturity_wall.png")
    manifest.append(("chart_26_debt_maturity_wall.png", "Figure 16: Debt Maturity Profile & Coupon Structure ($6,760M Principal, 2027–2036)"))

    # -------------------------------------------------------------------------
    # CHART 28: Dual 5x5 DCF Sensitivity Heatmaps (Perpetuity & Exit Multiple)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.4))
    w_lbls = [f"{w:.2f}%" for w in d["sens_wacc"]]
    g_lbls = [f"{g:.2f}%" for g in d["sens_g"]]
    m_lbls = [f"{m:.1f}x" for m in d["sens_mult"]]

    sns.heatmap(d["sens_perp"], annot=True, fmt=".1f", cmap="RdYlGn", center=d["cur_px"],
                xticklabels=g_lbls, yticklabels=w_lbls, ax=ax1, cbar_kws={"label": "Implied Price ($)"},
                linewidths=0.6, linecolor="white", annot_kws={"size": 8.5, "weight": "bold"})
    ax1.set_title("Perpetuity DCF ($/sh): WACC vs. Terminal g", fontsize=10.5)
    ax1.set_xlabel("Terminal Perpetuity Growth Rate (g)")
    ax1.set_ylabel("WACC (%)")
    # Highlight center cell (2,2)
    ax1.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.5))

    sns.heatmap(d["sens_exit"], annot=True, fmt=".1f", cmap="RdYlGn", center=d["cur_px"],
                xticklabels=m_lbls, yticklabels=w_lbls, ax=ax2, cbar_kws={"label": "Implied Price ($)"},
                linewidths=0.6, linecolor="white", annot_kws={"size": 8.5, "weight": "bold"})
    ax2.set_title("Exit Multiple DCF ($/sh): WACC vs. Yr10 EV/EBITDA", fontsize=10.5)
    ax2.set_xlabel("Year 10 Exit EV/EBITDA Multiple")
    ax2.set_ylabel("WACC (%)")
    ax2.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.5))

    fig.suptitle(f"10-Year DCF Sensitivity Analysis (Centered on Current Price ${d['cur_px']:.2f}; Box = Base Case)",
                 fontsize=12.0, fontweight="bold", color=NAVY, y=1.02)
    plt.tight_layout()
    add_source(fig, "MSCI_Financial_Model_2026-11-28.xlsx (DCF Tab Tables 3A & 3B live SUMPRODUCT formulas)")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    manifest.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 17: 5x5 DCF Valuation Sensitivity Heatmaps (WACC vs. Terminal g & Exit Multiple)"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Waterfall Bridge (50/50 Blended)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    labels = ["PV of 10Y\nExplicit UFCF", "PV of Terminal\nValue (Blended)", "Implied\nEnterprise Value",
              "Less: Gross\nDebt Principal", "Plus: Cash &\nEquivalents", "Implied\nEquity Value"]
    pv_ufcf = d["dcf_pv_ufcf"] / 1000.0
    pv_tv   = ((d["dcf_pv_tv_p"] + d["dcf_pv_tv_e"]) / 2.0) / 1000.0
    ev      = d["dcf_ev_b"] / 1000.0
    debt    = d["dcf_debt"] / 1000.0 # negative
    cash    = d["dcf_cash"] / 1000.0
    eq      = d["dcf_eq_b"] / 1000.0

    vals    = [pv_ufcf, pv_tv, ev, debt, cash, eq]
    bottoms = [0, pv_ufcf, 0, ev + debt, ev + debt, 0]
    heights = [pv_ufcf, pv_tv, ev, abs(debt), cash, eq]
    cols    = [STEEL, TEAL, NAVY, CORAL, GREEN, "#154360"]

    x = np.arange(len(labels))
    bars = ax.bar(x, heights, bottom=bottoms, color=cols, width=0.56, edgecolor="white", linewidth=0.8)
    for xi, v, bt, ht in zip(x, vals, bottoms, heights):
        y_pos = bt + ht + 1.0
        txt = f"${v:+,.2f}B" if xi in (3, 4) else f"${v:,.2f}B"
        if xi == 5:
            txt += f"\n(${d['dcf_px_b']:.2f}/sh)"
        ax.text(xi, y_pos, txt, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.6, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(0, ev * 1.22)
    ax.grid(True, axis="y")
    ax.set_title("10-Year Blended DCF Enterprise-to-Equity Value Bridge ($B; 72.12M TSM Diluted Shares)")
    ax.set_ylabel("Valuation ($ Billions)")
    add_source(fig, "MSCI_Financial_Model_2026-11-28.xlsx (DCF Tab; WACC 9.43%, Perp 3.25% g / Exit 20.0x)")
    save_fig(fig, "chart_29_dcf_ev_equity_bridge.png")
    manifest.append(("chart_29_dcf_ev_equity_bridge.png", "Figure 18: 10-Year Blended DCF Enterprise-to-Equity Value Waterfall Bridge"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Valuation Multiples Benchmark (LTM EV/EBITDA & Fwd P/E)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.4))
    peers_sorted_eb = sorted(d["peers"], key=lambda z: z["ev_eb"], reverse=True)
    tk1 = [p["ticker"] for p in peers_sorted_eb]
    v1  = [p["ev_eb"] for p in peers_sorted_eb]
    c1  = [NAVY if t == "MSCI" else STEEL for t in tk1]
    ax1.barh(tk1, v1, color=c1, height=0.58)
    ax1.axvline(d["peer_med_eveb"], color=CORAL, linestyle="--", linewidth=1.4, label=f"Peer Median ({d['peer_med_eveb']:.1f}x)")
    for i, val in enumerate(v1):
        ax1.text(val + 0.35, i, f"{val:.1f}x", va="center", fontsize=8.3, fontweight="bold", color=NAVY if tk1[i]=="MSCI" else DARK)
    ax1.invert_yaxis()
    ax1.set_xlim(0, 29.5)
    ax1.grid(True, axis="x")
    ax1.set_title("LTM EV / EBITDA Multiples", fontsize=11)
    ax1.legend(loc="lower right", fontsize=8)

    peers_sorted_pe = sorted(d["peers"], key=lambda z: z["fwd_pe"], reverse=True)
    tk2 = [p["ticker"] for p in peers_sorted_pe]
    v2  = [p["fwd_pe"] for p in peers_sorted_pe]
    c2  = [NAVY if t == "MSCI" else TEAL for t in tk2]
    ax2.barh(tk2, v2, color=c2, height=0.58)
    ax2.axvline(d["peer_med_pe"], color=CORAL, linestyle="--", linewidth=1.4, label=f"Peer Median ({d['peer_med_pe']:.1f}x)")
    for i, val in enumerate(v2):
        ax2.text(val + 0.4, i, f"{val:.1f}x", va="center", fontsize=8.3, fontweight="bold", color=NAVY if tk2[i]=="MSCI" else DARK)
    ax2.invert_yaxis()
    ax2.set_xlim(0, 33.5)
    ax2.grid(True, axis="x")
    ax2.set_title("Forward P / E Multiples", fontsize=11)
    ax2.legend(loc="lower right", fontsize=8)

    fig.suptitle("Public Comparable Companies Valuation Multiples (Synchronized Nov 27, 2026)", fontsize=12.0, fontweight="bold", color=NAVY, y=1.02)
    plt.tight_layout()
    add_source(fig, "Finviz Market Data (Nov 27, 2026) & MSCI_Financial_Model_2026-11-28.xlsx (Comparable Companies Tab)")
    save_fig(fig, "chart_31_peer_valuation_multiples.png")
    manifest.append(("chart_31_peer_valuation_multiples.png", "Figure 19: Peer Group Valuation Multiples — LTM EV/EBITDA & Forward P/E"))

    # -------------------------------------------------------------------------
    # CHART 32: Valuation Football Field Summary
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ff = d["ff"]
    y = np.arange(len(ff))
    bar_cols = [GRAY, CORAL, NAVY, STEEL, TEAL, "#5D6D7E", GOLD]
    for yi, row in enumerate(ff):
        lo, mid, hi = row["low"], row["mid"], row["high"]
        ax.barh(yi, hi - lo, left=lo, height=0.48, color=bar_cols[yi], alpha=0.82, edgecolor=DARK, linewidth=0.6)
        ax.scatter([mid], [yi], color="white", edgecolors=DARK, s=42, zorder=5, linewidth=1.2)
        ax.text(lo - 7, yi, f"${lo:.0f}", va="center", ha="right", fontsize=8.2, fontweight="bold", color=DARK)
        ax.text(hi + 7, yi, f"${hi:.0f}", va="center", ha="left", fontsize=8.2, fontweight="bold", color=DARK)
        ax.text(mid, yi - 0.31, f"${mid:.0f}", va="bottom", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
    ax.axvline(d["cur_px"], color=CORAL, linestyle="--", linewidth=1.8, label=f"Current Price: ${d['cur_px']:.2f}")
    ax.axvline(d["target_px"], color=NAVY, linestyle="-", linewidth=1.8, label=f"12M Target Price: ${d['target_px']:.2f} ({d['rating']})")
    ax.set_yticks(y)
    short_lbls = [
        "52-Week Trading Range",
        "10Y DCF — Perpetuity (g 3.0%–3.5%)",
        "10Y DCF — Exit Multiple (18x–22x)",
        "Comps — FY27E EV/EBITDA (19.5x–25x)",
        "Comps — FY27E P/E (24x–31x)",
        "Comps — FY27E EV/Rev (12x–15.5x)",
        "Street Consensus Target (11B / 1H)"
    ]
    ax.set_yticklabels(short_lbls, fontsize=8.8, fontweight="bold")
    ax.invert_yaxis()
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(390, 845)
    ax.grid(True, axis="x")
    ax.set_title("MSCI Inc. — Valuation Football Field Summary ($/Share; Current $637.41 vs. Target $631.99)")
    ax.set_xlabel("Implied Share Price (USD)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor=LGRAY, fontsize=8.5)
    add_source(fig, "MSCI_Financial_Model_2026-11-28.xlsx (Valuation Summary Tab; Valuation Date Nov 28, 2026)")
    save_fig(fig, "chart_32_valuation_football_field.png")
    manifest.append(("chart_32_valuation_football_field.png", "Figure 20: Valuation Football Field Summary Across Intrinsic & Relative Methodologies"))

    # Write chart_index.txt and verify every PNG opens cleanly via PIL
    idx_lines = [
        "MSCI Inc. (NYSE: MSCI) — Chart Index (Task 4 Deliverables)",
        "Report Date: November 28, 2026 | Resolution: 300 DPI PNG",
        "All financial data reconciled to MSCI_Financial_Model_2026-11-28.xlsx",
        "=" * 80,
    ]
    for fname, caption in manifest:
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w, h = im.size
        idx_lines.append(f"{fname} | {w}x{h}px | {caption}")
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Generated and PIL-verified {len(manifest)} charts + chart_index.txt in {OUT_DIR}")

if __name__ == "__main__":
    generate_all()
