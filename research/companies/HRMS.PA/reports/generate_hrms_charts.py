#!/usr/bin/env python3
"""
Hermès International SCA (HRMS.PA) — Task 4 Publication-Grade Chart Generator
Reads cached values directly from recalculated HRMS_Financial_Model_2026-11-28.xlsx
Generates 20 institutional 300 DPI PNG charts + chart_index.txt
"""

from pathlib import Path
import numpy as np
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
from matplotlib.patches import Patch
import seaborn as sns
from PIL import Image

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/HRMS.PA")
MODEL_PATH = ROOT / "models/HRMS_Financial_Model_2026-11-28.xlsx"
CHART_DIR = ROOT / "reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Color Palette (Navy + Hermès Amber/Terracotta + Slate)
NAVY = "#1B365D"
BLUE = "#3B6EA5"
LIGHT_BLUE = "#7DA2C8"
ORANGE = "#D96B27"
GOLD = "#C89B3C"
GREEN = "#2E7D32"
RED = "#B71C1C"
TEAL = "#2A7B7B"
SLATE = "#5D6D7E"
GRAY = "#95A5A6"
LIGHT_GRAY = "#EAECEE"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "DejaVu Sans", "Liberation Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E7E9",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def style_axes(ax, title, subtitle="", source="Source: Hermès International IFRS filings, Analyst Model (Nov 28, 2026)."):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title(title, fontsize=13, fontweight="bold", color=NAVY, loc="left", pad=22 if subtitle else 12)
    if subtitle:
        ax.text(0.0, 1.02, subtitle, transform=ax.transAxes, fontsize=9.5, color=SLATE, style="italic")
    ax.figure.text(0.01, -0.02, source, fontsize=7.8, color="#666666", style="italic")


def save_chart(fig, filename):
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.22, facecolor="white")
    plt.close(fig)
    with Image.open(out) as im:
        w, h = im.size
    return out, w, h


def load_model_data():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    years = [ws_is.cell(5, c).value for c in range(2, 12)]  # FY2021A..FY2030E
    short_yrs = [y.replace("FY20", "'") for y in years]

    data = {
        "years": years,
        "short_yrs": short_yrs,
        "rev": [ws_is.cell(6, c).value for c in range(2, 12)],
        "rev_yoy": [None] + [ws_rev.cell(14, c).value * 100 for c in range(3, 12)],
        "gm_pct": [ws_is.cell(9, c).value * 100 for c in range(2, 12)],
        "ebit_pct": [ws_is.cell(13, c).value * 100 for c in range(2, 12)],
        "ebitda_pct": [ws_is.cell(30, c).value * 100 for c in range(2, 12)],
        "ni_pct": [ws_is.cell(22, c).value * 100 for c in range(2, 12)],
        "ebit": [ws_is.cell(12, c).value for c in range(2, 12)],
        "adj_ebitda": [ws_is.cell(29, c).value for c in range(2, 12)],
        "group_ni": [ws_is.cell(21, c).value for c in range(2, 12)],
        "eps": [ws_is.cell(35, c).value for c in range(2, 12)],
        "cfo": [ws_cf.cell(12, c).value for c in range(2, 12)],
        "capex": [-ws_cf.cell(14, c).value for c in range(2, 12)],
        "adj_fcf": [ws_cf.cell(28, c).value for c in range(2, 12)],
        "fcf_pct": [ws_cf.cell(29, c).value * 100 for c in range(2, 12)],
        "divs": [-ws_cf.cell(18, c).value for c in range(2, 12)],
        "buybacks": [-ws_cf.cell(20, c).value for c in range(2, 12)],
        "net_cash": [ws_bs.cell(40, c).value for c in range(2, 12)],
        "metiers": {
            ws_rev.cell(r, 1).value: [ws_rev.cell(r, c).value for c in range(2, 12)]
            for r in range(6, 13)
        },
        "geos": {
            ws_rev.cell(r, 1).value: [ws_rev.cell(r, c).value for c in range(2, 12)]
            for r in range(29, 35)
        },
        "current_price": ws_dcf["C7"].value,
        "target_price": ws_val["B8"].value,
        "pv_ufcf": ws_dcf["H29"].value,
        "pv_tv_perp": ws_dcf["C35"].value,
        "pv_tv_exit": ws_dcf["D35"].value,
        "ev_perp": ws_dcf["C36"].value,
        "ev_exit": ws_dcf["D36"].value,
        "net_bridge": ws_dcf["H36"].value,
        "eq_perp": ws_dcf["C43"].value,
        "eq_exit": ws_dcf["D43"].value,
        "price_perp": ws_dcf["C44"].value,
        "price_exit": ws_dcf["D44"].value,
        "dil_shares": ws_dcf["C11"].value,
        "sens_waccs": [ws_dcf.cell(r, 2).value * 100 for r in range(51, 56)],
        "sens_gs": [ws_dcf.cell(50, c).value * 100 for c in range(3, 8)],
        "sens_perp": [[ws_dcf.cell(r, c).value for c in range(3, 8)] for r in range(51, 56)],
        "sens_mults": [ws_dcf.cell(59, c).value for c in range(3, 8)],
        "sens_exit": [[ws_dcf.cell(r, c).value for c in range(3, 8)] for r in range(60, 65)],
        "peers": [],
        "ff": [],
        "scen_prices": [ws_val["F33"].value, ws_val["F34"].value, ws_val["F35"].value],
    }
    for r in range(7, 14):
        data["peers"].append({
            "name": ws_comps.cell(r, 1).value.split(" ")[0] if "LVMH" in ws_comps.cell(r, 1).value else (
                "Richemont" if "Richemont" in ws_comps.cell(r, 1).value else (
                    "Brunello Cucinelli" if "Cucinelli" in ws_comps.cell(r, 1).value else ws_comps.cell(r, 1).value.split(" ")[0]
                )
            ),
            "ticker": ws_comps.cell(r, 2).value,
            "cagr": ws_comps.cell(r, 8).value * 100,
            "ebitda_m": ws_comps.cell(r, 10).value * 100,
            "ebit_m": ws_comps.cell(r, 11).value * 100,
            "ev_ebitda": ws_comps.cell(r, 13).value,
            "fwd_pe": ws_comps.cell(r, 15).value,
            "mkt_cap": ws_comps.cell(r, 5).value / 1000.0,
        })
    # Add Hermès as subject
    data["hrms_comp"] = {
        "name": "Hermès (HRMS.PA)",
        "cagr": ws_comps["H21"].value * 100,
        "ebitda_m": ws_comps["J21"].value * 100,
        "ebit_m": ws_comps["K21"].value * 100,
        "ev_ebitda": ws_comps["M21"].value,
        "fwd_pe": ws_comps["O21"].value,
        "mkt_cap": ws_comps["E21"].value / 1000.0,
    }
    data["peer_med_ev_eb"] = ws_comps["M17"].value
    data["peer_75_ev_eb"] = ws_comps["M16"].value
    data["peer_med_pe"] = ws_comps["O17"].value
    data["peer_75_pe"] = ws_comps["O16"].value

    for r in range(24, 30):
        data["ff"].append((
            ws_val.cell(r, 1).value,
            ws_val.cell(r, 2).value,
            ws_val.cell(r, 3).value,
            ws_val.cell(r, 4).value,
        ))
    return data


def generate_all():
    d = load_model_data()
    manifest = []

    def reg(fn, desc, sec):
        manifest.append((fn, desc, sec))

    # ── Chart 01: Stock Price Performance (Nov 2024 – Nov 2026, Verified Digrin/Euronext) ──
    months = [
        "Nov'24", "Dec'24", "Jan'25", "Feb'25", "Mar'25", "Apr'25", "May'25", "Jun'25",
        "Jul'25", "Aug'25", "Sep'25", "Oct'25", "Nov'25", "Dec'25", "Jan'26", "Feb'26",
        "Mar'26", "Apr'26", "May'26", "Jun'26", "Jul'26", "Aug'26", "Sep'26", "Oct'26", "Nov'26"
    ]
    prices = [
        2065, 2322, 2724, 2737, 2411, 2391, 2428, 2299,
        2151, 2091, 2083, 2149, 2100, 2122, 2029, 2049,
        1609, 1623.5, 1620, 1598, 1531.5, 1581, 1336.5, 1293.5, 1283.5
    ]
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    x = np.arange(len(months))
    ax.plot(x, prices, color=NAVY, linewidth=2.4, marker="o", markersize=4, label="Hermès (RMS.PA / HRMS.PA)")
    ax.fill_between(x, prices, min(prices) - 120, color=LIGHT_BLUE, alpha=0.16)
    ax.axhline(d["target_price"], color=ORANGE, linestyle="--", linewidth=1.8, label=f"12M Blended Target Price: €{d['target_price']:,.2f} (+12.6%, Hold)")
    ax.axhline(1220.0, color=GREEN, linestyle=":", linewidth=1.4, label="Committee Entry / Buy Zone: ≤ €1,220–€1,250")
    ax.annotate("Peak: €2,737\n(Feb 2025)", xy=(3, 2737), xytext=(5.5, 2740),
                arrowprops=dict(arrowstyle="->", color=SLATE), fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate("Current: €1,283.50\n(-44.2% vs 52W High)", xy=(24, 1283.5), xytext=(17.5, 1120),
                arrowprops=dict(arrowstyle="->", color=RED), fontsize=8.5, fontweight="bold", color=RED)
    ax.set_xticks(x[::2])
    ax.set_xticklabels(months[::2], fontsize=8.5, rotation=25)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    ax.set_ylim(1000, 2950)
    ax.legend(loc="upper right", frameon=True, fontsize=8.5)
    style_axes(ax, "Hermès International (HRMS.PA) — 24-Month Share Price Performance",
               "Monthly Closing Price (EUR, Euronext Paris) vs. 12M Target Price & Entry Zone",
               "Source: Euronext Paris / Digrin monthly closes; StockAnalysis Nov 27, 2026 close (€1,283.50).")
    save_chart(fig, "chart_01_stock_price_performance.png")
    reg("chart_01_stock_price_performance.png", "24M Share Price Performance vs. 12M Target Price & Entry Zone", "Page 1 / Cover")

    # ── Chart 02: Revenue Trajectory & YoY Growth (FY21A–FY30E) ──
    fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
    x = np.arange(len(d["short_yrs"]))
    colors = [NAVY] * 5 + [BLUE] * 5
    bars = ax1.bar(x, [v / 1000 for v in d["rev"]], color=colors, width=0.62, label="Consolidated Revenue (€B)")
    for b, v in zip(bars, d["rev"]):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.35, f"€{v/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.axvline(4.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.text(4.65, 23.2, "Forecast (Base Case) →", fontsize=8.5, color=BLUE, fontweight="bold")
    ax1.set_ylabel("Revenue (€ Billions)", fontsize=9.5, color=NAVY, fontweight="bold")
    ax1.set_ylim(0, 26)
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["short_yrs"], fontsize=9)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    valid_x = x[1:]
    valid_g = d["rev_yoy"][1:]
    ax2.plot(valid_x, valid_g, color=ORANGE, marker="o", linewidth=2.2, label="YoY Revenue Growth (%)")
    for xi, gi in zip(valid_x, valid_g):
        ax2.text(xi, gi + 1.4, f"{gi:.1f}%", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 36)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5, frameon=True)
    style_axes(ax1, "Consolidated Revenue & Growth Trajectory (FY2021A–FY2030E)",
               "Base Case 5Y CAGR: +7.1% (€16.0B FY25A → €22.6B FY30E) | Historical Actuals vs. Projections")
    save_chart(fig, "chart_02_revenue_and_growth.png")
    reg("chart_02_revenue_and_growth.png", "Consolidated Revenue (€B) and YoY Growth (%) FY21A–FY30E", "Financial Analysis")

    # ── Chart 03: Revenue by Métier Stacked Area (FY21A–FY30E) ──
    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    m_keys = list(d["metiers"].keys())
    m_short = ["Leather Goods & Saddlery", "Ready-to-Wear & Acc.", "Jewellery & Home (Other)", "Silk & Textiles", "Watches", "Perfume & Beauty", "Other Products"]
    m_vals = [[v / 1000 for v in d["metiers"][k]] for k in m_keys]
    m_cols = [NAVY, ORANGE, BLUE, GOLD, TEAL, LIGHT_BLUE, GRAY]
    ax.stackplot(x, m_vals, labels=m_short, colors=m_cols, alpha=0.92)
    ax.axvline(4, color="white", linestyle="--", linewidth=1.3)
    ax.text(4.12, 21.5, "Forecast →", fontsize=8.5, color=NAVY, fontweight="bold", bbox=dict(facecolor="white", alpha=0.8, edgecolor="none"))
    ax.set_xticks(x)
    ax.set_xticklabels(d["short_yrs"], fontsize=9)
    ax.set_ylabel("Revenue (€ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 25)
    ax.legend(loc="upper left", fontsize=8, ncol=2, frameon=True)
    style_axes(ax, "Revenue Evolution by Artisanal Métier (FY2021A–FY2030E)",
               "Leather Goods Expands from 44.2% (FY25A) to 48.0% (FY30E) Supported by 28 French Workshops")
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png")
    reg("chart_03_revenue_by_product_stacked_area.png", "Revenue by Artisanal Métier Stacked Area (FY21A–FY30E)", "Company 101 / Products")

    # ── Chart 04: Revenue by Geography Stacked Bar (FY21A–FY30E) ──
    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    g_keys = list(d["geos"].keys())
    g_cols = [NAVY, ORANGE, BLUE, GOLD, TEAL, GRAY]
    bottom = np.zeros(len(x))
    for idx, gk in enumerate(g_keys):
        vals = np.array(d["geos"][gk]) / 1000.0
        ax.bar(x, vals, bottom=bottom, width=0.62, label=gk, color=g_cols[idx])
        bottom += vals
    ax.axvline(4.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(d["short_yrs"], fontsize=9)
    ax.set_ylabel("Revenue (€ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 26)
    ax.legend(loc="upper left", fontsize=8, ncol=2, frameon=True)
    style_axes(ax, "Geographic Revenue Mix Evolution (FY2021A–FY2030E)",
               "Americas Gains Share (19.2% → 22.0%) While Asia-Pacific Ex-Japan Stabilizes Near ~40%")
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    reg("chart_04_revenue_by_geography_stacked_bar.png", "Geographic Revenue Stacked Bar (FY21A–FY30E)", "Company 101 / Geography")

    # ── Chart 05: Q3 2026 & 9M 2026 cFX Growth Breakdown (Divergence Story!) ──
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.5))
    m_lbls = ["Leather Goods", "Other Products", "Perfume & Beauty", "Silk & Textiles", "Jewellery & Home", "Ready-to-Wear", "Watches"]
    q3_m = [10.8, 10.5, 7.5, 1.4, -1.1, -2.0, -6.0]
    m_bar_c = [GREEN if v >= 0 else RED for v in q3_m]
    y1 = np.arange(len(m_lbls))
    ax1.barh(y1, q3_m, color=m_bar_c, height=0.6)
    ax1.axvline(0, color="black", linewidth=0.8)
    for yi, v in zip(y1, q3_m):
        ax1.text(v + (0.4 if v >= 0 else -0.4), yi, f"{v:+.1f}%", va="center", ha="left" if v >= 0 else "right", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(y1)
    ax1.set_yticklabels(m_lbls, fontsize=8.5)
    ax1.invert_yaxis()
    ax1.set_xlim(-9, 14.5)
    ax1.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Q3 2026 cFX Growth by Métier", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    g_lbls = ["Americas", "Japan", "Europe ex-FR", "France", "APAC ex-JP", "Middle East/Oth"]
    m9_g = [13.1, 10.5, 9.0, 2.4, 1.6, -4.3]
    g_bar_c = [BLUE if v >= 0 else RED for v in m9_g]
    y2 = np.arange(len(g_lbls))
    ax2.barh(y2, m9_g, color=g_bar_c, height=0.6)
    ax2.axvline(0, color="black", linewidth=0.8)
    for yi, v in zip(y2, m9_g):
        ax2.text(v + (0.4 if v >= 0 else -0.4), yi, f"{v:+.1f}%", va="center", ha="left" if v >= 0 else "right", fontsize=8.5, fontweight="bold")
    ax2.set_yticks(y2)
    ax2.set_yticklabels(g_lbls, fontsize=8.5)
    ax2.invert_yaxis()
    ax2.set_xlim(-8, 16.5)
    ax2.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("9M 2026 cFX Growth by Region", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("2026 Demand Bifurcation: Leather & Americas Surge While Non-Leather & China Soften", fontsize=12.5, fontweight="bold", color=NAVY, y=1.02)
    fig.text(0.01, -0.04, "Source: Hermès Q3 2026 Sales Press Release (Oct 22, 2026). Constant exchange rates (cFX); Group Q3 +4.3% cFX, 9M +5.5% cFX.", fontsize=8, color="#666666", style="italic")
    fig.tight_layout()
    save_chart(fig, "chart_05_q3_9m26_metier_geo_growth.png")
    reg("chart_05_q3_9m26_metier_geo_growth.png", "Q3 2026 Métier & 9M 2026 Regional cFX Growth Bifurcation", "Company 101 / Recent Trends")

    # ── Chart 06: Quarterly Sales Momentum (Q1 2025 – Q3 2026) ──
    qs = ["Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
    q_rev = [4129, 3905, 3882, 4086, 4158, 4005, 4096]
    q_cfx = [7.2, 9.0, 9.6, 9.8, 6.4, 5.8, 4.3]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.4))
    xq = np.arange(len(qs))
    bars = ax1.bar(xq, q_rev, width=0.55, color=[NAVY]*4 + [BLUE]*3, label="Quarterly Revenue (€M)")
    for b, v in zip(bars, q_rev):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 60, f"€{v:,}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 5000)
    ax1.set_ylabel("Quarterly Revenue (€M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(xq)
    ax1.set_xticklabels(qs, fontsize=9)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xq, q_cfx, color=ORANGE, marker="s", linewidth=2.2, label="Constant FX Growth (%)")
    for xi, gi in zip(xq, q_cfx):
        ax2.text(xi, gi + 0.55, f"+{gi:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 14)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("cFX Growth (% YoY)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=8.5)
    style_axes(ax1, "Quarterly Revenue & Constant-FX Growth Deceleration (Q1 2025 – Q3 2026)",
               "Sequential Moderation from +9.8% (Q4'25) to +4.3% (Q3'26) Explains 2026 Valuation Reset",
               "Source: Hermès Quarterly Sales Releases (FY2025–Q3 2026).")
    save_chart(fig, "chart_06_quarterly_revenue_momentum.png")
    reg("chart_06_quarterly_revenue_momentum.png", "Quarterly Revenue (€M) & cFX Growth Deceleration (Q1'25–Q3'26)", "Financial Analysis")

    # ── Chart 07: Margin Profile Evolution (Gross, EBITDA, EBIT, Net Margin FY21A–FY30E) ──
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    ax.plot(x, d["gm_pct"], color=NAVY, marker="o", linewidth=2.3, label="Gross Margin (%)")
    ax.plot(x, d["ebitda_pct"], color=BLUE, marker="s", linewidth=2.1, label="Adjusted EBITDA Margin (%)")
    ax.plot(x, d["ebit_pct"], color=ORANGE, marker="^", linewidth=2.3, label="Recurring EBIT Margin (%)")
    ax.plot(x, d["ni_pct"], color=GREEN, marker="D", linewidth=2.0, label="Group Net Margin (%)")
    ax.axvline(4.5, color=SLATE, linestyle="--", linewidth=1.1)
    for idx_pt in (0, 4, 5, 9):
        ax.text(idx_pt, d["gm_pct"][idx_pt] + 1.5, f"{d['gm_pct'][idx_pt]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(idx_pt, d["ebit_pct"][idx_pt] - 3.3, f"{d['ebit_pct'][idx_pt]:.1f}%", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
        ax.text(idx_pt, d["ni_pct"][idx_pt] - 3.3, f"{d['ni_pct'][idx_pt]:.1f}%", ha="center", fontsize=8, color=GREEN, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(d["short_yrs"], fontsize=9)
    ax.set_ylim(20, 80)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower left", ncol=2, fontsize=8.5, frameon=True)
    style_axes(ax, "Profitability & Margin Evolution (FY2021A–FY2030E)",
               "Industry-Leading >40% EBIT Margins; Net Margin Temporarily Dipped in FY25–26E on French Tax Surtax")
    save_chart(fig, "chart_07_margin_profile_evolution.png")
    reg("chart_07_margin_profile_evolution.png", "Gross, Adjusted EBITDA, EBIT, and Net Margin Evolution (FY21A–FY30E)", "Financial Analysis")

    # ── Chart 08: Free Cash Flow & Conversion (CFO, CapEx, Adjusted FCF) ──
    fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
    w = 0.27
    ax1.bar(x - w, [v/1000 for v in d["cfo"]], width=w, color=NAVY, label="Operating Cash Flow (€B)")
    ax1.bar(x, [v/1000 for v in d["adj_fcf"]], width=w, color=GREEN, label="Adjusted FCF (€B)")
    ax1.bar(x + w, [v/1000 for v in d["capex"]], width=w, color=ORANGE, label="Operating CapEx (€B)")
    ax1.axvline(4.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["short_yrs"], fontsize=9)
    ax1.set_ylabel("€ Billions", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 10.5)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, d["fcf_pct"], color=GOLD, marker="o", linewidth=2.2, label="Adjusted FCF Margin (%)")
    ax2.set_ylim(15, 38)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Adjusted FCF Margin (%)", fontsize=9.5, fontweight="bold", color=GOLD)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=8.3)
    style_axes(ax1, "Cash Flow Generation, CapEx & Adjusted FCF Margin (FY2021A–FY2030E)",
               "Adjusted FCF Scales from €3.9B (FY25A) to €6.8B (FY30E) at ~30% FCF Margin")
    save_chart(fig, "chart_08_fcf_and_cash_conversion.png")
    reg("chart_08_fcf_and_cash_conversion.png", "CFO, CapEx, Adjusted FCF & FCF Margin (FY21A–FY30E)", "Financial Analysis")

    # ── Chart 09: Net Cash Fortress & Shareholder Capital Returns ──
    fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
    ax1.bar(x, [v/1000 for v in d["net_cash"]], width=0.58, color=[NAVY]*5 + [LIGHT_BLUE]*5, alpha=0.88, label="Restated Net Cash (€B)")
    for xi, nc in zip(x, d["net_cash"]):
        ax1.text(xi, nc/1000 + 0.5, f"€{nc/1000:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.axvline(4.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["short_yrs"], fontsize=9)
    ax1.set_ylabel("Restated Net Cash (€B)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 32)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    tot_ret = [(dv + bb)/1000 for dv, bb in zip(d["divs"], d["buybacks"])]
    ax2.plot(x, tot_ret, color=ORANGE, marker="o", linewidth=2.2, label="Dividends + Buybacks (€B)")
    ax2.set_ylim(0, 5.0)
    ax2.set_ylabel("Capital Returned (€B)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5)
    style_axes(ax1, "Fortress Balance Sheet: Restated Net Cash & Shareholder Returns (FY21A–FY30E)",
               "Zero Net Leverage; Net Cash Compounds Beyond €25B+ Unless Additional Special Dividends Paid")
    save_chart(fig, "chart_09_net_cash_and_capital_returns.png")
    reg("chart_09_net_cash_and_capital_returns.png", "Restated Net Cash Fortress & Capital Returns (FY21A–FY30E)", "Financial Analysis")

    # ── Chart 10: Artisan Headcount & French Leather Workshop Expansion Pipeline ──
    w_yrs = ["2021", "2022", "2023", "2024", "2025", "2026E", "2027E", "2028E", "2030E"]
    workshops = [19, 21, 22, 23, 24, 25, 26, 27, 28]
    emp_k = [17.6, 19.7, 22.0, 25.2, 26.5, 27.6, 28.8, 30.0, 32.5]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.5))
    xw = np.arange(len(w_yrs))
    bars = ax1.bar(xw, workshops, width=0.55, color=[NAVY]*6 + [ORANGE]*3, label="French Leather Goods Workshops")
    for b, v in zip(bars, workshops):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.4, str(v), ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.annotate("2025: L'Isle-d'Espagnac\n2026: Loupes", xy=(5, 25), xytext=(2.8, 28.5),
                 arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8, color=NAVY)
    ax1.annotate("Pipeline:\n'27 Charleville-Mézières\n'28 Colombelles\n'30 Les Andelys", xy=(7, 27), xytext=(5.5, 16),
                 arrowprops=dict(arrowstyle="->", color=ORANGE), fontsize=8, color=ORANGE, fontweight="bold",
                 bbox=dict(facecolor="white", alpha=0.9, edgecolor=ORANGE))
    ax1.set_xticks(xw)
    ax1.set_xticklabels(w_yrs, fontsize=9)
    ax1.set_ylim(0, 34)
    ax1.set_ylabel("Number of Leather Workshops", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xw, emp_k, color=TEAL, marker="o", linewidth=2.2, label="Total Employees (Thousands)")
    ax2.set_ylim(10, 38)
    ax2.set_ylabel("Total Employees (000s)", fontsize=9.5, fontweight="bold", color=TEAL)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3)
    style_axes(ax1, "Artisanal Capacity Moat: French Leather Workshops & Workforce (2021–2030E)",
               "Disciplined +6%–7% Annual Leather Volume Expansion Underwritten by Concrete Workshop CapEx",
               "Source: Hermès FY2021–FY2025 URDs, H1 2026 Interim Report (27,107 staff at June 30, 2026), Analyst projections.")
    save_chart(fig, "chart_10_artisan_workshop_capacity.png")
    reg("chart_10_artisan_workshop_capacity.png", "French Leather Workshops (25→28) & Global Workforce Growth", "Company 101 / Moat")

    # ── Chart 11: Birkin 25 & Kelly 25 Pricing Power vs. Secondary Resale Arbitrage ──
    models_p = ["Birkin 25\n(Europe, €)", "Birkin 25\n(US, $)", "Kelly 25\n(US, $)", "Mini Kelly 20\n(US, $)"]
    p2022 = [7400, 10400, 10900, 8500]
    p2026 = [9600, 13500, 13700, 11400]
    resale_mid = [21000, 25000, 24500, 28000]
    fig, ax = plt.subplots(figsize=(9.0, 4.5))
    xp = np.arange(len(models_p))
    w = 0.26
    b1 = ax.bar(xp - w, p2022, width=w, color=LIGHT_BLUE, label="2022 Retail Price")
    b2 = ax.bar(xp, p2026, width=w, color=NAVY, label="Jan 2026 Retail Price")
    b3 = ax.bar(xp + w, resale_mid, width=w, color=ORANGE, label="2026 Secondary Resale Midpoint")
    for bi, vals in [(b2, p2026), (b3, resale_mid)]:
        for bar, v in zip(bi, vals):
            ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 450, f"{v:,.0f}", ha="center", fontsize=8, fontweight="bold")
    for idx_m in range(len(models_p)):
        prem = (resale_mid[idx_m] / p2026[idx_m] - 1) * 100
        ax.text(xp[idx_m] + w, resale_mid[idx_m] + 1900, f"+{prem:.0f}%\nvs Retail", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax.set_xticks(xp)
    ax.set_xticklabels(models_p, fontsize=9)
    ax.set_ylim(0, 34000)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
    ax.set_ylabel("Price (Local Currency: € or $)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.5)
    style_axes(ax, "Unmatched Latent Pricing Power: 2026 Retail vs. Secondary Resale Prices",
               "60%–150%+ Secondary Market Arbitrage Protects Primary Demand & Multi-Year Pricing Runway",
               "Source: PurseBop & Sotheby's 2026 Hermès Price Guides (Feb 2026); Madison Avenue Couture secondary midpoints.")
    save_chart(fig, "chart_11_birkin_kelly_pricing_power.png")
    reg("chart_11_birkin_kelly_pricing_power.png", "Birkin 25 / Kelly 25 / Mini Kelly 2022–2026 Retail vs. Resale Premium", "Company 101 / Pricing")

    # ── Chart 12: Global Personal Luxury Goods (PLG) TAM vs Hermès Market Share ──
    t_yrs = ["2021", "2022", "2023", "2024", "2025", "2026E", "2027E", "2030E"]
    plg_tam = [288, 345, 369, 364, 358, 369, 378, 430]
    hrms_sh = [8.98/288*100, 11.60/345*100, 13.43/369*100, 15.17/364*100, 16.00/358*100,
               d["rev"][5]/1000/369*100, d["rev"][6]/1000/378*100, d["rev"][9]/1000/430*100]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.5))
    xt = np.arange(len(t_yrs))
    ax1.bar(xt, plg_tam, width=0.55, color=LIGHT_BLUE, alpha=0.8, label="Global Personal Luxury Goods TAM (€B)")
    ax1.set_xticks(xt)
    ax1.set_xticklabels(t_yrs, fontsize=9)
    ax1.set_ylabel("Global PLG TAM (€ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 500)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xt, hrms_sh, color=ORANGE, marker="o", linewidth=2.4, label="Hermès Share of Global PLG (%)")
    for xi, si in zip(xt, hrms_sh):
        ax2.text(xi, si + 0.18, f"{si:.2f}%", ha="center", fontsize=8.3, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("Hermès PLG Market Share (%)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(2.0, 6.2)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5)
    style_axes(ax1, "Global Personal Luxury Goods (PLG) Market vs. Hermès Share Expansion",
               "Consistent Share Gains Through the 2024–2025 Luxury Recession (3.1% → 4.5% → 5.3% by 2030E)",
               "Source: Bain & Company–Altagamma Luxury Study (Nov 2025/Nov 2026); Hermès filings & Analyst Model.")
    save_chart(fig, "chart_12_luxury_tam_and_share.png")
    reg("chart_12_luxury_tam_and_share.png", "Global Personal Luxury Goods TAM (€B) & Hermès Market Share (%)", "Industry & TAM")

    # ── Chart 13: Bear / Base / Bull Scenario Trajectories (Revenue & Diluted EPS) ──
    sy = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xs = np.arange(len(sy))
    rev_bear = [16.00, 16.27, 16.92, 17.67, 18.47, 19.31]
    rev_base = [v / 1000 for v in d["rev"][4:]]
    rev_bull = [16.00, 16.85, 18.71, 20.89, 23.21, 25.67]
    eps_bear = [43.07, 41.86, 45.67, 48.00, 50.23, 52.57]
    eps_base = d["eps"][4:]
    eps_bull = [43.07, 45.71, 56.73, 64.78, 73.14, 82.21]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.4))
    ax1.plot(xs, rev_bull, color=GREEN, marker="^", linewidth=2.2, label="Bull (9.9% CAGR)")
    ax1.plot(xs, rev_base, color=NAVY, marker="o", linewidth=2.4, label="Base (7.1% CAGR)")
    ax1.plot(xs, rev_bear, color=RED, marker="v", linewidth=2.2, label="Bear (3.8% CAGR)")
    ax1.fill_between(xs, rev_bear, rev_bull, color=LIGHT_BLUE, alpha=0.14)
    ax1.set_xticks(xs); ax1.set_xticklabels(sy, fontsize=8.5)
    ax1.set_ylabel("Revenue (€B)", fontweight="bold", color=NAVY)
    ax1.set_title("Revenue Scenarios (€B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=8.3)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(xs, eps_bull, color=GREEN, marker="^", linewidth=2.2, label="Bull (€82.21 FY30E)")
    ax2.plot(xs, eps_base, color=NAVY, marker="o", linewidth=2.4, label="Base (€68.91 FY30E)")
    ax2.plot(xs, eps_bear, color=RED, marker="v", linewidth=2.2, label="Bear (€52.57 FY30E)")
    ax2.fill_between(xs, eps_bear, eps_bull, color=LIGHT_BLUE, alpha=0.14)
    ax2.set_xticks(xs); ax2.set_xticklabels(sy, fontsize=8.5)
    ax2.set_ylabel("Diluted EPS (€)", fontweight="bold", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}"))
    ax2.set_title("Diluted EPS Scenarios (€)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", fontsize=8.3)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Operating Scenario Fan: Bear vs. Base vs. Bull Projections (FY2025A–FY2030E)", fontsize=12.5, fontweight="bold", color=NAVY, y=1.02)
    fig.text(0.01, -0.04, "Source: Hermès Financial Model (Scenarios tab verified across Case = 1, 2, 3 via LibreOffice recalculation).", fontsize=8, color="#666666", style="italic")
    fig.tight_layout()
    save_chart(fig, "chart_13_scenario_comparison.png")
    reg("chart_13_scenario_comparison.png", "Bear / Base / Bull Revenue (€B) and Diluted EPS (€) Fan", "Scenarios")

    # ── Chart 14: Luxury Peer Operating Quality Matrix (EBIT Margin vs 3Y Fwd Rev CAGR) ──
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    all_p = d["peers"] + [d["hrms_comp"]]
    for p in all_p:
        is_h = "Hermès" in p["name"]
        sz = max(90, p["mkt_cap"] * 2.8)
        ax.scatter(p["cagr"], p["ebit_m"], s=sz, color=ORANGE if is_h else BLUE, alpha=0.85 if is_h else 0.72,
                   edgecolors=NAVY, linewidth=1.8 if is_h else 1.0, zorder=5 if is_h else 3)
        dx, dy = (0.2, 1.4)
        if p["name"] == "Moncler": dy = 1.6
        if p["name"] == "Prada": dy = -2.2
        if p["name"] == "LVMH": dy = 1.6
        if is_h: dx, dy = (-0.8, -3.5)
        ax.annotate(f"{p['name']}\n({p['ebit_m']:.1f}% EBIT)", xy=(p["cagr"], p["ebit_m"]),
                    xytext=(p["cagr"] + dx, p["ebit_m"] + dy), fontsize=8.3,
                    fontweight="bold" if is_h else "normal", color=ORANGE if is_h else NAVY)
    ax.axhline(21.8, color=GRAY, linestyle="--", linewidth=1.0, label="Peer Median EBIT Margin (21.8%)")
    ax.axvline(7.1, color=GRAY, linestyle=":", linewidth=1.0, label="Peer Median 3Y CAGR (7.1%)")
    ax.set_xlabel("3-Year Forward Revenue CAGR (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("Operating Margin (EBIT %)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xlim(1.5, 12.2)
    ax.set_ylim(8, 47)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower right", fontsize=8.3)
    style_axes(ax, "Global Luxury Competitive Matrix: Operating Margin vs. Growth (Bubble = Market Cap)",
               "Hermès Stands Alone in the Upper-Right Quadrant with Nearly 2x Peer Median EBIT Margins",
               "Source: StockAnalysis / S&P Global MI (Nov 24–27, 2026); Hermès FY26E–29E Base Case.")
    save_chart(fig, "chart_14_peer_margin_growth_matrix.png")
    reg("chart_14_peer_margin_growth_matrix.png", "Luxury Peer Quality Matrix: EBIT Margin vs. 3Y Forward Growth", "Competitive Landscape")

    # ── Chart 15: Valuation vs. Profitability (EV/EBITDA vs EBITDA Margin) ──
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    xs_m = [p["ebitda_m"] for p in d["peers"]]
    ys_v = [p["ev_ebitda"] for p in d["peers"]]
    for p in d["peers"]:
        ax.scatter(p["ebitda_m"], p["ev_ebitda"], s=110, color=BLUE, edgecolors=NAVY, alpha=0.85, zorder=4)
        dy = 0.9 if p["name"] != "Moncler" else -1.8
        ax.annotate(p["name"], (p["ebitda_m"], p["ev_ebitda"]), xytext=(p["ebitda_m"] + 0.5, p["ev_ebitda"] + dy), fontsize=8.5, color=NAVY)
    h = d["hrms_comp"]
    ax.scatter(h["ebitda_m"], h["ev_ebitda"], s=190, color=ORANGE, marker="*", edgecolors=NAVY, linewidth=1.2, zorder=6, label="Hermès (Current 16.5x)")
    ax.annotate("Hermès (Current: 16.5x EV/EBITDA,\n44.6% Adj. EBITDA Margin)", (h["ebitda_m"], h["ev_ebitda"]),
                xytext=(h["ebitda_m"] - 11.5, h["ev_ebitda"] + 3.5), arrowprops=dict(arrowstyle="->", color=ORANGE),
                fontsize=8.5, fontweight="bold", color=ORANGE)
    ax.axhline(d["peer_75_ev_eb"], color=GREEN, linestyle="--", linewidth=1.2, label=f"75th Pct Peer EV/EBITDA ({d['peer_75_ev_eb']:.1f}x)")
    ax.axhline(d["peer_med_ev_eb"], color=GRAY, linestyle=":", linewidth=1.2, label=f"Peer Median EV/EBITDA ({d['peer_med_ev_eb']:.1f}x)")
    ax.set_xlabel("EBITDA Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xlim(14, 49)
    ax.set_ylim(7, 33)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.legend(loc="upper left", fontsize=8.3)
    style_axes(ax, "Luxury Peer Valuation vs. Profitability: EV / EBITDA vs. EBITDA Margin",
               "Hermès Trades Below Peer 75th Percentile (20.2x) Despite +1,100 bps Higher Margins Than Ferrari",
               "Source: StockAnalysis (Nov 24–27, 2026); Hermès FY26E Adjusted EBITDA (ex-IFRS 16 ROU).")
    save_chart(fig, "chart_15_peer_ev_ebitda_vs_margin.png")
    reg("chart_15_peer_ev_ebitda_vs_margin.png", "EV/EBITDA Multiple vs. EBITDA Margin Peer Scatter", "Valuation / Comps")

    # ── Chart 16: Peer Multiples Comparison (EV/EBITDA & Forward P/E Side-by-Side) ──
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    names_c = [p["name"] for p in d["peers"]] + ["Hermès"]
    ev_eb_c = [p["ev_ebitda"] for p in d["peers"]] + [h["ev_ebitda"]]
    pe_c = [p["fwd_pe"] for p in d["peers"]] + [h["fwd_pe"]]
    # Sort each panel descending
    ord1 = np.argsort(ev_eb_c)[::-1]
    n1 = [names_c[i] for i in ord1]; v1 = [ev_eb_c[i] for i in ord1]
    c1 = [ORANGE if n == "Hermès" else NAVY for n in n1]
    y1 = np.arange(len(n1))
    ax1.barh(y1, v1, color=c1, height=0.6)
    ax1.axvline(d["peer_med_ev_eb"], color=GRAY, linestyle="--", linewidth=1.2, label=f"Med: {d['peer_med_ev_eb']:.1f}x")
    ax1.axvline(d["peer_75_ev_eb"], color=GREEN, linestyle=":", linewidth=1.2, label=f"75th: {d['peer_75_ev_eb']:.1f}x")
    for yi, v in zip(y1, v1):
        ax1.text(v + 0.4, yi, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax1.set_yticks(y1); ax1.set_yticklabels(n1, fontsize=8.5); ax1.invert_yaxis()
    ax1.set_xlim(0, 34); ax1.set_title("EV / EBITDA (x)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", fontsize=8)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ord2 = np.argsort(pe_c)[::-1]
    n2 = [names_c[i] for i in ord2]; v2 = [pe_c[i] for i in ord2]
    c2 = [ORANGE if n == "Hermès" else BLUE for n in n2]
    y2 = np.arange(len(n2))
    ax2.barh(y2, v2, color=c2, height=0.6)
    ax2.axvline(d["peer_med_pe"], color=GRAY, linestyle="--", linewidth=1.2, label=f"Med: {d['peer_med_pe']:.1f}x")
    ax2.axvline(d["peer_75_pe"], color=GREEN, linestyle=":", linewidth=1.2, label=f"75th: {d['peer_75_pe']:.1f}x")
    for yi, v in zip(y2, v2):
        ax2.text(v + 0.5, yi, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax2.set_yticks(y2); ax2.set_yticklabels(n2, fontsize=8.5); ax2.invert_yaxis()
    ax2.set_xlim(0, 42); ax2.set_title("Forward P/E (x)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Luxury Peer Trading Multiples: Hermès Trades at a Steep Discount to Scarcity Peers", fontsize=12, fontweight="bold", color=NAVY, y=1.02)
    fig.text(0.01, -0.04, "Source: StockAnalysis / S&P Global MI (Nov 24–27, 2026); Hermès at €1,283.50 (FY26E Adj. EBITDA / FY27E EPS).", fontsize=8, color="#666666", style="italic")
    fig.tight_layout()
    save_chart(fig, "chart_16_peer_multiples_comparison.png")
    reg("chart_16_peer_multiples_comparison.png", "EV/EBITDA & Forward P/E Peer Bar Comparison", "Valuation / Comps")

    # ── Chart 28: DCF Sensitivity Heatmap (Perpetuity WACC × g — FLOAT SAFE fmt='.0f') ──
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.0, 4.6))
    mat_a = np.array(d["sens_perp"], dtype=float)
    mat_b = np.array(d["sens_exit"], dtype=float)
    w_lbls = [f"{w:.2f}%" for w in d["sens_waccs"]]
    g_lbls = [f"{g:.2f}%" for g in d["sens_gs"]]
    m_lbls = [f"{m:.1f}x" for m in d["sens_mults"]]

    sns.heatmap(mat_a, annot=True, fmt=".0f", cmap="RdYlGn", center=d["current_price"],
                xticklabels=g_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
                cbar_kws={"label": "Implied Share Price (€)"}, ax=ax1, annot_kws={"size": 9, "weight": "bold"})
    ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylabel("WACC (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_title("Perpetuity DCF: WACC × Terminal g (€)", fontsize=10.5, fontweight="bold", color=NAVY)
    # Highlight center cell (2,2)
    ax1.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.5))

    sns.heatmap(mat_b, annot=True, fmt=".0f", cmap="RdYlGn", center=d["current_price"],
                xticklabels=m_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
                cbar_kws={"label": "Implied Share Price (€)"}, ax=ax2, annot_kws={"size": 9, "weight": "bold"})
    ax2.set_xlabel("Terminal Exit EV / Adj. EBITDA", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("WACC (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_title("Exit Multiple DCF: WACC × Exit Mult (€)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.5))

    fig.suptitle("DCF Implied Share Price Sensitivity Heatmaps (Centered on Current Price €1,283.50)", fontsize=12, fontweight="bold", color=NAVY, y=1.03)
    fig.text(0.01, -0.04, "Source: Hermès DCF Model live SUMPRODUCT sensitivity grids (Base Case center boxed: €1,106 Perpetuity | €1,647 Exit Multiple).", fontsize=8, color="#666666", style="italic")
    fig.tight_layout()
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png")
    reg("chart_28_dcf_sensitivity_heatmap.png", "Dual 5×5 DCF Sensitivity Heatmaps (Perpetuity & Exit Multiple)", "Valuation / DCF")

    # ── Chart 29: DCF Value Bridge Waterfall (Blended 50/50 DCF EV -> Equity Value) ──
    pv_f = d["pv_ufcf"] / 1000.0
    pv_tv = 0.5 * (d["pv_tv_perp"] + d["pv_tv_exit"]) / 1000.0
    ev_b = pv_f + pv_tv
    net_c = d["net_bridge"] / 1000.0
    eq_b = ev_b + net_c
    labels_wf = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (50/50)", "Implied\nEnterprise Value", "Net Cash &\nAssociates", "Implied\nEquity Value"]
    vals_wf = [pv_f, pv_tv, ev_b, net_c, eq_b]
    bottoms = [0, pv_f, 0, ev_b, 0]
    cols_wf = [BLUE, LIGHT_BLUE, NAVY, GREEN, ORANGE]

    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    xw = np.arange(len(labels_wf))
    bars = ax.bar(xw, vals_wf, bottom=bottoms, width=0.52, color=cols_wf, edgecolor=NAVY, linewidth=0.8)
    for idx_b, (b, v, bot) in enumerate(zip(bars, vals_wf, bottoms)):
        top_y = bot + v
        lbl_str = f"€{v:.1f}B" if idx_b in (0, 2, 4) else f"+€{v:.1f}B"
        ax.text(b.get_x() + b.get_width()/2, top_y + 2.5, lbl_str, ha="center", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.text(4, eq_b - 14, f"€{eq_b*1000/d['dil_shares']:,.2f}/sh", ha="center", fontsize=9.5, fontweight="bold", color="white",
            bbox=dict(facecolor=NAVY, alpha=0.85, edgecolor="none", boxstyle="round,pad=0.3"))
    ax.set_xticks(xw); ax.set_xticklabels(labels_wf, fontsize=9, fontweight="bold")
    ax.set_ylabel("€ Billions", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 170)
    style_axes(ax, "Blended DCF Enterprise-to-Equity Valuation Waterfall (Base Case)",
               "Net Cash & Equity Associates Contribute €13.2B (€125/share, ~9% of Equity Value)",
               "Source: Hermès DCF Tab (Base Case 50/50 Blended DCF: €1,376.32/sh across 104.97M diluted shares).")
    save_chart(fig, "chart_29_dcf_value_bridge.png")
    reg("chart_29_dcf_value_bridge.png", "Blended DCF Enterprise-to-Equity Value Waterfall (€B)", "Valuation / DCF")

    # ── Chart 30: Effective Tax Rate Impact (French Corporate Surtax Distortion) ──
    fig, ax = plt.subplots(figsize=(9.0, 4.4))
    etrs = [29.5, 28.2, 27.8, 28.7, 33.4, 34.5, 28.5, 28.5, 28.5, 28.5]
    c_etr = [NAVY]*4 + [RED]*2 + [BLUE]*4
    bars = ax.bar(x, etrs, width=0.58, color=c_etr)
    for b, v in zip(bars, etrs):
        ax.text(b.get_x() + b.get_width()/2, v + 0.6, f"{v:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=RED if v > 31 else NAVY)
    ax.axhline(28.5, color=GREEN, linestyle="--", linewidth=1.3, label="Normalized Post-Surtax ETR (28.5%)")
    ax.annotate("French Exceptional Corporate Surtax\n(~€336M FY25; ~€265M H1'26)", xy=(4.5, 34.0), xytext=(5.5, 37.5),
                arrowprops=dict(arrowstyle="->", color=RED), fontsize=8.5, fontweight="bold", color=RED)
    ax.set_xticks(x); ax.set_xticklabels(d["short_yrs"], fontsize=9)
    ax.set_ylim(20, 41)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Effective Tax Rate (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.legend(loc="lower left", fontsize=8.5)
    style_axes(ax, "Effective Tax Rate Evolution: French Surtax Headwind & FY2027E Normalization",
               "Surtax Sunset in FY2027E Adds ~+8% Mechanical EPS Tailwind (Key Fiscal Policy Risk)",
               "Source: Hermès FY21–FY25 IFRS filings, H1 2026 Report (35.4% H1 ETR), Analyst Base Case [ASSUMPTION].")
    save_chart(fig, "chart_30_tax_surtax_normalization.png")
    reg("chart_30_tax_surtax_normalization.png", "Effective Tax Rate & French Surtax Normalization Trajectory", "Financial Analysis / Risks")

    # ── Chart 31: Historical vs Forward P/E De-Rating Context ──
    pe_yrs = ["2021", "2022", "2023", "2024", "2025 Peak", "Current\n(FY26E)", "Current\n(FY27E)", "Target\n(FY27E)"]
    pe_vals = [55.0, 46.5, 48.2, 52.8, 63.5, 29.2, 24.5, 27.5]
    c_pe = [NAVY]*5 + [ORANGE, ORANGE, GREEN]
    fig, ax = plt.subplots(figsize=(9.0, 4.4))
    xpe = np.arange(len(pe_yrs))
    bars = ax.bar(xpe, pe_vals, width=0.56, color=c_pe)
    for b, v in zip(bars, pe_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 1.2, f"{v:.1f}x", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.axhline(50.6, color=SLATE, linestyle="--", linewidth=1.2, label="5Y Historical Average P/E (~51x)")
    ax.set_xticks(xpe); ax.set_xticklabels(pe_yrs, fontsize=8.5)
    ax.set_ylim(0, 72)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_ylabel("Price / Earnings Multiple (x)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.legend(loc="upper right", fontsize=8.5)
    style_axes(ax, "Hermès Valuation Multiple Reset: Historical P/E vs. 2026 Trough",
               "Stock De-Rated >50% from 5Y Mean (~51x) to 24.5x FY27E P/E; Target Assumes Conservative 27.5x",
               "Source: Digrin/Euronext historical prices & Hermès audited EPS; Forward EPS from Analyst Model.")
    save_chart(fig, "chart_31_pe_valuation_reset.png")
    reg("chart_31_pe_valuation_reset.png", "Historical P/E Multiple Reset vs. FY27E Current & Target P/E", "Valuation")

    # ── Chart 32: Valuation Football Field ──
    fig, ax = plt.subplots(figsize=(9.6, 4.8))
    ff_labels = [row[0] for row in d["ff"]]
    ff_lo = [row[1] for row in d["ff"]]
    ff_mid = [row[2] for row in d["ff"]]
    ff_hi = [row[3] for row in d["ff"]]
    y_ff = np.arange(len(ff_labels))
    bar_cols = [GRAY, SLATE, BLUE, NAVY, TEAL, GOLD]
    for i in range(len(ff_labels)):
        ax.barh(y_ff[i], ff_hi[i] - ff_lo[i], left=ff_lo[i], height=0.52, color=bar_cols[i], alpha=0.82, edgecolor=NAVY, linewidth=0.8)
        ax.plot(ff_mid[i], y_ff[i], marker="D", color="white", markeredgecolor=NAVY, markersize=6, zorder=5)
        ax.text(ff_lo[i] - 25, y_ff[i], f"€{ff_lo[i]:,.0f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(ff_hi[i] + 25, y_ff[i], f"€{ff_hi[i]:,.0f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color=NAVY)

    ax.axvline(d["current_price"], color=RED, linestyle="-", linewidth=2.0, label=f"Current Price: €{d['current_price']:,.2f}")
    ax.axvline(d["target_price"], color=ORANGE, linestyle="--", linewidth=2.2, label=f"12M Blended Target: €{d['target_price']:,.2f} (+12.6%)")
    ax.set_yticks(y_ff); ax.set_yticklabels(ff_labels, fontsize=8.6, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(780, 2550)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    ax.set_xlabel("Implied Share Price (€)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.legend(loc="lower right", fontsize=8.8, frameon=True)
    style_axes(ax, "Hermès International (HRMS.PA) — Valuation Football Field",
               "Cross-Method Triangulation Supports €1,444.94 12-Month Target Price (Hold Rating)",
               "Source: Hermès Valuation Summary Tab (Nov 28, 2026); diamonds denote base/midpoint estimates.")
    save_chart(fig, "chart_32_valuation_football_field.png")
    reg("chart_32_valuation_football_field.png", "Valuation Football Field Across 6 Methodologies & Benchmarks", "Valuation Summary")

    # ── Chart 33: Scenario Implied Share Prices & Risk/Reward Skew ──
    fig, ax = plt.subplots(figsize=(8.8, 4.4))
    sc_lbls = ["Bear Case\n(25% Prob.)", "Current Price\n(Nov 27, 2026)", "Base Case Target\n(50% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(25% Prob.)"]
    sc_vals = [d["scen_prices"][0], d["current_price"], d["scen_prices"][1], 1441.57, d["scen_prices"][2]]
    sc_cols = [RED, SLATE, NAVY, BLUE, GREEN]
    xsc = np.arange(len(sc_lbls))
    bars = ax.bar(xsc, sc_vals, width=0.54, color=sc_cols)
    for b, v in zip(bars, sc_vals):
        ret = (v / d["current_price"] - 1) * 100
        ret_str = "Ref" if abs(ret) < 0.05 else f"({ret:+.1f}%)"
        ax.text(b.get_x() + b.get_width()/2, v + 35, f"€{v:,.0f}\n{ret_str}", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.axhline(d["current_price"], color=SLATE, linestyle="--", linewidth=1.1)
    ax.set_xticks(xsc); ax.set_xticklabels(sc_lbls, fontsize=8.8, fontweight="bold")
    ax.set_ylim(0, 2100)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    ax.set_ylabel("Implied Share Price (€)", fontsize=9.5, fontweight="bold", color=NAVY)
    style_axes(ax, "Asymmetric Risk / Reward Profile: 2.7:1 Bull-to-Bear Skew",
               "Upside to Bull (+38.6%) Strongly Outweighs Bear Downside (-14.5%); Buy Zone ≤ €1,250",
               "Source: Hermès Valuation Summary Tab (verified across Bear/Base/Bull Case toggle).")
    save_chart(fig, "chart_33_scenario_implied_prices.png")
    reg("chart_33_scenario_implied_prices.png", "Bear / Base / Bull & Probability-Weighted Target Price Skew", "Valuation Summary")

    # ── Write chart_index.txt ──
    idx_lines = [
        "HERMÈS INTERNATIONAL SCA (HRMS.PA) — CHART INDEX (TASK 4)",
        "Generated: 2026-11-28 | Resolution: 300 DPI PNG | Model Source: HRMS_Financial_Model_2026-11-28.xlsx",
        f"Total Charts Generated: {len(manifest)}",
        "=" * 95,
        "",
        "GENERATED CHARTS:",
    ]
    for fn, desc, sec in manifest:
        with Image.open(CHART_DIR / fn) as im:
            w, h = im.size
        idx_lines.append(f"  - {fn:46s} | {w}x{h}px | [{sec}] {desc}")
    idx_lines += [
        "",
        "OMITTED CATALOG CHARTS (NOT APPLICABLE TO HERMÈS):",
        "  - SaaS/ARR/NDR/LTV-CAC Unit Economics charts: N/A (physical artisanal ultra-luxury retail, not SaaS)",
        "  - Debt Maturity Wall / Leverage Ratio charts: N/A (virtually debt-free: €5M gross debt vs €12.9B net cash)",
        "  - Precedent M&A Premium charts: N/A (SCA structure + H51 50.2% lock-up through 2031 precludes hostile M&A)",
    ]
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(manifest)} charts and chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    generate_all()
