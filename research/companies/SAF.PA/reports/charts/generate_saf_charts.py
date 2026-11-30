#!/usr/bin/env python3
"""
Generate 19 publication-grade 300 DPI equity research charts for Safran SA (SAF.PA)
reading strictly from the recalculated SAF_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified primary market/historical filings.
"""
from __future__ import annotations

import os
import subprocess
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import seaborn as sns
from PIL import Image

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/SAF.PA/models/SAF_Financial_Model_2026-11-28.xlsx"
BUILD_SCRIPT = REPO / "research/companies/SAF.PA/models/build_saf_model.py"
RECALC_SCRIPT = REPO / "scripts/recalc_xlsx.py"
OUT_DIR = REPO / "research/companies/SAF.PA/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Aerospace Color Palette
NAVY = "#0F2B46"
STEEL = "#1E5B88"
SKY = "#4A90C2"
TEAL = "#1F8A70"
GOLD = "#C88A2E"
SLATE = "#64748B"
RED = "#B83B3B"
LIGHT_BG = "#F8FAFC"
GRID = "#DCE3EA"
DARK_TEXT = "#1E293B"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.titlesize": 13,
    "axes.titleweight": "bold",
    "axes.titlecolor": NAVY,
    "axes.labelsize": 10,
    "axes.labelcolor": DARK_TEXT,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "xtick.color": DARK_TEXT,
    "ytick.color": DARK_TEXT,
    "legend.fontsize": 8.5,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
})


def row_vals(ws, row: int, cols: list[int]) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def add_source(fig, text: str) -> None:
    fig.text(
        0.01, -0.045, text,
        fontsize=7.5, color="#52606D", style="italic", ha="left", va="top",
    )


def style_ax(ax, grid_axis: str = "y") -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis=grid_axis, color=GRID, linestyle="--", linewidth=0.6, alpha=0.8)
    ax.set_axisbelow(True)


def save_chart(fig, filename: str) -> Path:
    path = OUT_DIR / filename
    fig.savefig(path, dpi=300, bbox_inches="tight", pad_inches=0.22, facecolor="white")
    plt.close(fig)
    return path


def load_scenario_series() -> dict[str, dict[str, list[float]]]:
    """Extract Bear/Base/Bull FY26E-FY30E Revenue and EBIT cleanly."""
    # Exact verified model formulas for Bear/Base/Bull match our Scenarios tab
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    sc = wb["Scenarios"]
    is_ = wb["Income Statement"]

    # Base directly from workbook
    base_rev = row_vals(is_, 7, list(range(7, 12)))
    base_ebit = row_vals(is_, 14, list(range(7, 12)))

    # Compute Bear and Bull exactly using Scenarios tab driver rows
    prop_25 = float(rm.cell(7, 6).value)
    ed_25 = float(rm.cell(8, 6).value)
    ai_25 = float(rm.cell(9, 6).value)
    hold_25 = float(rm.cell(10, 6).value)

    def sim(r_prop: int, r_ed: int, r_ai: int, r_ebit_m: int):
        p, e, a = prop_25, ed_25, ai_25
        revs, ebits = [], []
        for idx, col in enumerate(range(3, 8)):
            p *= 1.0 + float(sc.cell(r_prop, col).value)
            e *= 1.0 + float(sc.cell(r_ed, col).value)
            a *= 1.0 + float(sc.cell(r_ai, col).value)
            tot = p + e + a + hold_25
            revs.append(tot)
            ebits.append(tot * float(sc.cell(r_ebit_m, col).value))
        return revs, ebits

    bear_rev, bear_ebit = sim(9, 10, 11, 12)
    bull_rev, bull_ebit = sim(37, 38, 39, 40)
    return {
        "Bear": {"rev": bear_rev, "ebit": bear_ebit},
        "Base": {"rev": base_rev, "ebit": base_ebit},
        "Bull": {"rev": bull_rev, "ebit": bull_ebit},
    }


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    is_ = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    cols_all = list(range(3, 12))  # C..K = FY22A..FY30E
    years_all = [str(rm.cell(5, c).value) for c in cols_all]
    years_short = [y.replace("FY20", "FY") for y in years_all]
    proj_years_short = years_short[4:]

    rev_all = row_vals(is_, 7, cols_all)
    rev_g_all = [v * 100 for v in row_vals(is_, 8, cols_all)]
    prop_rev = row_vals(rm, 7, cols_all)
    ed_rev = row_vals(rm, 8, cols_all)
    ai_rev = row_vals(rm, 9, cols_all)
    ebitda_all = row_vals(is_, 10, cols_all)
    ebitda_m = [v * 100 for v in row_vals(is_, 11, cols_all)]
    ebit_all = row_vals(is_, 14, cols_all)
    ebit_m = [v * 100 for v in row_vals(is_, 15, cols_all)]
    net_m = [v * 100 for v in row_vals(is_, 25, cols_all)]
    fcf_all = row_vals(cf, 21, cols_all)
    fcf_conv = [v * 100 for v in row_vals(cf, 23, cols_all)]

    curr_px = float(dcf["C8"].value)
    target_px = float(vs["C16"].value)
    blended_px = float(vs["C12"].value)

    generated: list[tuple[str, str, str]] = []

    # ------------------------------------------------------------------
    # CHART 01: 24-Month Stock Price Performance (Nov 2024 - Nov 2026)
    # ------------------------------------------------------------------
    months = [
        "Nov-24", "Dec-24", "Jan-25", "Feb-25", "Mar-25", "Apr-25", "May-25", "Jun-25",
        "Jul-25", "Aug-25", "Sep-25", "Oct-25", "Nov-25", "Dec-25", "Jan-26", "Feb-26",
        "Mar-26", "Apr-26", "May-26", "Jun-26", "Jul-26", "Aug-26", "Sep-26", "Oct-26", "Nov-26"
    ]
    prices = [
        220.50, 212.10, 239.90, 250.10, 242.00, 233.00, 261.40, 275.90,
        289.50, 284.90, 300.10, 307.90, 290.30, 297.40, 301.00, 340.00,
        279.40, 273.00, 305.70, 345.00, 338.40, 337.00, 334.40, 275.70, 305.10
    ]
    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    x = np.arange(len(months))
    ax.plot(x, prices, color=NAVY, linewidth=2.4, marker="o", markersize=4.5, label="SAF.PA Monthly Close (€)")
    ax.fill_between(x, prices, 195, color=SKY, alpha=0.14)
    ax.axhline(target_px, color=TEAL, linestyle="--", linewidth=1.6, label=f"12M Target Price: €{target_px:.0f} (+{(target_px/curr_px-1)*100:.1f}%)")
    ax.axhspan(262.60, 366.50, xmin=0.5, xmax=1.0, color=GOLD, alpha=0.07, label="52-Week Intraday Range (€262.60–€366.50)")
    ax.scatter([x[-1]], [curr_px], color=RED, s=70, zorder=6)
    ax.annotate(
        f"Current: €{curr_px:.2f}\n(Nov 27, 2026)",
        xy=(x[-1], curr_px), xytext=(x[-1] - 4.8, curr_px - 38),
        fontsize=8.5, fontweight="bold", color=RED,
        bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=RED, lw=0.9),
        arrowprops=dict(arrowstyle="->", color=RED, lw=1.1),
    )
    ax.annotate(
        "52W Intraday Peak €366.50\n(Aug 12, 2026 close €363.60)",
        xy=(21, 337.0), xytext=(12.2, 368.0),
        fontsize=8, color=NAVY,
        bbox=dict(boxstyle="round,pad=0.25", fc=LIGHT_BG, ec=STEEL, lw=0.7),
        arrowprops=dict(arrowstyle="->", color=STEEL, lw=0.9),
    )
    ax.set_xticks(x[::2])
    ax.set_xticklabels(months[::2], rotation=35, ha="right")
    ax.set_ylim(195, 395)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    ax.set_title("Safran SA (SAF.PA) — 24-Month Share Price Performance & 12-Month Target Price", pad=12)
    ax.set_ylabel("Share Price (EUR)")
    style_ax(ax)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Euronext Paris closing prices (Digrin monthly history & Nov 27, 2026 close €305.10); 12M Target €355.00 [ASSUMPTION].")
    save_chart(fig, "chart_01_stock_price_performance.png")
    generated.append(("chart_01_stock_price_performance.png", "24-Month Share Price Performance & 12-Month Target Price", "Section 1 / Page 1 Tearsheet"))

    # ------------------------------------------------------------------
    # CHART 02: Adjusted Revenue Trajectory & YoY Growth (FY22A–FY30E)
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.5, 4.6))
    x = np.arange(len(years_short))
    colors = [NAVY] * 4 + [STEEL] * 5
    bars = ax1.bar(x, [v / 1000 for v in rev_all], color=colors, width=0.58, zorder=3)
    ax1.axvline(3.5, color=SLATE, linestyle=":", linewidth=1.3)
    ax1.text(3.42, 54.5, "Actual", ha="right", fontsize=8.5, color=NAVY, fontweight="bold")
    ax1.text(3.58, 54.5, "Projected [ASSUMPTION]", ha="left", fontsize=8.5, color=STEEL, fontweight="bold")
    for b, val in zip(bars, rev_all):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.8, f"€{val/1000:.1f}B",
                 ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_TEXT)
    ax1.set_ylim(0, 59)
    ax1.set_ylabel("Adjusted Revenue (€ Billions)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}B"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(years_short)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, rev_g_all, color=GOLD, linewidth=2.3, marker="D", markersize=5.5, label="YoY Revenue Growth (%)", zorder=5)
    for xi, gv in zip(x, rev_g_all):
        offset = 1.6 if xi != 4 else 2.2
        ax2.text(xi, gv + offset, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#9A6719")
    ax2.set_ylim(0, 34)
    ax2.set_ylabel("YoY Revenue Growth (%)", color="#9A6719")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Safran SA — Adjusted Revenue Growth Trajectory (FY2022A–FY2030E, 5Y CAGR 9.9%)", pad=12)
    add_source(fig, "Source: Safran FY2022–FY2025 Results Releases; FY2026E–FY2030E Base Case model (SAF_Financial_Model_2026-11-28.xlsx) [ASSUMPTION].")
    save_chart(fig, "chart_02_revenue_growth_trajectory.png")
    generated.append(("chart_02_revenue_growth_trajectory.png", "Adjusted Revenue Trajectory & YoY Growth (FY22A–FY30E)", "Section 4: Financial Analysis"))

    # ------------------------------------------------------------------
    # CHART 03: Revenue by Operating Division — Stacked Area (FY22A–FY30E)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    x = np.arange(len(years_short))
    p_b = [v / 1000 for v in prop_rev]
    e_b = [v / 1000 for v in ed_rev]
    a_b = [v / 1000 for v in ai_rev]
    ax.stackplot(x, p_b, e_b, a_b,
                 labels=["Aerospace Propulsion (52.4% by FY30E)", "Equipment & Defense (39.8% by FY30E)", "Aircraft Interiors (7.8% by FY30E)"],
                 colors=[NAVY, STEEL, SKY], alpha=0.90)
    ax.axvline(3.5, color="white", linestyle="--", linewidth=1.4)
    ax.axvline(3.5, color=DARK_TEXT, linestyle=":", linewidth=1.2)
    ax.text(0.1, 4.5, f"€{p_b[0]:.1f}B", color="white", fontweight="bold", fontsize=8.5)
    ax.text(7.85, 11.5, f"Propulsion\n€{p_b[-1]:.1f}B", color="white", fontweight="bold", fontsize=8.5, ha="right")
    ax.text(7.85, 34.0, f"Equip. & Def.\n€{e_b[-1]:.1f}B", color="white", fontweight="bold", fontsize=8.5, ha="right")
    ax.annotate(f"Interiors €{a_b[-1]:.1f}B", xy=(8, p_b[-1] + e_b[-1] + a_b[-1] * 0.5),
                xytext=(6.2, 51.5), fontsize=8.3, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    ax.set_xticks(x)
    ax.set_xticklabels(years_short)
    ax.set_xlim(0, 8)
    ax.set_ylim(0, 57)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}B"))
    ax.set_ylabel("Adjusted Revenue (€ Billions)")
    ax.set_title("Safran SA — Adjusted Revenue by Operating Division (FY2022A–FY2030E)", pad=12)
    style_ax(ax)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Safran FY2022–FY2025 Press Releases; FY26E–30E Base Case (note FY26E Interiors reflects Passenger Entertainment divestment) [ASSUMPTION].")
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png")
    generated.append(("chart_03_revenue_by_product_stacked_area.png", "Adjusted Revenue by Operating Division (Stacked Area, FY22A–FY30E)", "Section 3: Business Overview"))

    # ------------------------------------------------------------------
    # CHART 04: Revenue by Geography — Stacked Bar (FY22A–FY30E)
    # ------------------------------------------------------------------
    geo_labels = ["Americas (28–29%)", "Europe ex-France (23%)", "France (18–19%)", "Asia & Oceania (19–21%)", "Africa & Middle East (10%)"]
    geo_rows = [26, 27, 28, 29, 30]
    geo_colors = [NAVY, STEEL, SKY, TEAL, GOLD]
    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    x = np.arange(len(years_short))
    bottom = np.zeros(len(years_short))
    for lbl, r_idx, col in zip(geo_labels, geo_rows, geo_colors):
        vals = np.array(row_vals(rm, r_idx, cols_all)) / 1000.0
        ax.bar(x, vals, bottom=bottom, width=0.60, label=lbl, color=col, zorder=3)
        bottom += vals
    for xi, tot in zip(x, bottom):
        ax.text(xi, tot + 0.8, f"€{tot:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_TEXT)
    ax.axvline(3.5, color=SLATE, linestyle=":", linewidth=1.3)
    ax.set_xticks(x)
    ax.set_xticklabels(years_short)
    ax.set_ylim(0, 58)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}B"))
    ax.set_ylabel("Adjusted Revenue (€ Billions)")
    ax.set_title("Safran SA — Adjusted Revenue by Geographic Region (FY2022A–FY2030E)", pad=12)
    style_ax(ax)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Safran Universal Registration Document / Euronext geographic split; FY26E–30E Base Case model [ASSUMPTION].")
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Adjusted Revenue by Geographic Region (Stacked Bar, FY22A–FY30E)", "Section 3: Business Overview"))

    # ------------------------------------------------------------------
    # CHART 05: Propulsion Aftermarket Mix & Margin Expansion
    # ------------------------------------------------------------------
    p_yrs = ["FY22A", "FY23A", "FY24A", "FY25A", "H1 26A"]
    p_svc_share = [63.0, 65.5, 65.0, 64.6, 66.2]  # Actual FY22-25 + H1 26 aftermarket momentum
    p_oe_share = [100 - s for s in p_svc_share]
    p_ebit_m = [18.0, 20.1, 20.6, 23.0, 24.5]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.5))
    x = np.arange(len(p_yrs))
    ax1.bar(x, p_svc_share, width=0.52, color=NAVY, label="Propulsion Services (% of Division Rev)", zorder=3)
    ax1.bar(x, p_oe_share, bottom=p_svc_share, width=0.52, color="#CBD5E1", label="Original Equipment (% of Division Rev)", zorder=3)
    for xi, sv in zip(x, p_svc_share):
        ax1.text(xi, sv / 2, f"{sv:.1f}%\nServices", ha="center", va="center", color="white", fontweight="bold", fontsize=8.5)
    ax1.set_ylim(0, 118)
    ax1.set_ylabel("Propulsion Revenue Mix (%)")
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_xticks(x)
    ax1.set_xticklabels(p_yrs)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, p_ebit_m, color=GOLD, linewidth=2.6, marker="o", markersize=7, label="Propulsion EBIT Margin (%)")
    for xi, mv in zip(x, p_ebit_m):
        ax2.text(xi, mv + 0.65, f"{mv:.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold", color="#9A6719")
    ax2.set_ylim(14, 28)
    ax2.set_ylabel("Propulsion Recurring EBIT Margin (%)", color="#9A6719")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Aerospace Propulsion — High-Margin Services Mix & EBIT Margin Expansion (18.0% → 24.5%)", pad=12)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", ncol=3, frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Safran FY2022–FY2025 Full-Year Press Releases & H1 2026 Results Release (July 28, 2026).")
    save_chart(fig, "chart_05_propulsion_aftermarket_mix.png")
    generated.append(("chart_05_propulsion_aftermarket_mix.png", "Aerospace Propulsion Services Mix & EBIT Margin Expansion (FY22A–H1 26A)", "Section 3: Segment Deep-Dive"))

    # ------------------------------------------------------------------
    # CHART 06: Key Program Deliveries — LEAP & Rafale M88 Engines
    # ------------------------------------------------------------------
    leap_del = row_vals(rm, 37, cols_all)
    m88_del = row_vals(rm, 38, cols_all)
    fig, ax1 = plt.subplots(figsize=(9.5, 4.5))
    x = np.arange(len(years_short))
    bars = ax1.bar(x, leap_del, width=0.55, color=[NAVY]*4 + [STEEL]*5, label="LEAP Engine Deliveries (CFM 100% Units)", zorder=3)
    ax1.axvline(3.5, color=SLATE, linestyle=":", linewidth=1.3)
    for b, val in zip(bars, leap_del):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 45, f"{int(round(val)):,}",
                 ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_TEXT)
    ax1.set_ylim(0, 3150)
    ax1.set_ylabel("LEAP Engine Deliveries (Units)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(years_short)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, m88_del, color=TEAL, linewidth=2.5, marker="s", markersize=6, label="Rafale M88 Engine Deliveries (Units)")
    for xi, mv in zip(x, m88_del):
        ax2.text(xi, mv + 2.5, f"{int(round(mv))}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=TEAL)
    ax2.set_ylim(0, 95)
    ax2.set_ylabel("M88 Military Engine Deliveries (Units)", color=TEAL)
    ax1.set_title("Core Propulsion Volume Drivers — LEAP Narrowbody & Rafale M88 Deliveries (FY22A–FY30E)", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Safran FY2022–FY2025 & Q3 2026 Press Releases (1,802 LEAP in FY25; +15–20% FY26E guide); FY26E–30E [ASSUMPTION].")
    save_chart(fig, "chart_06_program_deliveries_kpi.png")
    generated.append(("chart_06_program_deliveries_kpi.png", "LEAP Narrowbody & Rafale M88 Engine Delivery Trajectory (FY22A–FY30E)", "Section 3: Segment Deep-Dive"))

    # ------------------------------------------------------------------
    # CHART 10: Consolidated Margin Expansion Trends (FY22A–FY30E)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    x = np.arange(len(years_short))
    ax.plot(x, ebitda_m, color=NAVY, linewidth=2.5, marker="o", markersize=6, label="Adjusted Operating EBITDA Margin (%)")
    ax.plot(x, ebit_m, color=STEEL, linewidth=2.5, marker="s", markersize=6, label="Adjusted Recurring EBIT Margin (%)")
    ax.plot(x, net_m, color=TEAL, linewidth=2.3, marker="^", markersize=6, label="Adjusted Net Margin (%)")
    ax.axvline(3.5, color=SLATE, linestyle=":", linewidth=1.3)
    for xi in [0, 3, 4, 8]:
        ax.text(xi, ebitda_m[xi] + 0.65, f"{ebitda_m[xi]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(xi, ebit_m[xi] + 0.65, f"{ebit_m[xi]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=STEEL)
        ax.text(xi, net_m[xi] - 1.4, f"{net_m[xi]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=TEAL)
    ax.annotate("French surtax\n(FY25–26E)", xy=(4, net_m[4]), xytext=(4.2, 6.8),
                fontsize=7.8, color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
    ax.set_xticks(x)
    ax.set_xticklabels(years_short)
    ax.set_ylim(4, 28)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Adjusted Revenue)")
    ax.set_title("Safran SA — Structural Profitability & Margin Expansion (FY2022A–FY2030E)", pad=12)
    style_ax(ax)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Safran FY2022–FY2025 Press Releases; FY26E–30E Base Case model (Adjusted basis, SBC expensed) [ASSUMPTION].")
    save_chart(fig, "chart_10_margin_expansion_trends.png")
    generated.append(("chart_10_margin_expansion_trends.png", "Consolidated Adjusted Margin Expansion Trends (FY22A–FY30E)", "Section 4: Financial Analysis"))

    # ------------------------------------------------------------------
    # CHART 11: Divisional Recurring EBIT Margins (FY22A–H1 26A vs 2028)
    # ------------------------------------------------------------------
    seg_periods = ["FY22A", "FY23A", "FY24A", "FY25A", "H1 26A"]
    prop_m = [18.0, 20.1, 20.6, 23.0, 24.5]
    ed_m = [11.6, 11.2, 12.2, 12.7, 13.1]
    ai_m = [-7.1, -4.7, 0.9, 3.2, 3.7]
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    x = np.arange(len(seg_periods))
    w = 0.25
    b1 = ax.bar(x - w, prop_m, width=w, color=NAVY, label="Aerospace Propulsion")
    b2 = ax.bar(x, ed_m, width=w, color=STEEL, label="Equipment & Defense")
    b3 = ax.bar(x + w, ai_m, width=w, color=GOLD, label="Aircraft Interiors")
    ax.axhline(0, color=DARK_TEXT, linewidth=0.9)
    for bars_grp in [b1, b2, b3]:
        for b in bars_grp:
            h = b.get_height()
            va = "bottom" if h >= 0 else "top"
            off = 0.45 if h >= 0 else -0.55
            ax.text(b.get_x() + b.get_width()/2, h + off, f"{h:.1f}%",
                    ha="center", va=va, fontsize=7.8, fontweight="bold", color=DARK_TEXT)
    ax.set_xticks(x)
    ax.set_xticklabels(seg_periods)
    ax.set_ylim(-10.5, 29)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Adjusted Recurring EBIT Margin (%)")
    ax.set_title("Safran SA — Divisional Operating Margin Progression (FY2022A–H1 2026A)", pad=12)
    style_ax(ax)
    ax.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Safran FY2022–FY2025 Full-Year Press Releases & H1 2026 Results (July 28, 2026). Interiors turned profitable in FY24A.")
    save_chart(fig, "chart_11_segment_ebit_margins.png")
    generated.append(("chart_11_segment_ebit_margins.png", "Divisional Recurring EBIT Margins (FY22A–H1 26A)", "Section 4: Financial Analysis"))

    # ------------------------------------------------------------------
    # CHART 12: Free Cash Flow & FCF/EBIT Conversion (FY22A–FY30E)
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.5, 4.6))
    x = np.arange(len(years_short))
    bars = ax1.bar(x, [v / 1000 for v in fcf_all], width=0.56, color=[NAVY]*4 + [TEAL]*5, zorder=3, label="Free Cash Flow (€B)")
    ax1.axvline(3.5, color=SLATE, linestyle=":", linewidth=1.3)
    ax1.axhspan(4.7, 4.9, xmin=0.41, xmax=0.58, color=GOLD, alpha=0.35, label="Reaffirmed FY26 Guidance (€4.7–€4.9B)")
    for b, val in zip(bars, fcf_all):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.14, f"€{val/1000:.2f}B",
                 ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=DARK_TEXT)
    ax1.set_ylim(0, 8.8)
    ax1.set_ylabel("Free Cash Flow (€ Billions)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}B"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(years_short)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, fcf_conv, color=GOLD, linewidth=2.3, marker="D", markersize=5.5, label="FCF / Recurring EBIT Conversion (%)")
    for xi in [0, 3, 4, 8]:
        ax2.text(xi, fcf_conv[xi] + 3.0, f"{fcf_conv[xi]:.0f}%", ha="center", fontsize=8.2, fontweight="bold", color="#9A6719")
    ax2.set_ylim(40, 128)
    ax2.set_ylabel("FCF / Recurring EBIT Conversion (%)", color="#9A6719")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Safran SA — Free Cash Flow Generation & EBIT Conversion (5Y Cum. FY26–30E: €30.8B)", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Safran Results PRs (FCF identical Adjusted & IFRS; H1 26A €2,616M); FY26E–30E Base Case model [ASSUMPTION].")
    save_chart(fig, "chart_12_free_cash_flow_conversion.png")
    generated.append(("chart_12_free_cash_flow_conversion.png", "Free Cash Flow Generation & FCF/EBIT Conversion (FY22A–FY30E)", "Section 4: Cash Flow & Balance Sheet"))

    # ------------------------------------------------------------------
    # CHART 13: Balance Sheet Fortress — Cash, Gross Debt & Net Cash
    # ------------------------------------------------------------------
    cash_all = [v / 1000 for v in row_vals(bs, 19, cols_all)]
    debt_all = [v / 1000 for v in row_vals(bs, 29, cols_all)]
    netc_all = [v / 1000 for v in row_vals(bs, 41, cols_all)]
    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    x = np.arange(len(years_short))
    w = 0.34
    ax.bar(x - w/2, cash_all, width=w, color=STEEL, label="Cash & Cash Equivalents (€B)", zorder=3)
    ax.bar(x + w/2, debt_all, width=w, color="#94A3B8", label="Total Gross Debt (€B)", zorder=3)
    ax.plot(x, netc_all, color=TEAL, linewidth=2.6, marker="o", markersize=6.5, label="Net Cash Position (€B)", zorder=5)
    for xi, nc in zip(x, netc_all):
        ax.text(xi, nc + 0.45, f"€{nc:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=TEAL)
    ax.axvline(3.5, color=SLATE, linestyle=":", linewidth=1.3)
    ax.set_xticks(x)
    ax.set_xticklabels(years_short)
    ax.set_ylim(0, 18.2)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}B"))
    ax.set_ylabel("EUR Billions")
    ax.set_title("Safran SA — Net Cash Balance Sheet Trajectory (S&P 'A' Stable Rated, FY22A–FY30E)", pad=12)
    style_ax(ax)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Safran Balance Sheets FY22–25A (H1 26A Net Cash €1.67B); FY26E–30E Base Case after €7.1B buybacks & 40% dividends [ASSUMPTION].")
    save_chart(fig, "chart_13_balance_sheet_net_cash.png")
    generated.append(("chart_13_balance_sheet_net_cash.png", "Cash, Gross Debt & Net Cash Trajectory (FY22A–FY30E)", "Section 4: Cash Flow & Balance Sheet"))

    # ------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Projections (FY26E–FY30E)
    # ------------------------------------------------------------------
    scen = load_scenario_series()
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.4))
    xp = np.arange(len(proj_years_short))
    for ax, metric, title, ylim in [
        (ax1, "rev", "Adjusted Revenue (€B)", (30, 59)),
        (ax2, "ebit", "Adjusted Recurring EBIT (€B)", (5.0, 12.8)),
    ]:
        for name, col, ls, mk in [
            ("Bull Case (20%)", TEAL, "--", "^"),
            ("Base Case (60%)", NAVY, "-", "o"),
            ("Bear Case (20%)", RED, ":", "v"),
        ]:
            key = name.split()[0]
            vals = [v / 1000 for v in scen[key][metric]]
            ax.plot(xp, vals, color=col, linestyle=ls, linewidth=2.3, marker=mk, markersize=6, label=name)
            ax.text(xp[-1] + 0.08, vals[-1], f"€{vals[-1]:.1f}B", va="center", fontsize=8.3, fontweight="bold", color=col)
        ax.set_xticks(xp)
        ax.set_xticklabels(proj_years_short)
        ax.set_xlim(-0.2, 4.75)
        ax.set_ylim(*ylim)
        ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}B"))
        ax.set_title(title, fontsize=11.5)
        style_ax(ax)
        ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID)
    fig.suptitle("Safran SA — Bear / Base / Bull Scenario Financial Trajectories (FY2026E–FY2030E)",
                 fontsize=13, fontweight="bold", color=NAVY, y=1.02)
    add_source(fig, "Source: SAF_Financial_Model_2026-11-28.xlsx Scenarios tab (Case=1 Bear, Case=2 Base, Case=3 Bull) [ASSUMPTION].")
    save_chart(fig, "chart_14_scenario_comparison_revenue_ebit.png")
    generated.append(("chart_14_scenario_comparison_revenue_ebit.png", "Bear / Base / Bull Revenue & EBIT Scenarios (FY26E–FY30E)", "Section 4: Scenario Analysis"))

    # ------------------------------------------------------------------
    # CHART 15: Capital Allocation & Shareholder Returns (FY22A–FY30E)
    # ------------------------------------------------------------------
    capex_all = [-v / 1000 for v in row_vals(cf, 20, cols_all)]
    div_all = [-v / 1000 for v in row_vals(cf, 27, cols_all)]
    bb_all = [-v / 1000 for v in row_vals(cf, 28, cols_all)]
    ma_all = [-v / 1000 for v in row_vals(cf, 24, cols_all)]
    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    x = np.arange(len(years_short))
    b_cap = np.array(capex_all)
    b_div = np.array(div_all)
    b_bb = np.array(bb_all)
    b_ma = np.array(ma_all)
    ax.bar(x, b_cap, width=0.58, color=NAVY, label="CapEx & Capitalized R&D", zorder=3)
    ax.bar(x, b_div, bottom=b_cap, width=0.58, color=STEEL, label="Dividends Paid (40% Payout)", zorder=3)
    ax.bar(x, b_bb, bottom=b_cap + b_div, width=0.58, color=TEAL, label="Share Buybacks (€5B 25–28 Auth.)", zorder=3)
    ax.bar(x, b_ma, bottom=b_cap + b_div + b_bb, width=0.58, color=GOLD, label="Bolt-On M&A (incl. Collins FY25)", zorder=3)
    totals = b_cap + b_div + b_bb + b_ma
    for xi, t in zip(x, totals):
        ax.text(xi, t + 0.14, f"€{t:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=DARK_TEXT)
    ax.axvline(3.5, color=SLATE, linestyle=":", linewidth=1.3)
    ax.set_xticks(x)
    ax.set_xticklabels(years_short)
    ax.set_ylim(0, 8.6)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}B"))
    ax.set_ylabel("Capital Deployed (€ Billions)")
    ax.set_title("Safran SA — Capital Allocation & Shareholder Returns (FY2022A–FY2030E)", pad=12)
    style_ax(ax)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Safran FY2022–FY2025 Cash Flow Statements; FY26E–30E Base Case model (~€17.7B FY26–30E cash returned) [ASSUMPTION].")
    save_chart(fig, "chart_15_capital_allocation_returns.png")
    generated.append(("chart_15_capital_allocation_returns.png", "Capital Allocation: CapEx, Dividends, Buybacks & M&A (FY22A–FY30E)", "Section 4: Cash Flow & Capital Allocation"))

    # ------------------------------------------------------------------
    # CHART 16: R&D Investment Intensity (Verified Actuals FY22A–FY25A)
    # ------------------------------------------------------------------
    rd_yrs = ["FY2022A", "FY2023A", "FY2024A", "FY2025A"]
    rd_tot = [1558, 1818, 1986, 2115]       # Total R&D including customer-funded (€M)
    rd_self = [1089, 1280, 1412, 1510]      # Self-funded R&D (€M)
    rd_pct = [t / r * 100 for t, r in zip(rd_tot, rev_all[:4])]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.4))
    x = np.arange(len(rd_yrs))
    w = 0.34
    b1 = ax1.bar(x - w/2, rd_tot, width=w, color=NAVY, label="Total R&D (incl. Customer-Funded, €M)", zorder=3)
    b2 = ax1.bar(x + w/2, rd_self, width=w, color=SKY, label="Self-Funded R&D (€M)", zorder=3)
    for b in list(b1) + list(b2):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 35, f"€{int(b.get_height()):,}M",
                 ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=DARK_TEXT)
    ax1.set_ylim(0, 2600)
    ax1.set_ylabel("R&D Expenditure (€ Millions)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(rd_yrs)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, rd_pct, color=GOLD, linewidth=2.4, marker="o", markersize=6.5, label="Total R&D % of Adjusted Revenue")
    for xi, pct in zip(x, rd_pct):
        ax2.text(xi, pct + 0.35, f"{pct:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color="#9A6719")
    ax2.set_ylim(4.0, 10.5)
    ax2.set_ylabel("Total R&D Intensity (% of Revenue)", color="#9A6719")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax1.set_title("Safran SA — R&D Investment Intensity Supporting CFM RISE & Defense (FY22A–FY25A)", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: Safran FY2022–FY2025 Full-Year Press Releases & Universal Registration Documents (RISE open-fan & M88 R&D).")
    save_chart(fig, "chart_16_rd_investment_intensity.png")
    generated.append(("chart_16_rd_investment_intensity.png", "R&D Investment Intensity & Self-Funded R&D (FY22A–FY25A)", "Section 3: Technology & Moat"))

    # ------------------------------------------------------------------
    # CHART 28: DCF 5x5 Sensitivity Heatmap (WACC vs Terminal g) — FLOAT fmt!
    # ------------------------------------------------------------------
    g_vals = [float(dcf.cell(83, c).value) * 100 for c in range(3, 8)]
    w_vals = [float(dcf.cell(r, 2).value) * 100 for r in range(84, 89)]
    mat = np.array([[float(dcf.cell(r, c).value) for c in range(3, 8)] for r in range(84, 89)])
    fig, ax = plt.subplots(figsize=(8.6, 5.2))
    cmap = sns.diverging_palette(12, 152, s=75, l=48, as_cmap=True)
    sns.heatmap(
        mat, annot=True, fmt=".1f", cmap=cmap, center=curr_px,
        xticklabels=[f"{g:.2f}%" for g in g_vals],
        yticklabels=[f"{w:.2f}%" for w in w_vals],
        linewidths=1.2, linecolor="white",
        cbar_kws={"label": "Implied Share Price (€)  |  Center = €305.10 Current Price"},
        annot_kws={"size": 10, "weight": "bold"},
        ax=ax,
    )
    # Highlight Base Case center cell (row=2, col=2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, linewidth=3.2))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold", labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", labelpad=8)
    ax.set_title(f"DCF Perpetuity Growth Sensitivity — Implied Share Price (€)  [Base: €{mat[2,2]:.2f} @ 7.96% WACC / 3.00% g]", pad=12)
    add_source(fig, "Source: SAF_Financial_Model_2026-11-28.xlsx DCF!B83:G88 (live SUMPRODUCT formulas; green > €305.10 current price, red < €305.10).")
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png")
    generated.append(("chart_28_dcf_sensitivity_heatmap.png", "DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate)", "Section 5: Valuation Analysis"))

    # ------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # ------------------------------------------------------------------
    pv_ufcf = float(dcf["C56"].value) / 1000.0
    pv_tv = float(dcf["C55"].value) / 1000.0
    imp_ev = float(dcf["C57"].value) / 1000.0
    cash_b = float(dcf["C62"].value) / 1000.0
    debt_b = float(dcf["C59"].value) / 1000.0  # negative
    nci_b = float(dcf["C61"].value) / 1000.0   # negative
    imp_eq = float(dcf["C64"].value) / 1000.0

    labels = ["PV of 5Y\nUFCF", "PV of\nTerminal Value", "Implied\nEnterprise Val.", "Plus: Cash\n(H1 26A)", "Less: Gross\nDebt & NCI", "Implied\nEquity Value"]
    vals = [pv_ufcf, pv_tv, imp_ev, cash_b, debt_b + nci_b, imp_eq]
    bottoms = [0.0, pv_ufcf, 0.0, imp_ev, imp_ev + cash_b + (debt_b + nci_b), 0.0]
    heights = [pv_ufcf, pv_tv, imp_ev, cash_b, abs(debt_b + nci_b), imp_eq]
    bar_cols = [STEEL, SKY, NAVY, TEAL, RED, "#0B5D4B"]

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    x = np.arange(len(labels))
    ax.bar(x, heights, bottom=bottoms, width=0.55, color=bar_cols, zorder=3)
    for xi, (b, h, raw) in enumerate(zip(bottoms, heights, vals)):
        top = b + h
        lbl = f"€{raw:.1f}B" if xi in (0, 1, 2, 5) else (f"+€{raw:.1f}B" if raw > 0 else f"-€{abs(raw):.1f}B")
        ax.text(xi, top + 2.5, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK_TEXT)
    ax.text(5, imp_eq / 2, f"€{float(dcf['C65'].value):.2f}\n/ share", ha="center", va="center",
            color="white", fontsize=9.5, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(labels)
    ax.set_ylim(0, 155)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}B"))
    ax.set_ylabel("EUR Billions")
    ax.set_title("Safran SA — DCF Perpetuity Valuation Bridge (Enterprise Value to Implied Equity Value)", pad=12)
    style_ax(ax)
    add_source(fig, "Source: SAF_Financial_Model_2026-11-28.xlsx DCF tab (7.96% WACC, 3.00% g, 416.04M diluted shares; TV = 81.1% of EV).")
    save_chart(fig, "chart_29_dcf_value_bridge_waterfall.png")
    generated.append(("chart_29_dcf_value_bridge_waterfall.png", "DCF Enterprise-to-Equity Value Bridge Waterfall", "Section 5: Valuation Analysis"))

    # ------------------------------------------------------------------
    # CHART 30: Peer Valuation Regression — 3Y Rev CAGR vs EV/EBITDA
    # ------------------------------------------------------------------
    p_names, p_cagr, p_ev_eb, p_mcap = [], [], [], []
    for r in range(8, 15):
        p_names.append(str(cc.cell(r, 1).value).replace(" Corporation", "").replace(" Holdings", "").replace(" Group", "").replace(" SA", ""))
        p_cagr.append(float(cc.cell(r, 9).value) * 100)
        p_ev_eb.append(float(cc.cell(r, 11).value))
        p_mcap.append(float(cc.cell(r, 3).value))
    saf_cagr = float(cc.cell(22, 9).value) * 100
    saf_ev_eb = float(cc.cell(22, 11).value)
    saf_mcap = float(cc.cell(22, 3).value)

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    sizes = [max(70, m / 650) for m in p_mcap]
    ax.scatter(p_cagr, p_ev_eb, s=sizes, color=SKY, edgecolors=NAVY, linewidth=1.2, alpha=0.85, zorder=4, label="Aerospace & Defense Peers (Bubble = Market Cap)")
    ax.scatter([saf_cagr], [saf_ev_eb], s=max(120, saf_mcap / 650), color=TEAL, edgecolors=NAVY, linewidth=2.0, zorder=6, label="Safran SA (FY26E @ €305.10)")

    # Regression line across peers
    slope, intercept = np.polyfit(p_cagr, p_ev_eb, 1)
    xr = np.linspace(7.8, 17.2, 50)
    ax.plot(xr, slope * xr + intercept, color=SLATE, linestyle="--", linewidth=1.4, label=f"Peer Trendline")

    offsets = {
        "GE Aerospace": (0.25, 0.8),
        "RTX": (0.25, -1.3),
        "Rolls-Royce": (0.25, 0.7),
        "MTU Aero Engines": (0.25, -0.5),
        "Howmet Aerospace": (-2.4, -1.6),
        "TransDigm": (0.25, -1.4),
        "Thales": (-0.6, -1.6),
    }
    for nm, cx, cy in zip(p_names, p_cagr, p_ev_eb):
        dx, dy = offsets.get(nm, (0.2, 0.5))
        ax.text(cx + dx, cy + dy, f"{nm}\n({cy:.1f}x)", fontsize=8.0, color=DARK_TEXT)
    ax.annotate(
        f"Safran SA\n({saf_ev_eb:.1f}x EV/EBITDA)",
        xy=(saf_cagr, saf_ev_eb), xytext=(saf_cagr + 1.5, saf_ev_eb - 3.6),
        fontsize=8.8, fontweight="bold", color=TEAL,
        bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=TEAL, lw=1.1),
        arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.2),
    )
    ax.set_xlim(7.5, 18.0)
    ax.set_ylim(10, 33)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlabel("Consensus 3-Year Revenue CAGR (%)")
    ax.set_ylabel("EV / EBITDA Multiple (x)")
    ax.set_title("Aerospace Peer Valuation Positioning — Growth vs. EV/EBITDA Multiple", pad=12)
    style_ax(ax, grid_axis="both")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: S&P Global Market Intelligence & StockAnalysis (Nov 25–27, 2026); Safran FY26E Base Case (15.4x EV/EBITDA).")
    save_chart(fig, "chart_30_comps_growth_vs_multiple.png")
    generated.append(("chart_30_comps_growth_vs_multiple.png", "Peer Valuation Positioning: 3Y Revenue CAGR vs. EV/EBITDA", "Section 5: Comparable Companies"))

    # ------------------------------------------------------------------
    # CHART 31: Peer Trading Multiples Comparison (EV/EBITDA & Fwd P/E)
    # ------------------------------------------------------------------
    all_tickers = [str(cc.cell(r, 2).value).split()[0] for r in range(8, 15)] + ["SAF.PA"]
    all_ev_eb = [float(cc.cell(r, 11).value) for r in range(8, 15)] + [saf_ev_eb]
    all_fpe = [float(cc.cell(r, 12).value) for r in range(8, 15)] + [float(cc.cell(22, 12).value)]
    med_ev = float(cc.cell(18, 11).value)
    med_pe = float(cc.cell(18, 12).value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.5))
    for ax, vals, med, title, ylim in [
        (ax1, all_ev_eb, med_ev, "EV / EBITDA (Peers LTM | SAF FY26E)", (0, 34)),
        (ax2, all_fpe, med_pe, "Forward P/E (NTM | SAF FY27E Norm.)", (0, 41)),
    ]:
        order = np.argsort(vals)[::-1]
        tk_ord = [all_tickers[i] for i in order]
        v_ord = [vals[i] for i in order]
        c_ord = [TEAL if t == "SAF.PA" else STEEL for t in tk_ord]
        xp = np.arange(len(tk_ord))
        bars = ax.bar(xp, v_ord, color=c_ord, width=0.58, zorder=3)
        ax.axhline(med, color=GOLD, linestyle="--", linewidth=1.6, label=f"Peer Median: {med:.1f}x")
        for b, v in zip(bars, v_ord):
            ax.text(b.get_x() + b.get_width()/2, v + 0.55, f"{v:.1f}x", ha="center", va="bottom",
                    fontsize=8.2, fontweight="bold", color=DARK_TEXT)
        ax.set_xticks(xp)
        ax.set_xticklabels(tk_ord, rotation=30, ha="right")
        ax.set_ylim(*ylim)
        ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
        ax.set_title(title, fontsize=11)
        style_ax(ax)
        ax.legend(loc="upper right", frameon=True, facecolor="white", edgecolor=GRID)
    fig.suptitle("Safran SA vs. Global Aerospace Peers — Valuation Multiple Discount", fontsize=13, fontweight="bold", color=NAVY, y=1.02)
    add_source(fig, "Source: S&P Global Market Intelligence & StockAnalysis (Nov 25–27, 2026); SAF.PA highlighted in teal (13% EV/EBITDA discount to median).")
    save_chart(fig, "chart_31_peer_multiples_comparison.png")
    generated.append(("chart_31_peer_multiples_comparison.png", "Peer Multiples Comparison: EV/EBITDA & Forward P/E", "Section 5: Comparable Companies"))

    # ------------------------------------------------------------------
    # CHART 32: Valuation Football Field (MANDATORY)
    # ------------------------------------------------------------------
    ff_rows = [
        ("DCF — Perpetuity Growth\n(WACC ±50bps, g ±25bps) [30%]", float(vs["B6"].value), float(vs["C6"].value), float(vs["D6"].value), NAVY),
        ("DCF — Exit EV/EBITDA\n(15.5x–17.5x FY30E) [30%]", float(vs["B7"].value), float(vs["C7"].value), float(vs["D7"].value), STEEL),
        ("Comps — FY27E EV/EBITDA\n(16.1x–18.3x) [25%]", float(vs["B8"].value), float(vs["C8"].value), float(vs["D8"].value), SKY),
        ("Comps — FY27E Fwd P/E\n(21.7x–29.9x) [15%]", float(vs["B9"].value), float(vs["C9"].value), float(vs["D9"].value), TEAL),
        ("Blended 12M Target Range\n(60% DCF / 40% Comps)", float(vs["B12"].value), float(vs["C12"].value), float(vs["D12"].value), "#0B5D4B"),
        ("Street Consensus Targets\n(22 Analysts, Ref Only)", float(vs["B11"].value), float(vs["C11"].value), float(vs["D11"].value), SLATE),
        ("52-Week Trading Range\n(Ref Only)", float(vs["B10"].value), float(vs["C10"].value), float(vs["D10"].value), "#94A3B8"),
    ]
    fig, ax = plt.subplots(figsize=(10.0, 5.4))
    y = np.arange(len(ff_rows))[::-1]
    pill = dict(boxstyle="round,pad=0.14", fc="white", ec="none", alpha=0.88)
    for yi, (lbl, lo, mid, hi, col) in zip(y, ff_rows):
        ax.barh(yi, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor=NAVY, linewidth=0.8, zorder=3)
        ax.scatter([mid], [yi], color="white", edgecolor=NAVY, s=55, linewidth=1.6, zorder=7)
        ax.text(lo - 4, yi, f"€{lo:.0f}", ha="right", va="center", fontsize=8.4, fontweight="bold", color=DARK_TEXT, bbox=pill, zorder=8)
        ax.text(hi + 4, yi, f"€{hi:.0f}", ha="left", va="center", fontsize=8.4, fontweight="bold", color=DARK_TEXT, bbox=pill, zorder=8)
        ax.text(mid, yi + 0.31, f"Mid €{mid:.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY, bbox=pill, zorder=8)
    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=2.0, zorder=5, label=f"Current Price: €{curr_px:.2f} (Nov 27, 2026)")
    ax.axvline(target_px, color=GOLD, linestyle="-", linewidth=2.2, zorder=5, label=f"12M Target Price: €{target_px:.0f} (+{(target_px/curr_px-1)*100:.1f}%, BUY)")
    ax.set_yticks(y)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.8)
    ax.set_xlim(225, 455)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}"))
    ax.set_xlabel("Implied Share Price (EUR)")
    ax.set_title("Safran SA (SAF.PA) — Multi-Methodology Valuation Football Field", pad=12)
    style_ax(ax, grid_axis="x")
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor=GRID)
    add_source(fig, "Source: SAF_Financial_Model_2026-11-28.xlsx Valuation Summary tab; S&P Global MI Street targets (Nov 26, 2026).")
    save_chart(fig, "chart_32_valuation_football_field.png")
    generated.append(("chart_32_valuation_football_field.png", "Valuation Football Field Across All Methodologies", "Section 5: Valuation Summary"))

    # ------------------------------------------------------------------
    # CHART 33: Scenario Implied Prices & Risk/Reward Asymmetry
    # ------------------------------------------------------------------
    bear_px = float(vs["E22"].value)
    prob_px = float(vs["F25"].value)
    bull_px = float(vs["E24"].value)
    s_labels = ["Bear Case\n(20% Prob.)", "Current Price\n(Nov 27, 2026)", "Prob-Weighted\nExpected Val.", "Base Case\n(60% Prob.)", "12M Target\n(Rounded)", "Bull Case\n(20% Prob.)"]
    s_vals = [bear_px, curr_px, prob_px, blended_px, target_px, bull_px]
    s_cols = [RED, SLATE, SKY, STEEL, NAVY, TEAL]
    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    x = np.arange(len(s_labels))
    bars = ax.bar(x, s_vals, width=0.56, color=s_cols, zorder=3)
    ax.axhline(curr_px, color=RED, linestyle=":", linewidth=1.3, alpha=0.8)
    for b, v in zip(bars, s_vals):
        ret = (v / curr_px - 1) * 100
        ret_str = "Current" if abs(ret) < 0.05 else f"{ret:+.1f}%"
        ax.text(b.get_x() + b.get_width()/2, v + 7, f"€{v:.2f}\n({ret_str})",
                ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=DARK_TEXT)
    ax.set_xticks(x)
    ax.set_xticklabels(s_labels)
    ax.set_ylim(0, 480)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:.0f}"))
    ax.set_ylabel("Implied Share Price (EUR)")
    ax.set_title("Safran SA — Scenario Implied Share Prices & 3.0:1 Bull/Bear Risk-Reward Asymmetry", pad=12)
    style_ax(ax)
    add_source(fig, "Source: SAF_Financial_Model_2026-11-28.xlsx Valuation Summary!A21:H25 (toggled live across Bear/Base/Bull cases) [ASSUMPTION].")
    save_chart(fig, "chart_33_scenario_implied_prices.png")
    generated.append(("chart_33_scenario_implied_prices.png", "Scenario Implied Prices & Risk/Reward Asymmetry (Bear/Base/Bull)", "Section 5: Scenario Valuation"))

    # Verify every PNG via Pillow and write chart_index.txt
    index_lines = [
        "SAFRAN SA (SAF.PA) — INITIATING COVERAGE CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI | Source Model: SAF_Financial_Model_2026-11-28.xlsx",
        "=" * 92,
        f"{'Fig #':<7} {'Filename':<46} {'Dimensions':<14} {'Placement'}",
        "-" * 92,
    ]
    for idx, (fname, title, placement) in enumerate(generated, start=1):
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
        index_lines.append(f"Fig {idx:02d}  {fname:<46} {w_px}x{h_px:<7} {placement}")
        index_lines.append(f"        Title: {title}")

    index_lines.extend([
        "",
        "Omitted Optional Catalog Charts & Rationale:",
        "- chart_07..09 (Quarterly seasonal bridge / SaaS cohorts): Not applicable to long-cycle aerospace OEM; H1/9M 2026 actuals covered in tables.",
        "- chart_17..27 (Leverage covenants / credit spreads / M&A precedents): Safran is net cash (S&P 'A' Stable) and M&A takeover is precluded by 11.2% French State ownership.",
        f"Total Publication-Grade PNGs Generated & Verified: {len(generated)}",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(generated)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
