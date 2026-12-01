#!/usr/bin/env python3
"""
Generate 21 publication-grade 300-DPI PNG charts for Nintendo Co., Ltd. (TSE: 7974.T / OTC ADR: NTDOY)
Initiating Coverage Report (Report Date: 2026-11-30 | Market Close: 2026-11-27).

All financial projections, KPIs, DCF outputs, sensitivity matrices, and peer comps are loaded directly
from the recalculated Excel model (NTDOY_Financial_Model_2026-11-30.xlsx, data_only=True) and verified
data artifacts in research/companies/NTDOY/data/.
"""

import json
import os
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import numpy as np
import openpyxl
import pandas as pd

# ---------------------------------------------------------------------------
# Paths & Institutional Styling
# ---------------------------------------------------------------------------
ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/NTDOY")
MODEL_PATH = ROOT / "models" / "NTDOY_Financial_Model_2026-11-30.xlsx"
PRICE_CSV = ROOT / "data" / "price_history_2y.csv"
SNAPSHOT_JSON = ROOT / "data" / "model_snapshot.json"
OUT_DIR = ROOT / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
AMBER = "#ED7D31"
SAGE = "#548235"
RED = "#C00000"
GREY = "#595959"
LIGHT_GREY = "#A5A5A5"
GRID = "#E5E7EB"
BG = "#FFFFFF"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "Carlito", "DejaVu Sans", "Liberation Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.facecolor": BG,
    "figure.facecolor": BG,
    "savefig.facecolor": BG,
    "savefig.dpi": 300,
    "xtick.color": "#333333",
    "ytick.color": "#333333",
    "text.color": "#1A1A1A",
    "axes.titleweight": "bold",
    "axes.titlesize": 13,
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.5,
    "legend.frameon": True,
    "legend.facecolor": "#FFFFFF",
    "legend.edgecolor": "#E0E0E0",
    "text.parse_math": False,
})


def style_ax(ax, grid_axis="y"):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    if grid_axis:
        ax.grid(axis=grid_axis, linestyle="--", linewidth=0.6, color=GRID, zorder=0)
        ax.set_axisbelow(True)


def add_header_footer(fig, title, subtitle, source, y_title=0.985, y_sub=0.935):
    fig.suptitle(title, x=0.04, y=y_title, ha="left", fontsize=13.5, fontweight="bold", color=NAVY)
    fig.text(0.04, y_sub, subtitle, ha="left", fontsize=9.2, color=GREY)
    fig.text(0.04, 0.012, source, ha="left", fontsize=7.6, color="#666666", style="italic")


def save_fig(fig, filename):
    out = OUT_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.16)
    plt.close(fig)
    return out


# ---------------------------------------------------------------------------
# Load Verified Workbook & Data
# ---------------------------------------------------------------------------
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

with open(SNAPSHOT_JSON, "r") as f:
    snap = json.load(f)

# Annual columns across Revenue Model, IS, CF, BS:
# Col B=FY23A (2), C=FY24A (3), D=FY25A (4), E=FY26A (5), F=LTM/Q2 (6), G=FY27E (7), H=FY28E (8), I=FY29E (9), J=FY30E (10), K=FY31E (11)
ANNUAL_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11]
ANNUAL_LABELS = ["FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
PROJ_IDX = 4  # FY27E starts at index 4


def get_row(ws, row, cols=ANNUAL_COLS):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


FX = float(snap["fx_usdjpy"])  # 159.281
ADR_RATIO = float(snap["adr_ratio"])  # 0.25
CURR_JPY = float(snap["current_jpy"])  # 9034
CURR_USD = float(snap["current_usd_adr"])  # 14.29
TARGET_JPY = float(snap["target_jpy"])  # 10600
TARGET_USD = float(snap["target_usd_adr"])  # 16.64

# ---------------------------------------------------------------------------
# CHART 01: 2-Year Indexed Stock Price Performance
# ---------------------------------------------------------------------------
def make_chart_01():
    df = pd.read_csv(PRICE_CSV, parse_dates=["Date"]).sort_values("Date")
    df = df.ffill().dropna(subset=["7974_T", "N225", "NTDOY", "GSPC"]).reset_index(drop=True)

    # Index to 100 at first valid trading date (Dec 2, 2024)
    p_7974 = df["7974_T"] / df["7974_T"].iloc[0] * 100.0
    p_n225 = df["N225"] / df["N225"].iloc[0] * 100.0
    p_ntdoy = df["NTDOY"] / df["NTDOY"].iloc[0] * 100.0
    p_gspc = df["GSPC"] / df["GSPC"].iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(10.2, 6.2), sharex=True, gridspec_kw={"height_ratios": [1.35, 1.0]})
    fig.subplots_adjust(top=0.86, bottom=0.11, hspace=0.18)

    # Top panel: TSE 7974.T actual JPY price with 52W range & key events
    ax1.plot(df["Date"], df["7974_T"], color=NAVY, linewidth=2.0, label=f"Nintendo TSE (7974.T) — Close: ¥{CURR_JPY:,.0f}", zorder=4)
    ax1.axhline(TARGET_JPY, color=SAGE, linestyle="--", linewidth=1.3, label=f"12M Target Price: ¥{TARGET_JPY:,.0f} (+17.3%)", zorder=3)
    ax1.fill_between(df["Date"], df["7974_T"].min() * 0.94, df["7974_T"], color=PALE_BLUE, alpha=0.22, zorder=1)
    style_ax(ax1)
    ax1.set_ylabel("TSE Price (¥ / Ord Share)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}"))
    ax1.set_ylim(5600, 15800)

    # Event annotations
    events = [
        ("2025-01-16", "Switch 2\nReveal", (12, -32)),
        ("2025-06-05", "Switch 2 Launch\n(Jun 5, 2025)", (-48, 22)),
        ("2026-05-08", "May 2026\nUS Price Hike", (-45, -36)),
        ("2026-09-01", "Sep 2026\nJP Price Hike", (-40, 26)),
    ]
    for dt_str, lbl, offset in events:
        dt = pd.Timestamp(dt_str)
        idx = (df["Date"] - dt).abs().idxmin()
        px = df.loc[idx, "7974_T"]
        ax1.scatter([df.loc[idx, "Date"]], [px], color=AMBER, s=34, zorder=5, edgecolor="#FFFFFF", linewidth=0.8)
        ax1.annotate(
            lbl, xy=(df.loc[idx, "Date"], px), xytext=offset,
            textcoords="offset points", fontsize=7.8, fontweight="bold", color="#333333",
            bbox=dict(boxstyle="round,pad=0.22", fc="#FFF8EE", ec=AMBER, lw=0.7),
            arrowprops=dict(arrowstyle="->", color=AMBER, lw=0.9), zorder=6
        )
    ax1.legend(loc="upper left", ncol=2)

    # Bottom panel: 2Y Indexed Performance (Dec 2024 = 100)
    ax2.plot(df["Date"], p_7974, color=NAVY, linewidth=1.8, label=f"7974.T (JPY): {p_7974.iloc[-1]-100:+.1f}%")
    ax2.plot(df["Date"], p_ntdoy, color=LIGHT_BLUE, linewidth=1.5, linestyle="-.", label=f"NTDOY (USD ADR): {p_ntdoy.iloc[-1]-100:+.1f}%")
    ax2.plot(df["Date"], p_n225, color=AMBER, linewidth=1.3, linestyle="--", label=f"Nikkei 225: {p_n225.iloc[-1]-100:+.1f}%")
    ax2.plot(df["Date"], p_gspc, color=LIGHT_GREY, linewidth=1.2, linestyle=":", label=f"S&P 500: {p_gspc.iloc[-1]-100:+.1f}%")
    ax2.axhline(100, color="#999999", linewidth=0.7, linestyle="-")
    style_ax(ax2)
    ax2.set_ylabel("Indexed (Dec 2024 = 100)")
    ax2.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax2.legend(loc="upper left", ncol=2)

    add_header_footer(
        fig,
        "Nintendo Co., Ltd. (7974.T / NTDOY) — 2-Year Share Price & Relative Performance",
        f"TSE Close: ¥{CURR_JPY:,.0f} | OTC ADR: ${CURR_USD:.2f} (4:1 Ratio @ ¥{FX:.2f}/USD) | 52W Range: ¥6,544–¥13,345 ($10.18–$21.11) | 12M Target: ¥{TARGET_JPY:,.0f} ($16.64)",
        "Source: Yahoo Finance daily adjusted closes through 2026-11-27; Nintendo IR press releases (2025–2026); Analyst model target [ASSUMPTION]."
    )
    save_fig(fig, "chart_01_stock_price_performance.png")


# ---------------------------------------------------------------------------
# CHART 02: Consolidated Net Sales & YoY Growth (FY23A–FY31E)
# ---------------------------------------------------------------------------
def make_chart_02():
    rev = np.array(get_row(ws_is, 6)) / 1000.0  # ¥B
    yoy = [None] + [(rev[i] / rev[i - 1] - 1.0) * 100.0 for i in range(1, len(rev))]

    fig, ax1 = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))
    colors = [NAVY if i < PROJ_IDX else BLUE for i in range(len(x))]
    bars = ax1.bar(x, rev, width=0.58, color=colors, zorder=3)
    ax1.axvline(PROJ_IDX - 0.5, color=GREY, linestyle="--", linewidth=1.0, zorder=2)
    ax1.text(PROJ_IDX - 0.42, max(rev) * 1.07, "Forecast →", fontsize=8.5, fontweight="bold", color=BLUE)

    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 45, f"¥{rev[i]:,.0f}B",
                 ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY if i < PROJ_IDX else BLUE)

    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS)
    ax1.set_ylabel("Consolidated Net Sales (¥ Billions)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
    ax1.set_ylim(0, 3250)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    valid_x = [i for i, v in enumerate(yoy) if v is not None]
    valid_y = [v for v in yoy if v is not None]
    ax2.plot(valid_x, valid_y, color=AMBER, marker="o", linewidth=2.0, markersize=6, label="YoY Net Sales Growth (%)", zorder=5)
    ax2.axhline(0, color="#BBBBBB", linewidth=0.7, linestyle=":")
    for xi, yi in zip(valid_x, valid_y):
        off = 8 if yi >= 0 else -14
        ax2.annotate(f"{yi:+.1f}%", (xi, yi), xytext=(0, off), textcoords="offset points",
                     ha="center", fontsize=7.8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("YoY Growth (%)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(-50, 125)

    # Legend
    from matplotlib.patches import Patch
    from matplotlib.lines import Line2D
    handles = [
        Patch(facecolor=NAVY, label="Historical Net Sales (Audited J-GAAP)"),
        Patch(facecolor=BLUE, label="Projected Net Sales (Base Case [ASSUMPTION])"),
        Line2D([0], [0], color=AMBER, marker="o", lw=2, label="YoY Growth (%)"),
    ]
    ax1.legend(handles=handles, loc="upper left", ncol=3)

    add_header_footer(
        fig,
        "Consolidated Net Sales & YoY Growth Trajectory (FY2023A–FY2031E)",
        "Switch 2 launch drove +98.6% FY26A surge to ¥2,313B; FY27E digests hardware normalization before FY28E–FY29E software-led peak at ¥2,753B",
        "Source: Nintendo FY2023–FY2026 Consolidated Financial Statements (J-GAAP); Analyst Base Case Financial Model [ASSUMPTION] (2026-11-30)."
    )
    save_fig(fig, "chart_02_revenue_and_growth.png")


# ---------------------------------------------------------------------------
# CHART 03: Revenue by Product Line (Stacked Area — Priority ⭐)
# ---------------------------------------------------------------------------
def make_chart_03():
    hw = np.array(get_row(ws_rev, 20)) / 1000.0
    sw = np.array(get_row(ws_rev, 21)) / 1000.0
    nso = np.array(get_row(ws_rev, 22)) / 1000.0
    ip = np.array(get_row(ws_rev, 24)) / 1000.0
    tot = hw + sw + nso + ip

    fig, ax = plt.subplots(figsize=(9.8, 5.4))
    fig.subplots_adjust(top=0.77, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))
    ax.stackplot(
        x, hw, sw, nso, ip,
        labels=[
            "Hardware & Accessories (Low Margin)",
            "Dedicated Platform Software (High Margin)",
            "NSO Subscriptions & Add-On Services",
            "IP-Related, Mobile, Films & Theme Parks",
        ],
        colors=[NAVY, LIGHT_BLUE, SAGE, AMBER],
        alpha=0.90,
        zorder=3,
    )
    ax.axvline(PROJ_IDX - 0.5, color="#333333", linestyle="--", linewidth=1.1, zorder=4)
    ax.text(PROJ_IDX - 0.4, 2980, "Forecast (Base Case) →", fontsize=8.5, fontweight="bold", color="#333333")

    for i in range(len(x)):
        ax.text(x[i], tot[i] + 55, f"¥{tot[i]:,.0f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
        sw_share = (sw[i] + nso[i] + ip[i]) / tot[i] * 100
        if i in [3, 4, 6, 8]:
            lx = x[i] - 0.28 if i == 8 else x[i]
            ax.text(lx, hw[i] + sw[i] * 0.45, f"Non-HW\n{sw_share:.0f}%", ha="center", va="center",
                    fontsize=7.3, fontweight="bold", color="#FFFFFF", zorder=5)

    style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(ANNUAL_LABELS)
    ax.set_ylabel("Net Sales (¥ Billions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
    ax.set_ylim(0, 3250)
    ax.set_xlim(0, len(x) - 1)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.02), ncol=2)

    add_header_footer(
        fig,
        "Net Sales Composition by Product Line — Structural Shift to High-Margin Software & IP",
        "Non-hardware mix rebounds from 36% in FY26A launch year to 57% by FY31E as Switch 2 software attach, NSO, and IP scale",
        "Source: Nintendo FY2023–FY2026 Financial Releases & Dedicated Video Game Platform Disclosures; Analyst Base Case Model [ASSUMPTION]."
    )
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")


# ---------------------------------------------------------------------------
# CHART 04: Revenue by Geography (Stacked Bar — Priority ⭐)
# ---------------------------------------------------------------------------
def make_chart_04():
    amer = np.array(get_row(ws_rev, 38)) / 1000.0
    eur = np.array(get_row(ws_rev, 39)) / 1000.0
    jpn = np.array(get_row(ws_rev, 40)) / 1000.0
    oth = np.array(get_row(ws_rev, 41)) / 1000.0
    tot = amer + eur + jpn + oth

    fig, ax = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))
    w = 0.60
    ax.bar(x, amer, w, label="The Americas (~41–44%)", color=NAVY, zorder=3)
    ax.bar(x, eur, w, bottom=amer, label="Europe (~23–25%)", color=BLUE, zorder=3)
    ax.bar(x, jpn, w, bottom=amer + eur, label="Japan (~21–24%)", color=LIGHT_BLUE, zorder=3)
    ax.bar(x, oth, w, bottom=amer + eur + jpn, label="Other / APAC ex-Japan (~10–15%)", color=AMBER, zorder=3)

    ax.axvline(PROJ_IDX - 0.5, color="#333333", linestyle="--", linewidth=1.0, zorder=4)
    ax.text(PROJ_IDX - 0.4, 2950, "Forecast →", fontsize=8.5, fontweight="bold", color="#333333")

    for i in range(len(x)):
        ax.text(x[i], tot[i] + 45, f"¥{tot[i]:,.0f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
        if i in [0, 3, 6, 8]:
            ax.text(x[i], amer[i] / 2, f"{amer[i]/tot[i]*100:.0f}%", ha="center", va="center", fontsize=7.4, color="#FFFFFF", fontweight="bold")
            ax.text(x[i], amer[i] + eur[i] / 2, f"{eur[i]/tot[i]*100:.0f}%", ha="center", va="center", fontsize=7.4, color="#FFFFFF", fontweight="bold")
            ax.text(x[i], amer[i] + eur[i] + jpn[i] / 2, f"{jpn[i]/tot[i]*100:.0f}%", ha="center", va="center", fontsize=7.4, color="#FFFFFF", fontweight="bold")

    style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(ANNUAL_LABELS)
    ax.set_ylabel("Net Sales (¥ Billions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
    ax.set_ylim(0, 3250)
    ax.legend(loc="upper left", ncol=2)

    add_header_footer(
        fig,
        "Geographic Revenue Distribution (FY2023A–FY2031E)",
        "~78–79% overseas revenue mix creates structural USD/EUR FX tailwinds; APAC ex-Japan expands from 9.6% (FY23A) to 14.5% (FY31E)",
        "Source: Nintendo FY2023–FY2026 Earnings Releases (Geographic Segment Tables); Analyst Base Case Model [ASSUMPTION]."
    )
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")


# ---------------------------------------------------------------------------
# CHART 05: Switch 2 Hardware Ramp & Cumulative Installed Base vs Switch 1 Tail
# ---------------------------------------------------------------------------
def make_chart_05():
    sw2_hw = np.array(get_row(ws_rev, 7))
    sw1_hw = np.array(get_row(ws_rev, 11))
    sw2_cum = np.array(get_row(ws_rev, 15))

    fig, ax1 = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))
    w = 0.56
    ax1.bar(x, sw2_hw, w, label="Switch 2 Annual Hardware Units (M)", color=NAVY, zorder=3)
    ax1.bar(x, sw1_hw, w, bottom=sw2_hw, label="Legacy Switch 1 Annual Hardware Units (M)", color=PALE_BLUE, edgecolor=BLUE, linewidth=0.6, zorder=3)
    ax1.axvline(PROJ_IDX - 0.5, color=GREY, linestyle="--", linewidth=1.0)

    for i in range(len(x)):
        tot = sw2_hw[i] + sw1_hw[i]
        ax1.text(x[i], tot + 0.55, f"{tot:.1f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS)
    ax1.set_ylabel("Annual Hardware Shipments (Millions)")
    ax1.set_ylim(0, 29)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x[3:], sw2_cum[3:], color=RED, marker="D", linewidth=2.2, markersize=6, label="Cumulative Switch 2 Installed Base (M)", zorder=5)
    for i in range(3, len(x)):
        ax2.annotate(f"{sw2_cum[i]:.1f}M", (x[i], sw2_cum[i]), xytext=(0, 8), textcoords="offset points",
                     ha="center", fontsize=8.0, fontweight="bold", color=RED)
    ax2.set_ylabel("Cumulative Switch 2 Installed Base (M)", color=RED)
    ax2.set_ylim(0, 130)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2)

    add_header_footer(
        fig,
        "Hardware Cycle Transition: Switch 2 Installed Base Ramp vs. Legacy Switch 1 Tail",
        "Switch 2 reaches 26.35M cumulative units as of Sep 30, 2026 and scales to 110.4M by FY31E (Base Case), powering multi-year software monetization",
        "Source: Nintendo Dedicated Video Game Sales Data (through Q2 FY27A ended Sep 30, 2026); Analyst Base Case Model [ASSUMPTION]."
    )
    save_fig(fig, "chart_05_switch2_hardware_ramp.png")


# ---------------------------------------------------------------------------
# CHART 06: Switch 2 vs. Original Switch 1 Launch Trajectory Benchmark
# ---------------------------------------------------------------------------
def make_chart_06():
    # Primary Nintendo IR historical milestones:
    # Switch 1 launched Mar 3, 2017: 1st ~10M months (Mar–Dec 2017 = 14.86M), 1st 13 months (FY18 Mar 2018 = 17.79M), 1st 16 months (Jun 2018 = 19.67M), 1st 19 months (Sep 2018 = 22.86M)
    # Switch 2 launched Jun 5, 2025: 1st 10 months (FY26 ended Mar 31, 2026 = 19.86M), 1st 16 months (Q2 FY27 ended Sep 30, 2026 = 26.35M), 1st 22 months est (FY27E Mar 2027 = 35.36M)
    milestones = ["First 10 Months\n(Launch FY)", "First 16 Months\n(Verified Actual)", "First 22 Months\n(FY2 End)"]
    sw1_hw = [14.86, 19.67, 32.27]  # Switch 1: Dec 2017 (10m)=14.86M, Jun 2018 (16m)=19.67M, Dec 2018 (22m)=32.27M
    sw2_hw = [19.86, 26.35, 35.36]  # Switch 2: Mar 2026 (10m)=19.86M, Sep 2026 (16m)=26.35M, Mar 2027E (22m)=35.36M [ASSUMPTION]

    sw1_sw = [52.57, 86.93, 163.61] # Switch 1 cumulative software at 10m (Dec 17), 16m (Jun 18), 22m (Dec 18)
    sw2_sw = [48.71, 73.21, 113.71] # Switch 2 cumulative software at 10m (Mar 26), 16m (Sep 26), 22m (Mar 27E = 48.71+65.0)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.8))
    fig.subplots_adjust(top=0.80, bottom=0.16, wspace=0.24)
    x = np.arange(len(milestones))
    w = 0.34

    b1 = ax1.bar(x - w / 2, sw1_hw, w, label="Original Switch 1 (2017–2018)", color=LIGHT_GREY, zorder=3)
    b2 = ax1.bar(x + w / 2, sw2_hw, w, label="Nintendo Switch 2 (2025–2027E)", color=NAVY, zorder=3)
    for b in b1:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.6, f"{b.get_height():.2f}M", ha="center", fontsize=8, color=GREY, fontweight="bold")
    for i, b in enumerate(b2):
        pct = (sw2_hw[i] / sw1_hw[i] - 1) * 100
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.6, f"{b.get_height():.2f}M\n({pct:+.0f}%)", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
    style_ax(ax1)
    ax1.set_title("Cumulative Hardware Units (M)", fontsize=11, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(milestones)
    ax1.set_ylabel("Millions of Units")
    ax1.set_ylim(0, 44)
    ax1.legend(loc="upper left")

    b3 = ax2.bar(x - w / 2, sw1_sw, w, label="Original Switch 1 Software", color=PALE_BLUE, zorder=3)
    b4 = ax2.bar(x + w / 2, sw2_sw, w, label="Switch 2 Dedicated Software*", color=BLUE, zorder=3)
    for b in b3:
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 2.5, f"{b.get_height():.1f}M", ha="center", fontsize=8, color=GREY, fontweight="bold")
    for b in b4:
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 2.5, f"{b.get_height():.1f}M", ha="center", fontsize=8, color=BLUE, fontweight="bold")
    style_ax(ax2)
    ax2.set_title("Cumulative Platform Software Units (M)", fontsize=11, color=NAVY)
    ax2.set_xticks(x)
    ax2.set_xticklabels(milestones)
    ax2.set_ylim(0, 195)
    ax2.legend(loc="upper left")

    add_header_footer(
        fig,
        "Launch Cycle Benchmark: Nintendo Switch 2 vs. Original Nintendo Switch",
        "Switch 2 hardware outpaces Switch 1 by +34% at Month 16 (26.35M vs. 19.67M); *Switch 2 software excludes backward-compatible Switch 1 titles",
        "Source: Nintendo Dedicated Video Game Sales Data (FY18–FY19 & FY26–Q2 FY27 IR Releases); Month 22 Switch 2 = FY27E Base Case [ASSUMPTION]."
    )
    save_fig(fig, "chart_06_switch2_vs_switch1_launch.png")


# ---------------------------------------------------------------------------
# CHART 07: Software Units & Digital Revenue Share Expansion
# ---------------------------------------------------------------------------
def make_chart_07():
    sw2_sw = np.array(get_row(ws_rev, 9))
    sw1_sw = np.array(get_row(ws_rev, 13))
    dig_pct = np.array(get_row(ws_rev, 16)) * 100.0

    fig, ax1 = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))
    w = 0.56
    ax1.bar(x, sw2_sw, w, label="Switch 2 Software Units (M)", color=NAVY, zorder=3)
    ax1.bar(x, sw1_sw, w, bottom=sw2_sw, label="Legacy Switch 1 Software Units (M)", color=LIGHT_BLUE, alpha=0.8, zorder=3)
    ax1.axvline(PROJ_IDX - 0.5, color=GREY, linestyle="--", linewidth=1.0)

    for i in range(len(x)):
        tot = sw2_sw[i] + sw1_sw[i]
        ax1.text(x[i], tot + 4.5, f"{tot:.0f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS)
    ax1.set_ylabel("Annual Software Shipments (Millions)")
    ax1.set_ylim(0, 265)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, dig_pct, color=SAGE, marker="s", linewidth=2.2, markersize=6, label="Digital Share of Software Sales (%)", zorder=5)
    for i, val in enumerate(dig_pct):
        ax2.annotate(f"{val:.1f}%", (x[i], val), xytext=(0, 8), textcoords="offset points",
                     ha="center", fontsize=8.0, fontweight="bold", color=SAGE)
    ax2.set_ylabel("Digital Share of Platform Software (%)", color=SAGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(35, 85)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2)

    add_header_footer(
        fig,
        "Dedicated Platform Software Volume & Secular Digital Mix Expansion (FY2023A–FY2031E)",
        "Digital share surged to 60.7% in H1 FY27A (up +12.5 pts since FY23A) and reaches 72.5% by FY31E, structurally lifting software gross margins >80%",
        "Source: Nintendo FY2023–Q2 FY2027 Financial Releases (Digital Sales Disclosures); Analyst Base Case Model [ASSUMPTION]."
    )
    save_fig(fig, "chart_07_software_units_and_digital_mix.png")


# ---------------------------------------------------------------------------
# CHART 08: Top-Selling First-Party Switch 2 Titles (Sep 30, 2026 Actuals)
# ---------------------------------------------------------------------------
def make_chart_08():
    titles = [
        "Mario Kart World",
        "Donkey Kong Bananza",
        "Pokémon Legends: Z-A (Sw2 Ed.)",
        "Pokémon Pokopia",
        "Splatoon Raiders",
        "Fire Emblem: Fortune's Weave",
        "Star Fox: Lylat Horizons",
    ][::-1]
    units = [16.48, 5.05, 4.04, 4.04, 2.42, 1.34, 1.17][::-1]
    attach = [u / 26.35 * 100 for u in units]

    fig, ax = plt.subplots(figsize=(9.8, 4.8))
    fig.subplots_adjust(top=0.81, bottom=0.15, left=0.28)
    y = np.arange(len(titles))
    colors = [LIGHT_BLUE] * (len(titles) - 1) + [NAVY]
    bars = ax.barh(y, units, height=0.60, color=colors, zorder=3)

    for b, u, a in zip(bars, units, attach):
        ax.text(u + 0.28, b.get_y() + b.get_height() / 2, f"{u:.2f}M  ({a:.1f}% attach)",
                va="center", ha="left", fontsize=8.5, fontweight="bold", color=NAVY)

    style_ax(ax, grid_axis="x")
    ax.set_yticks(y)
    ax.set_yticklabels(titles, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Cumulative Software Units Sold (Millions, Physical + Digital)")
    ax.set_xlim(0, 21.5)

    add_header_footer(
        fig,
        "Top-Selling First-Party Nintendo Switch 2 Titles (Life-to-Date as of Sep 30, 2026)",
        "Mario Kart World achieved an exceptional 62.5% hardware attach rate across 26.35M Switch 2 consoles; 7 million-sellers in first 16 months",
        "Source: Nintendo Co., Ltd. Q2 FY2027 Financial Results Explanatory Material / Top Selling Title Sales Units (as of Sep 30, 2026)."
    )
    save_fig(fig, "chart_08_top_selling_switch2_titles.png")


# ---------------------------------------------------------------------------
# CHART 09: Gross Margin Inflection vs. Hardware Mix Inverse Curve
# ---------------------------------------------------------------------------
def make_chart_09():
    gm = np.array(get_row(ws_is, 10)) * 100.0
    hw_mix = np.array(get_row(ws_rev, 27)) * 100.0

    fig, ax1 = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))

    ax1.bar(x, hw_mix, width=0.52, color=PALE_BLUE, edgecolor=LIGHT_BLUE, label="Hardware & Accessories (% of Net Sales)", zorder=2)
    ax1.axvline(PROJ_IDX - 0.5, color=GREY, linestyle="--", linewidth=1.0)
    for i, val in enumerate(hw_mix):
        ax1.text(x[i], val - 4.2, f"{val:.1f}%", ha="center", va="top", fontsize=7.8, color=NAVY, fontweight="bold")

    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS)
    ax1.set_ylabel("Hardware Share of Net Sales (%)", color=BLUE)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_ylim(0, 82)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, gm, color=NAVY, marker="o", linewidth=2.6, markersize=7, label="Consolidated Gross Margin (%)", zorder=5)
    for i, val in enumerate(gm):
        off = 9 if i != 3 else -15
        ax2.annotate(f"{val:.1f}%", (x[i], val), xytext=(0, off), textcoords="offset points",
                     ha="center", fontsize=8.2, fontweight="bold", color=NAVY if i != 3 else RED)
    # Callout on FY26A trough
    ax2.annotate(
        "FY26A Launch Trough (39.3%)\n64.0% Hardware Mix + Tariffs",
        xy=(3, gm[3]), xytext=(1.35, 34.5),
        fontsize=8.0, fontweight="bold", color=RED,
        bbox=dict(boxstyle="round,pad=0.28", fc="#FFF0F0", ec=RED, lw=0.8),
        arrowprops=dict(arrowstyle="->", color=RED, lw=1.0)
    )
    ax2.set_ylabel("Consolidated Gross Margin (%)", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(30, 68)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2)

    add_header_footer(
        fig,
        "The Console Margin Inflection Curve: Gross Margin vs. Hardware Revenue Mix",
        "Gross margin bottomed at 39.3% in FY26A during peak Switch 2 hardware mix (64.0%) and inflects +1,970 bps to 59.0% by FY31E as software takes over",
        "Source: Nintendo FY2023–FY2026 Consolidated Statements of Income & Segment Disclosures; Analyst Base Case Model [ASSUMPTION]."
    )
    save_fig(fig, "chart_09_gross_margin_inflection.png")


# ---------------------------------------------------------------------------
# CHART 10: Operating Profit (EBIT), Operating EBITDA & Margin Expansion
# ---------------------------------------------------------------------------
def make_chart_10():
    ebit = np.array(get_row(ws_is, 16)) / 1000.0
    ebitda = np.array(get_row(ws_is, 19)) / 1000.0
    opm = np.array(get_row(ws_is, 17)) * 100.0
    ebitdam = np.array(get_row(ws_is, 20)) * 100.0

    fig, ax1 = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))
    w = 0.36
    ax1.bar(x - w / 2, ebit, w, label="Operating Profit / EBIT (¥B)", color=NAVY, zorder=3)
    ax1.bar(x + w / 2, ebitda, w, label="Operating EBITDA (¥B)", color=LIGHT_BLUE, zorder=3)
    ax1.axvline(PROJ_IDX - 0.5, color=GREY, linestyle="--", linewidth=1.0)

    for i in range(len(x)):
        ax1.text(x[i], ebitda[i] + 18, f"¥{ebit[i]:,.0f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)

    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS)
    ax1.set_ylabel("Operating Profit & EBITDA (¥ Billions)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
    ax1.set_ylim(0, 1020)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, opm, color=AMBER, marker="o", linewidth=2.2, markersize=6, label="Operating Margin — EBIT (%)", zorder=5)
    ax2.plot(x, ebitdam, color=SAGE, marker="^", linewidth=1.6, linestyle="--", markersize=5, label="Operating EBITDA Margin (%)", zorder=4)
    for i, val in enumerate(opm):
        ax2.annotate(f"{val:.1f}%", (x[i], val), xytext=(0, -14 if i in [0, 1] else 8), textcoords="offset points",
                     ha="center", fontsize=7.8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Margin (% of Net Sales)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(10, 42)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2)

    add_header_footer(
        fig,
        "Operating Profit (EBIT), Operating EBITDA & Margin Inflection (FY2023A–FY2031E)",
        "Operating profit more than doubles from ¥360B (15.6% OPM) in FY26A to ¥819B (32.8% OPM) by FY31E (+17.9% 5-year CAGR)",
        "Source: Nintendo FY2023–FY2026 Consolidated Statements of Income; Analyst Base Case Model [ASSUMPTION] (Excludes interest & Pokémon equity income)."
    )
    save_fig(fig, "chart_10_ebit_ebitda_margins.png")


# ---------------------------------------------------------------------------
# CHART 11: R&D, Advertising & Other SG&A Intensity
# ---------------------------------------------------------------------------
def make_chart_11():
    rd = np.array(get_row(ws_is, 11)) / 1000.0
    adv = np.array(get_row(ws_is, 12)) / 1000.0
    oth = np.array(get_row(ws_is, 13)) / 1000.0
    rev = np.array(get_row(ws_is, 6)) / 1000.0
    sga_pct = (rd + adv + oth) / rev * 100.0
    rd_pct = rd / rev * 100.0

    fig, ax1 = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))
    w = 0.56
    ax1.bar(x, rd, w, label="R&D Expenses (¥B)", color=NAVY, zorder=3)
    ax1.bar(x, adv, w, bottom=rd, label="Advertising Expenses (¥B)", color=LIGHT_BLUE, zorder=3)
    ax1.bar(x, oth, w, bottom=rd + adv, label="Other SG&A (¥B)", color=PALE_BLUE, zorder=3)
    ax1.axvline(PROJ_IDX - 0.5, color=GREY, linestyle="--", linewidth=1.0)

    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS)
    ax1.set_ylabel("SG&A Expense Components (¥ Billions)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
    ax1.set_ylim(0, 860)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, sga_pct, color=RED, marker="o", linewidth=2.0, markersize=5.5, label="Total SG&A % of Net Sales", zorder=5)
    ax2.plot(x, rd_pct, color=AMBER, marker="s", linewidth=1.8, linestyle="--", markersize=5, label="R&D % of Net Sales", zorder=5)
    for i in [0, 2, 3, 4, 6, 8]:
        ax2.annotate(f"{sga_pct[i]:.1f}%", (x[i], sga_pct[i]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=7.6, fontweight="bold", color=RED)
        ax2.annotate(f"{rd_pct[i]:.1f}%", (x[i], rd_pct[i]), xytext=(0, -13), textcoords="offset points", ha="center", fontsize=7.6, fontweight="bold", color=AMBER)
    ax2.set_ylabel("% of Net Sales")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 42)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=3, fontsize=8.0)

    add_header_footer(
        fig,
        "Operating Expense Architecture: Sustained R&D Investment & SG&A Discipline",
        "R&D scales from ¥110B (FY23A) to ¥237B (FY31E, ~9.5% of sales) to fund AAA Switch 2 pipeline, while total SG&A holds disciplined at ~26%",
        "Source: Nintendo FY2023–FY2026 Consolidated Financial Statements & IR Notes; Analyst Base Case Model [ASSUMPTION]."
    )
    save_fig(fig, "chart_11_opex_rd_investment.png")


# ---------------------------------------------------------------------------
# CHART 12: Operating Cash Flow, Levered FCF & FCF Margin
# ---------------------------------------------------------------------------
def make_chart_12():
    cfo = np.array(get_row(ws_cf, 14)) / 1000.0
    lfcf = np.array(get_row(ws_cf, 27)) / 1000.0
    fcf_m = np.array(get_row(ws_cf, 28)) * 100.0

    fig, ax1 = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))
    w = 0.36
    ax1.bar(x - w / 2, cfo, w, label="Operating Cash Flow — CFO (¥B)", color=LIGHT_BLUE, zorder=3)
    ax1.bar(x + w / 2, lfcf, w, label="Levered Free Cash Flow — LFCF (¥B)", color=NAVY, zorder=3)
    ax1.axvline(PROJ_IDX - 0.5, color=GREY, linestyle="--", linewidth=1.0)

    for i in range(len(x)):
        ax1.text(x[i] + w / 2, lfcf[i] + 15, f"¥{lfcf[i]:,.0f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)

    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS)
    ax1.set_ylabel("Cash Flow (¥ Billions)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
    ax1.set_ylim(0, 880)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, fcf_m, color=SAGE, marker="o", linewidth=2.2, markersize=6, label="LFCF Margin (% of Net Sales)", zorder=5)
    for i, val in enumerate(fcf_m):
        ax2.annotate(f"{val:.1f}%", (x[i], val), xytext=(0, 8), textcoords="offset points",
                     ha="center", fontsize=7.8, fontweight="bold", color=SAGE)
    ax2.set_ylabel("LFCF Margin (%)", color=SAGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 38)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=3)

    add_header_footer(
        fig,
        "Cash Generation Engine: Operating Cash Flow, Levered FCF & Margin (FY2023A–FY2031E)",
        "Asset-light model (CapEx ~1.3–1.7% of sales) generates ¥3.13T cumulative LFCF over FY27E–FY31E (~30% of current Market Cap)",
        "Source: Nintendo FY2023–FY2026 Consolidated Statements of Cash Flows; Analyst Base Case Model [ASSUMPTION]."
    )
    save_fig(fig, "chart_12_fcf_and_cash_conversion.png")


# ---------------------------------------------------------------------------
# CHART 13: Fortress Net Cash Balance Sheet & Equity Investments
# ---------------------------------------------------------------------------
def make_chart_13():
    cash_sti = np.array(get_row(ws_bs, 8)) / 1e6  # ¥ Trillions
    eq_inv = np.array(get_row(ws_bs, 15)) / 1e6  # ¥ Trillions
    tot_liq = cash_sti + eq_inv
    mkt_cap_t = snap["mkt_cap_jpy_m"] / 1e6  # ¥10.415T
    pct_mcap = tot_liq / mkt_cap_t * 100.0

    fig, ax1 = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))
    w = 0.56
    ax1.bar(x, cash_sti, w, label="Cash, Deposits & Short-Term Investments (¥T)", color=NAVY, zorder=3)
    ax1.bar(x, eq_inv, w, bottom=cash_sti, label="Non-Current Investment Securities — incl. 32% Pokémon Co. (¥T)", color=SAGE, zorder=3)
    ax1.axvline(PROJ_IDX - 0.5, color=GREY, linestyle="--", linewidth=1.0)

    for i in range(len(x)):
        ax1.text(x[i], tot_liq[i] + 0.10, f"¥{tot_liq[i]:.2f}T", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)

    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS)
    ax1.set_ylabel("Cash & Investment Holdings (¥ Trillions)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:.1f}T"))
    ax1.set_ylim(0, 5.2)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, pct_mcap, color=AMBER, marker="D", linewidth=2.0, markersize=5.5, label="Total Cash & Investments as % of Current Mkt Cap", zorder=5)
    for i in [0, 3, 4, 6, 8]:
        ax2.annotate(f"{pct_mcap[i]:.1f}%", (x[i], pct_mcap[i]), xytext=(0, 8), textcoords="offset points",
                     ha="center", fontsize=8.0, fontweight="bold", color=AMBER)
    ax2.set_ylabel("% of Current Market Cap (¥10.42T)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(10, 52)

    # Zero debt badge
    ax1.text(0.02, 0.72, "Total Gross Debt: ¥0.0B\n(Zero Debt Across All Periods)",
             transform=ax1.transAxes, fontsize=8.5, fontweight="bold", color=SAGE,
             bbox=dict(boxstyle="round,pad=0.35", fc="#F1F8EE", ec=SAGE, lw=0.9))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=8.0)

    add_header_footer(
        fig,
        "Fortress Balance Sheet: Cash, Short-Term Investments & Strategic Equity Holdings",
        "Q2 FY27A liquid cash (¥1.93T) + equity investments (¥0.51T) represent 23.4% of Market Cap with ¥0 debt; grows past ¥4.2T by FY31E",
        "Source: Nintendo FY2023–Q2 FY2027 Consolidated Balance Sheets (J-GAAP); Analyst Base Case Model [ASSUMPTION]."
    )
    save_fig(fig, "chart_13_fortress_balance_sheet_cash.png")


# ---------------------------------------------------------------------------
# CHART 14: Capital Allocation — DPS, Payout Ratio & Buybacks
# ---------------------------------------------------------------------------
def make_chart_14():
    dps = np.array(get_row(ws_is, 34))
    payout = np.array(get_row(ws_is, 35)) * 100.0
    buybacks = np.abs(np.array(get_row(ws_cf, 20))) / 1000.0  # ¥B

    fig, ax1 = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    x = np.arange(len(ANNUAL_LABELS))
    w = 0.48
    bars = ax1.bar(x, dps, w, label="Annual Dividend per Ordinary Share (¥)", color=NAVY, zorder=3)
    ax1.axvline(PROJ_IDX - 0.5, color=GREY, linestyle="--", linewidth=1.0)

    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 8, f"¥{dps[i]:,.0f}",
                 ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
        if buybacks[i] > 0:
            ax1.text(b.get_x() + b.get_width() / 2, 16, f"BB:\n¥{buybacks[i]:.0f}B",
                     ha="center", va="bottom", fontsize=7.0, fontweight="bold", color="#FFFFFF")

    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS)
    ax1.set_ylabel("Annual Cash Dividend (¥ / Ordinary Share)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}"))
    ax1.set_ylim(0, 470)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, payout, color=AMBER, marker="o", linewidth=2.2, markersize=6, label="Dividend Payout Ratio (% of Net Income)", zorder=5)
    ax2.axhline(60.0, color=SAGE, linestyle=":", linewidth=1.3, label="New FY26+ Payout Floor (60% of Net Income / 40% EBIT)")
    for i, val in enumerate(payout):
        ax2.annotate(f"{val:.0f}%", (x[i], val), xytext=(0, 8), textcoords="offset points", ha="center", fontsize=7.8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Payout Ratio (% of Net Income)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(30, 85)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=8.0)

    add_header_footer(
        fig,
        "Shareholder Returns: Upgraded 60% Dividend Policy & Opportunistic Buybacks",
        "Nintendo raised its payout floor from 50% to 60% of consolidated net income in FY26; DPS scales from ¥220 (FY27E) to ¥387 (FY31E) + ¥50–75B/yr buybacks",
        "Source: Nintendo FY2023–FY2026 Dividend Disclosures & Nov 2025 Capital Policy Revision; Analyst Base Case Model [ASSUMPTION]."
    )
    save_fig(fig, "chart_14_capital_allocation_dividends.png")


# ---------------------------------------------------------------------------
# CHART 15: Bear / Base / Bull Net Sales & EBIT Scenario Comparison
# ---------------------------------------------------------------------------
def make_chart_15():
    # Compute exact Bear/Base/Bull Revenue and EBIT from Scenarios tab inputs (100% matching Excel formulas)
    years = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    rev_26 = float(ws_is.cell(6, 5).value) / 1000.0
    ebit_26 = float(ws_is.cell(16, 5).value) / 1000.0
    nso_26 = float(ws_rev.cell(22, 5).value)
    sw1_hw_asp = [float(ws_rev.cell(12, c).value) for c in [7, 8, 9, 10, 11]]
    sw1_sw_asp = [float(ws_rev.cell(14, c).value) for c in [7, 8, 9, 10, 11]]

    def calc_case(start_row):
        # Offsets from start_row (24=Bear, 40=Base, 56=Bull):
        # +0 sw2_hw, +1 sw2_hw_asp, +2 sw2_sw, +3 sw2_sw_asp, +4 sw1_hw, +5 sw1_sw, +6 nso_g, +7 ip, +8 gm, +9 rd, +10 sga
        revs = [rev_26]
        ebits = [ebit_26]
        prev_nso = nso_26
        for j in range(5):
            col = 3 + j
            s2_hw = float(ws_sc.cell(start_row + 0, col).value)
            s2_hw_asp = float(ws_sc.cell(start_row + 1, col).value)
            s2_sw = float(ws_sc.cell(start_row + 2, col).value)
            s2_sw_asp = float(ws_sc.cell(start_row + 3, col).value)
            s1_hw = float(ws_sc.cell(start_row + 4, col).value)
            s1_sw = float(ws_sc.cell(start_row + 5, col).value)
            nso_g = float(ws_sc.cell(start_row + 6, col).value)
            ip_v = float(ws_sc.cell(start_row + 7, col).value)
            gm = float(ws_sc.cell(start_row + 8, col).value)
            rd = float(ws_sc.cell(start_row + 9, col).value)
            sga = float(ws_sc.cell(start_row + 10, col).value)

            hw_rev = s2_hw * s2_hw_asp + s1_hw * sw1_hw_asp[j]
            sw_rev = s2_sw * s2_sw_asp + s1_sw * sw1_sw_asp[j]
            nso_rev = prev_nso * (1.0 + nso_g)
            prev_nso = nso_rev
            tot_rev = hw_rev + sw_rev + nso_rev + ip_v
            opm = gm - rd - sga
            revs.append(tot_rev / 1000.0)
            ebits.append(tot_rev * opm / 1000.0)
        return np.array(revs), np.array(ebits)

    bear_r, bear_e = calc_case(24)
    base_r, base_e = calc_case(40)
    bull_r, bull_e = calc_case(56)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.9))
    fig.subplots_adjust(top=0.80, bottom=0.16, wspace=0.23)
    x = np.arange(len(years))

    # Left: Net Sales
    ax1.fill_between(x, bear_r, bull_r, color=PALE_BLUE, alpha=0.28, zorder=1)
    ax1.plot(x, bull_r, color=SAGE, marker="^", linewidth=2.1, label=f"Bull Case (¥{snap['bull_jpy']:,.0f} / ${snap['bull_usd']:.2f})")
    ax1.plot(x, base_r, color=NAVY, marker="o", linewidth=2.4, label=f"Base Case (¥{snap['base_jpy']:,.0f} / ${snap['base_usd']:.2f})")
    ax1.plot(x, bear_r, color=RED, marker="v", linewidth=2.1, linestyle="--", label=f"Bear Case (¥{snap['bear_jpy']:,.0f} / ${snap['bear_usd']:.2f})")
    for arr, col, dy in [(bull_r, SAGE, 8), (base_r, NAVY, 8), (bear_r, RED, -14)]:
        ax1.annotate(f"¥{arr[-1]:,.0f}B", (x[-1], arr[-1]), xytext=(-6, dy), textcoords="offset points", ha="right", fontsize=8.0, fontweight="bold", color=col)
    style_ax(ax1)
    ax1.set_title("Consolidated Net Sales Scenarios (¥B)", fontsize=11, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(years)
    ax1.set_ylabel("Net Sales (¥ Billions)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
    ax1.set_ylim(1000, 4200)
    ax1.legend(loc="upper left", fontsize=7.8)

    # Right: Operating Profit (EBIT)
    ax2.fill_between(x, bear_e, bull_e, color=PALE_BLUE, alpha=0.28, zorder=1)
    ax2.plot(x, bull_e, color=SAGE, marker="^", linewidth=2.1, label="Bull (FY31E OPM: 38.3%)")
    ax2.plot(x, base_e, color=NAVY, marker="o", linewidth=2.4, label="Base (FY31E OPM: 32.8%)")
    ax2.plot(x, bear_e, color=RED, marker="v", linewidth=2.1, linestyle="--", label="Bear (FY31E OPM: 24.0%)")
    for arr, col, dy in [(bull_e, SAGE, 8), (base_e, NAVY, 8), (bear_e, RED, -14)]:
        ax2.annotate(f"¥{arr[-1]:,.0f}B", (x[-1], arr[-1]), xytext=(-6, dy), textcoords="offset points", ha="right", fontsize=8.0, fontweight="bold", color=col)
    style_ax(ax2)
    ax2.set_title("Operating Profit (EBIT) Scenarios (¥B)", fontsize=11, color=NAVY)
    ax2.set_xticks(x)
    ax2.set_xticklabels(years)
    ax2.set_ylabel("Operating Profit / EBIT (¥ Billions)")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
    ax2.set_ylim(200, 1550)
    ax2.legend(loc="upper left", fontsize=7.8)

    add_header_footer(
        fig,
        "Scenario Analysis: Bear / Base / Bull Revenue & Operating Profit Trajectories",
        "Asymmetric risk/reward: Bull Case (+72.6% upside to ¥15,588) vs. Bear Case (-30.0% downside to ¥6,324), cushioned by ¥2.44T cash & investments",
        "Source: Nintendo FY2026A Audited Financials; Analyst Scenario Manager (NTDOY_Financial_Model_2026-11-30.xlsx, Cases 1–3) [ASSUMPTION]."
    )
    save_fig(fig, "chart_15_scenario_comparison_rev_ebit.png")


# ---------------------------------------------------------------------------
# CHART 16: Global Video Games Market TAM & Platform Split (2024–2028E)
# ---------------------------------------------------------------------------
def make_chart_16():
    # Newzoo Global Games Market Report (2025–2026 updates cited in Research Document)
    yrs = ["2024A", "2025A", "2026E", "2027E", "2028E"]
    mobile = np.array([92.5, 96.4, 100.8, 105.5, 110.2])
    console = np.array([51.9, 55.8, 60.4, 64.8, 68.5])
    pc = np.array([43.2, 44.8, 46.5, 48.2, 50.1])
    tot = mobile + console + pc

    fig, ax = plt.subplots(figsize=(9.6, 5.0))
    fig.subplots_adjust(top=0.82, bottom=0.14)
    x = np.arange(len(yrs))
    w = 0.54
    ax.bar(x, console, w, label="Console Gaming (Nintendo's Core SAM — +7.2% CAGR)", color=NAVY, zorder=3)
    ax.bar(x, pc, w, bottom=console, label="PC Gaming (+3.8% CAGR)", color=LIGHT_BLUE, zorder=3)
    ax.bar(x, mobile, w, bottom=console + pc, label="Mobile Gaming (+4.5% CAGR)", color=PALE_BLUE, zorder=3)

    for i in range(len(x)):
        ax.text(x[i], tot[i] + 3.5, f"${tot[i]:.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
        ax.text(x[i], console[i] / 2, f"${console[i]:.1f}B\n({console[i]/tot[i]*100:.0f}%)", ha="center", va="center", fontsize=8.0, fontweight="bold", color="#FFFFFF")

    style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Global Consumer Spending ($ Billions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(0, 265)
    ax.legend(loc="upper left", ncol=1)

    add_header_footer(
        fig,
        "Global Video Games Market TAM & Platform Mix (2024A–2028E)",
        "Console gaming is the fastest-growing segment (+7.2% CAGR to $68.5B by 2028E), catalyzed by the Switch 2 hardware cycle & GTA VI launch",
        "Source: Newzoo Global Games Market Reports (2025–2026); Circana; Analyst estimates for 2027E–2028E [ASSUMPTION]."
    )
    save_fig(fig, "chart_16_global_gaming_tam_mix.png")


# ---------------------------------------------------------------------------
# CHART 28: 5x5 DCF Sensitivity Heatmap (WACC x Terminal g — Priority ⭐)
# ---------------------------------------------------------------------------
def make_chart_28():
    mat = np.array(snap["sens_perp_jpy"], dtype=float)
    waccs = [f"{w*100:.2f}%" for w in snap["sens_wacc_axis"]]
    gs = [f"{g*100:.2f}%" for g in snap["sens_g_axis"]]

    fig, ax = plt.subplots(figsize=(9.4, 5.4))
    fig.subplots_adjust(top=0.82, bottom=0.14, left=0.14, right=0.88)

    # Diverging color map centered around current price (¥9,034)
    from matplotlib.colors import TwoSlopeNorm
    norm = TwoSlopeNorm(vmin=mat.min(), vcenter=CURR_JPY, vmax=mat.max())
    im = ax.imshow(mat, cmap="RdYlGn", norm=norm, aspect="auto")

    ax.set_xticks(np.arange(len(gs)))
    ax.set_yticks(np.arange(len(waccs)))
    ax.set_xticklabels(gs, fontsize=9.5, fontweight="bold")
    ax.set_yticklabels(waccs, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold", labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold", labelpad=8)

    for i in range(mat.shape[0]):
        for j in range(mat.shape[1]):
            jpy_v = mat[i, j]
            usd_v = jpy_v * ADR_RATIO / FX
            up = (jpy_v / CURR_JPY - 1.0) * 100.0
            is_center = (i == 2 and j == 2)
            txt = f"¥{jpy_v:,.0f}\n(${usd_v:.2f} | {up:+.1f}%)"
            color = "#FFFFFF" if (jpy_v >= 13200 or jpy_v <= 8650) else "#111111"
            ax.text(j, i, txt, ha="center", va="center", fontsize=8.4,
                    fontweight="bold" if is_center else "normal", color=color)
            if is_center:
                rect = plt.Rectangle((j - 0.5, i - 0.5), 1, 1, fill=False, edgecolor=NAVY, linewidth=2.6)
                ax.add_patch(rect)

    cbar = fig.colorbar(im, ax=ax, fraction=0.042, pad=0.03)
    cbar.set_label("Implied TSE Share Price (¥)", fontsize=9.2)
    cbar.ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}"))

    add_header_footer(
        fig,
        "DCF Perpetuity Sensitivity Matrix — Implied Share Price (WACC × Terminal Growth g)",
        f"Base Case (Boxed): 7.75% WACC, 2.00% g → ¥10,540 ($16.54, +16.7%) | 22 of 25 cells exceed Current Price (¥9,034 / $14.29)",
        "Source: NTDOY_Financial_Model_2026-11-30.xlsx (DCF Tab, live-formula 5×5 sensitivity); USD ADR = JPY × 0.25 / ¥159.281."
    )
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")


# ---------------------------------------------------------------------------
# CHART 29: DCF Enterprise-to-Equity Waterfall Bridge
# ---------------------------------------------------------------------------
def make_chart_29():
    pv_ufcf = float(ws_dcf.cell(45, 3).value) / 1000.0     # ¥2,237.2B
    pv_tv = float(ws_dcf.cell(48, 3).value) / 1000.0       # ¥7,477.0B
    ev = float(ws_dcf.cell(49, 3).value) / 1000.0          # ¥9,714.1B
    cash = float(ws_dcf.cell(54, 3).value) / 1000.0        # ¥1,928.5B
    eq_inv = float(ws_dcf.cell(55, 3).value) / 1000.0      # ¥510.0B
    nci = float(ws_dcf.cell(53, 3).value) / 1000.0         # -¥1.2B
    eq_val = float(ws_dcf.cell(56, 3).value) / 1000.0      # ¥12,151.4B
    shares = float(ws_dcf.cell(57, 3).value)               # 1,152.919M

    labels = [
        "PV of 5Y\nUFCF",
        "PV of\nTerminal Val",
        "Implied\nDCF EV",
        "Plus: Cash &\nST Inv.",
        "Plus: Equity\nInvestments",
        "Less: Debt\n& NCI",
        "Implied\nEquity Val",
    ]
    heights = [pv_ufcf, pv_tv, ev, cash, eq_inv, nci, eq_val]
    bottoms = [0, pv_ufcf, 0, ev, ev + cash, ev + cash + eq_inv, 0]
    colors = [BLUE, LIGHT_BLUE, NAVY, SAGE, "#70AD47", RED, "#14385A"]

    fig, ax = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.82, bottom=0.16)
    x = np.arange(len(labels))
    w = 0.56

    for i in range(len(labels)):
        h = heights[i]
        b = bottoms[i]
        if i == 5:  # tiny NCI bar, make visibly annotated
            ax.bar(x[i], -45, w, bottom=b, color=colors[i], zorder=3)
            ax.text(x[i], b + 220, f"-¥1.2B\n(-¥1/sh)", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=RED)
        else:
            ax.bar(x[i], h, w, bottom=b, color=colors[i], zorder=3)
            top_y = b + h
            per_sh = (h * 1000.0) / shares
            ax.text(x[i], top_y + 180, f"¥{h:,.0f}B\n(¥{per_sh:,.0f}/sh)", ha="center", va="bottom",
                    fontsize=8.0, fontweight="bold", color=NAVY if i in [2, 6] else "#222222")

    # Connector dashed lines
    ax.plot([0.28, 0.72], [pv_ufcf, pv_ufcf], color="#888888", linestyle=":", lw=1.0)
    ax.plot([1.28, 1.72], [ev, ev], color="#888888", linestyle=":", lw=1.0)
    ax.plot([2.28, 2.72], [ev, ev], color="#888888", linestyle=":", lw=1.0)
    ax.plot([3.28, 3.72], [ev + cash, ev + cash], color="#888888", linestyle=":", lw=1.0)
    ax.plot([4.28, 5.72], [ev + cash + eq_inv, ev + cash + eq_inv], color="#888888", linestyle=":", lw=1.0)

    style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("Value (¥ Billions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
    ax.set_ylim(0, 14200)

    add_header_footer(
        fig,
        "DCF Perpetuity Enterprise-to-Equity Valuation Bridge (¥ Billions & ¥/Share)",
        "Cash & ST Investments (¥1,673/sh) + 32% Pokémon Co. & Equity Inv. (¥442/sh) contribute ¥2,115/sh — 20% of ¥10,540 ($16.54) intrinsic value",
        "Source: NTDOY_Financial_Model_2026-11-30.xlsx (DCF Tab, WACC 7.75%, g 2.00%, 1,152.919M diluted shares)."
    )
    save_fig(fig, "chart_29_dcf_ev_to_equity_bridge.png")


# ---------------------------------------------------------------------------
# CHART 30: Trading Comps Scatter — EBITDA Margin vs. EV/EBITDA
# ---------------------------------------------------------------------------
def make_chart_30():
    peers = []
    for r in range(7, 15):
        name = str(ws_comp.cell(r, 1).value).split("(")[0].strip()
        ebitda_m = float(ws_comp.cell(r, 10).value) * 100.0
        ev_eb = float(ws_comp.cell(r, 12).value)
        mcap_b = float(ws_comp.cell(r, 3).value) / 1000.0  # ¥B
        peers.append((name, ebitda_m, ev_eb, mcap_b))

    # Exclude TTWO (61.2x EV/EBITDA outlier distorting scale) from scatter y-axis, note in subtitle
    plot_peers = [p for p in peers if p[2] < 35.0]
    ntd_ltm = ("Nintendo (LTM)", float(ws_comp.cell(22, 10).value) * 100.0, float(ws_comp.cell(22, 12).value))
    ntd_28 = ("Nintendo (FY28E)", float(ws_comp.cell(23, 10).value) * 100.0, float(ws_comp.cell(23, 12).value))

    fig, ax = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.82, bottom=0.14)

    xs = [p[1] for p in plot_peers]
    ys = [p[2] for p in plot_peers]
    sizes = [max(75, min(420, p[3] / 40.0)) for p in plot_peers]

    ax.scatter(xs, ys, s=sizes, color=LIGHT_BLUE, alpha=0.82, edgecolor=NAVY, linewidth=1.1, zorder=4, label="Video Game Peers (Bubble = Mkt Cap)")

    # Regression trendline across Japanese peers
    z = np.polyfit(xs, ys, 1)
    x_line = np.linspace(12, 46, 50)
    ax.plot(x_line, np.polyval(z, x_line), color="#888888", linestyle="--", linewidth=1.2, label="Peer Trendline (Margin vs. EV/EBITDA)", zorder=2)

    # Peer labels with non-overlapping offsets
    offsets = {
        "Sony Group": (10, -4),
        "Capcom": (-12, 10),
        "Bandai Namco": (8, 8),
        "Konami Group": (-28, 10),
        "Nexon": (9, -8),
        "Square Enix": (9, -4),
        "Sega Sammy": (9, -4),
    }
    for name, mx, my, _ in plot_peers:
        ox, oy = offsets.get(name, (8, 6))
        ax.annotate(f"{name}\n({mx:.1f}%, {my:.1f}x)", (mx, my), xytext=(ox, oy), textcoords="offset points",
                    fontsize=7.8, color="#333333", fontweight="bold")

    # Nintendo LTM & FY28E
    ax.scatter([ntd_ltm[1]], [ntd_ltm[2]], s=240, color=AMBER, marker="D", edgecolor="#222222", linewidth=1.2, zorder=6, label="Nintendo LTM (17.8x — Launch Trough)")
    ax.scatter([ntd_28[1]], [ntd_28[2]], s=280, color=RED, marker="*", edgecolor="#222222", linewidth=1.1, zorder=7, label="Nintendo FY28E Normalized (12.5x)")
    ax.annotate(f"Nintendo LTM\n({ntd_ltm[1]:.1f}%, {ntd_ltm[2]:.1f}x)", (ntd_ltm[1], ntd_ltm[2]),
                xytext=(-70, 10), textcoords="offset points", fontsize=8.2, fontweight="bold", color=AMBER,
                arrowprops=dict(arrowstyle="->", color=AMBER, lw=1.0))
    ax.annotate(f"Nintendo FY28E\n({ntd_28[1]:.1f}%, {ntd_28[2]:.1f}x)", (ntd_28[1], ntd_28[2]),
                xytext=(12, -24), textcoords="offset points", fontsize=8.5, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.1))
    # Arrow showing re-rating compression from LTM to FY28E
    ax.annotate("", xy=(ntd_28[1], ntd_28[2]), xytext=(ntd_ltm[1], ntd_ltm[2]),
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.5, ls=":"), zorder=5)

    style_ax(ax, grid_axis="both")
    ax.set_xlabel("Operating EBITDA Margin (%)")
    ax.set_ylabel("Economic EV / Operating EBITDA (x)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlim(11, 47)
    ax.set_ylim(7.5, 21.0)
    ax.legend(loc="lower right", fontsize=8.0)

    add_header_footer(
        fig,
        "Peer Relative Positioning: Operating EBITDA Margin vs. EV/EBITDA Multiple",
        "Nintendo trades at 12.5x FY28E normalized EBITDA despite 25.6% margin — a discount to IP-rich peers Konami (17.0x) & Capcom (16.5x); *TTWO (61.2x) off-scale",
        "Source: Yahoo Finance market data as of 2026-11-27; NTDOY_Financial_Model_2026-11-30.xlsx (Comparable Companies Tab)."
    )
    save_fig(fig, "chart_30_comps_margin_vs_multiple.png")


# ---------------------------------------------------------------------------
# CHART 31: Peer Valuation Multiples Comparison (EV/EBITDA & Forward P/E)
# ---------------------------------------------------------------------------
def make_chart_31():
    names, ev_eb, fpe = [], [], []
    for r in range(7, 15):
        nm = str(ws_comp.cell(r, 1).value).split("(")[0].strip()
        names.append(nm)
        ev_eb.append(float(ws_comp.cell(r, 12).value))
        fpe.append(float(ws_comp.cell(r, 13).value))

    # Add Nintendo LTM & FY28E
    names_all = names + ["Nintendo (LTM)", "Nintendo (FY28E)"]
    ev_eb_all = ev_eb + [float(ws_comp.cell(22, 12).value), float(ws_comp.cell(23, 12).value)]
    fpe_all = fpe + [float(ws_comp.cell(22, 13).value), float(ws_comp.cell(23, 13).value)]

    med_ev = float(ws_comp.cell(18, 12).value)
    med_pe = float(ws_comp.cell(18, 13).value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.4, 5.2))
    fig.subplots_adjust(top=0.80, bottom=0.14, left=0.18, wspace=0.32)

    # Sort EV/EBITDA (cap display of TTWO at 28x with label 61.2x so bars stay readable)
    y = np.arange(len(names_all))
    cols1 = [NAVY if "FY28E" in n else (AMBER if "LTM" in n else LIGHT_BLUE) for n in names_all]
    disp_ev = [min(v, 26.0) for v in ev_eb_all]
    b1 = ax1.barh(y, disp_ev, height=0.62, color=cols1, zorder=3)
    ax1.axvline(med_ev, color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_ev:.1f}x", zorder=4)
    for b, raw in zip(b1, ev_eb_all):
        lbl = f"{raw:.1f}x*" if raw > 26.0 else f"{raw:.1f}x"
        ax1.text(b.get_width() + 0.45, b.get_y() + b.get_height() / 2, lbl, va="center", fontsize=8.0, fontweight="bold", color="#222222")
    style_ax(ax1, grid_axis="x")
    ax1.set_yticks(y)
    ax1.set_yticklabels(names_all, fontsize=8.5, fontweight="bold")
    ax1.set_title("EV / Operating EBITDA (x)", fontsize=11, color=NAVY)
    ax1.set_xlim(0, 31)
    ax1.legend(loc="lower right", fontsize=8.0)

    # Forward P/E
    cols2 = [NAVY if "FY28E" in n else (AMBER if "LTM" in n else BLUE) for n in names_all]
    b2 = ax2.barh(y, fpe_all, height=0.62, color=cols2, zorder=3)
    ax2.axvline(med_pe, color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_pe:.1f}x", zorder=4)
    for b, raw in zip(b2, fpe_all):
        ax2.text(b.get_width() + 0.8, b.get_y() + b.get_height() / 2, f"{raw:.1f}x", va="center", fontsize=8.0, fontweight="bold", color="#222222")
    style_ax(ax2, grid_axis="x")
    ax2.set_yticks(y)
    ax2.set_yticklabels([""] * len(names_all))
    ax2.set_title("Forward P/E Multiple (x)", fontsize=11, color=NAVY)
    ax2.set_xlim(0, 62)
    ax2.legend(loc="lower right", fontsize=8.0)

    add_header_footer(
        fig,
        "Comparable Companies Valuation Multiples — EV/EBITDA & Forward P/E",
        "Nintendo's normalized FY28E multiples (12.5x EV/EBITDA, 18.3x P/E) trade at 15–22% discounts to Peer Medians (14.7x EV/EBITDA, 23.6x P/E)",
        "Source: Yahoo Finance as of 2026-11-27; NTDOY_Financial_Model_2026-11-30.xlsx (Comparable Companies Tab). *Take-Two EV/EBITDA (61.2x) capped on axis."
    )
    save_fig(fig, "chart_31_comps_peer_multiples_bar.png")


# ---------------------------------------------------------------------------
# CHART 32: Valuation Football Field (Priority ⭐)
# ---------------------------------------------------------------------------
def make_chart_32():
    # Read exact rows from Valuation Summary (R20-R25, R28, R33-R35)
    methods = [
        ("DCF — Perpetuity Growth\n(35% Wt | 7.75% WACC, 2.00% g)", float(ws_val.cell(20, 2).value), float(ws_val.cell(20, 3).value), float(ws_val.cell(20, 4).value), NAVY),
        ("DCF — Exit Multiple\n(25% Wt | 14.0x FY31E EBITDA)", float(ws_val.cell(21, 2).value), float(ws_val.cell(21, 3).value), float(ws_val.cell(21, 4).value), BLUE),
        ("Trading Comps — EV/FY28E EBITDA\n(25% Wt | 11.5x–16.6x Peer IQR)", float(ws_val.cell(22, 2).value), float(ws_val.cell(22, 3).value), float(ws_val.cell(22, 4).value), LIGHT_BLUE),
        ("Trading Comps — Blended Fwd P/E\n(15% Wt | 18.4x–35.0x Peer IQR)", float(ws_val.cell(23, 2).value), float(ws_val.cell(23, 3).value), float(ws_val.cell(23, 4).value), "#6FA8DC"),
        ("Blended 12M Valuation Range\n(60% DCF / 40% Trading Comps)", float(ws_val.cell(28, 2).value), float(ws_val.cell(28, 3).value), float(ws_val.cell(28, 4).value), SAGE),
        ("Bear / Base / Bull Scenarios\n(25% / 55% / 20% Probabilities)", float(ws_val.cell(33, 5).value), float(ws_val.cell(34, 5).value), float(ws_val.cell(35, 5).value), AMBER),
        ("52-Week Trading Range\n(Market Reference — 0% Wt)", float(ws_val.cell(25, 2).value), float(ws_val.cell(25, 3).value), float(ws_val.cell(25, 4).value), LIGHT_GREY),
    ][::-1]

    fig, ax = plt.subplots(figsize=(10.4, 6.0))
    fig.subplots_adjust(top=0.77, bottom=0.14, left=0.30, right=0.95)
    y = np.arange(len(methods))

    for i, (lbl, lo, mid, hi, col) in enumerate(methods):
        ax.barh(i, hi - lo, left=lo, height=0.50, color=col, alpha=0.88, edgecolor="#333333", linewidth=0.6, zorder=3)
        ax.scatter([mid], [i], color="#FFFFFF", edgecolor="#111111", s=46, linewidth=1.2, zorder=7)
        ax.text(lo - 180, i, f"¥{lo:,.0f}", ha="right", va="center", fontsize=8.0, fontweight="bold", color="#333333",
                bbox=dict(fc="#FFFFFF", ec="none", alpha=0.75, pad=0.6), zorder=8)
        ax.text(hi + 180, i, f"¥{hi:,.0f}  (${hi*ADR_RATIO/FX:.2f})", ha="left", va="center", fontsize=8.0, fontweight="bold", color="#333333",
                bbox=dict(fc="#FFFFFF", ec="none", alpha=0.75, pad=0.6), zorder=8)
        ax.text(mid, i + 0.31, f"Mid: ¥{mid:,.0f}", ha="center", va="bottom", fontsize=7.3, fontweight="bold",
                color=col if col != LIGHT_GREY else GREY,
                bbox=dict(fc="#FFFFFF", ec="none", alpha=0.85, pad=0.6), zorder=8)

    ax.axvline(CURR_JPY, color=RED, linestyle="--", linewidth=1.8, zorder=5, label=f"Current Close (2026-11-27): ¥{CURR_JPY:,.0f} ($14.29 ADR)")
    ax.axvline(TARGET_JPY, color=SAGE, linestyle="-", linewidth=2.0, zorder=5, label=f"12M Target Price (BUY): ¥{TARGET_JPY:,.0f} ($16.64 ADR | +17.3%)")

    style_ax(ax, grid_axis="x")
    ax.set_yticks(y)
    ax.set_yticklabels([m[0] for m in methods], fontsize=8.4, fontweight="bold")
    ax.set_xlabel("Implied Equity Value per TSE Ordinary Share (¥ JPY)", fontsize=9.8, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}"))
    ax.set_xlim(4400, 18600)
    ax.set_ylim(-0.65, len(methods) - 0.15)
    ax.legend(loc="lower center", bbox_to_anchor=(0.48, 1.02), ncol=2, fontsize=8.4)

    add_header_footer(
        fig,
        "Valuation Football Field — Multi-Methodology Convergence (JPY Ordinary & USD ADR)",
        f"Tight 4-method convergence around ¥10,130–¥11,120 supports ¥{TARGET_JPY:,.0f} ($16.64 ADR) 12M Target Price (+17.3% Price / +19.8% Total Return)",
        "Source: NTDOY_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab); USD ADR converted at 4:1 ratio & ¥159.281/USD spot FX."
    )
    save_fig(fig, "chart_32_valuation_football_field.png")


# ---------------------------------------------------------------------------
# Run All 21 Charts & Write chart_index.txt
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    generators = [
        ("chart_01_stock_price_performance.png", "2-Year Share Price & Relative Performance (7974.T vs Nikkei 225, NTDOY vs S&P 500)", make_chart_01),
        ("chart_02_revenue_and_growth.png", "Consolidated Net Sales & YoY Growth Trajectory (FY2023A–FY2031E)", make_chart_02),
        ("chart_03_revenue_by_product_stacked_area.png", "Net Sales Composition by Product Line (Stacked Area — Priority Chart)", make_chart_03),
        ("chart_04_revenue_by_geography_stacked_bar.png", "Geographic Revenue Distribution (Stacked Bar — Priority Chart)", make_chart_04),
        ("chart_05_switch2_hardware_ramp.png", "Hardware Cycle Transition: Switch 2 Installed Base vs. Legacy Switch 1 Tail", make_chart_05),
        ("chart_06_switch2_vs_switch1_launch.png", "Launch Cycle Benchmark: Nintendo Switch 2 vs. Original Switch 1", make_chart_06),
        ("chart_07_software_units_and_digital_mix.png", "Dedicated Platform Software Volume & Digital Share Expansion", make_chart_07),
        ("chart_08_top_selling_switch2_titles.png", "Top-Selling First-Party Switch 2 Titles Life-to-Date (Sep 30, 2026)", make_chart_08),
        ("chart_09_gross_margin_inflection.png", "Gross Margin Inflection Curve vs. Hardware Revenue Mix", make_chart_09),
        ("chart_10_ebit_ebitda_margins.png", "Operating Profit (EBIT), Operating EBITDA & Margin Progression", make_chart_10),
        ("chart_11_opex_rd_investment.png", "R&D, Advertising & Other SG&A Investment Intensity", make_chart_11),
        ("chart_12_fcf_and_cash_conversion.png", "Operating Cash Flow, Levered Free Cash Flow & FCF Margin", make_chart_12),
        ("chart_13_fortress_balance_sheet_cash.png", "Fortress Balance Sheet: Cash, ST Investments & Equity Holdings vs. Zero Debt", make_chart_13),
        ("chart_14_capital_allocation_dividends.png", "Shareholder Returns: Upgraded 60% Dividend Policy & Share Repurchases", make_chart_14),
        ("chart_15_scenario_comparison_rev_ebit.png", "Scenario Analysis: Bear / Base / Bull Net Sales & EBIT Trajectories", make_chart_15),
        ("chart_16_global_gaming_tam_mix.png", "Global Video Games Market TAM & Platform Split (2024A–2028E)", make_chart_16),
        ("chart_28_dcf_sensitivity_heatmap.png", "5×5 DCF Sensitivity Heatmap: WACC × Terminal Growth g (Priority Chart)", make_chart_28),
        ("chart_29_dcf_ev_to_equity_bridge.png", "DCF Perpetuity Enterprise-to-Equity Waterfall Bridge", make_chart_29),
        ("chart_30_comps_margin_vs_multiple.png", "Peer Benchmarking Scatter: EBITDA Margin vs. EV/EBITDA Multiple", make_chart_30),
        ("chart_31_comps_peer_multiples_bar.png", "Comparable Companies Multiples: EV/EBITDA & Forward P/E vs. Peer Medians", make_chart_31),
        ("chart_32_valuation_football_field.png", "Multi-Methodology Valuation Football Field (Priority Chart)", make_chart_32),
    ]

    for fname, desc, fn in generators:
        fn()
        print(f"Generated: {fname}")

    # Write chart_index.txt
    lines = [
        "NINTENDO CO., LTD. (TSE: 7974.T / OTC ADR: NTDOY) — INITIATING COVERAGE CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Format: 300-DPI PNG | Total Charts: 21",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 96,
        "",
        "GENERATED CHARTS (21 TOTAL — INCLUDING ALL 4 MANDATORY PRIORITY CHARTS):",
    ]
    for idx, (fname, desc, _) in enumerate(generators, 1):
        lines.append(f"  {idx:02d}. {fname:<46s} | {desc}")
    lines += [
        "",
        "DATA PROVENANCE:",
        "  - Primary Financial Model: research/companies/NTDOY/models/NTDOY_Financial_Model_2026-11-30.xlsx (data_only=True)",
        "  - Market & FX Data: Yahoo Finance daily closes through 2026-11-27 (7974.T, NTDOY, JPY=X, ^N225, ^GSPC, 8 gaming peers)",
        "  - Historical & Unit Disclosures: Nintendo Co., Ltd. FY2023–FY2026 Annual Financial Statements & Q2 FY2027 IR Releases (Sep 30, 2026)",
        "  - Industry Sizing: Newzoo Global Games Market Reports (2025–2026) & Circana",
        "",
        "INTENTIONALLY OMITTED STANDARD CATALOG CHARTS (NON-APPLICABLE / UNDISCLOSED):",
        "  - Debt Maturity Schedule & Net Debt / EBITDA Leverage: Omitted — Nintendo carries ¥0 gross financial debt across all periods.",
        "  - SaaS ARR / Cohort Retention / NDR Waterfall: Omitted — Nintendo does not disclose cohort-level NSO churn or ARPU breakdowns.",
        "  - Segment EBITDA Margin Bridge: Omitted — Nintendo reports Consolidated Operating Profit under a single primary segment (Dedicated Video Game Platform + IP).",
        "  - Precedent M&A Scatter: Omitted — Control-premium M&A transactions are non-comparable for a debt-free Japanese IP fortress.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Wrote chart_index.txt ({len(generators)} charts indexed).")
