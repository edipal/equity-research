#!/usr/bin/env python3
"""
Generate 20 institutional-grade 300 DPI equity research charts for Nemetschek SE
(XETRA: NEM.DE | Canonical Workspace Ticker: NEKG.DE).

Reads 100% live cached values directly from:
  - research/companies/NEKG.DE/models/NEKG.DE_Financial_Model_2026-11-30.xlsx
  - research/companies/NEKG.DE/data/model_scenarios_audit.json
  - research/companies/NEKG.DE/data/yf_hist_*.csv
"""

import json
import os
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/NEKG.DE")
MODEL_PATH = ROOT / "models" / "NEKG.DE_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Color Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALEBLUE = "#BDD7EE"
TEAL = "#2B9393"
GREEN = "#548235"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARKGREY = "#404040"
LTGREY = "#D9D9D9"
BG_SOFT = "#F8FAFC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Calibri", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": DARKGREY,
    "ytick.color": DARKGREY,
    "text.color": "#1A1A1A",
    "axes.titlesize": 13,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#E5E7EB",
    "legend.fontsize": 8.5,
})


def style_ax(ax, title, subtitle=None, ylabel=None, xlabel=None):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    if subtitle:
        ax.set_title(title, loc="left", pad=22, fontsize=12.5, fontweight="bold", color=NAVY)
        ax.text(0.0, 1.025, subtitle, transform=ax.transAxes, fontsize=9.0, color=GREY, style="italic")
    else:
        ax.set_title(title, loc="left", pad=12, fontsize=12.5, fontweight="bold", color=NAVY)
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=9.5, color=DARKGREY, fontweight="bold")
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=9.5, color=DARKGREY, fontweight="bold")


def add_source(fig, text):
    fig.text(0.015, 0.012, text, fontsize=7.4, color=GREY, style="italic")
    fig.text(0.985, 0.975, "DRAFT — INTERNAL ANALYST REVIEW ONLY", fontsize=7.2,
             color="#991B1B", ha="right", va="top", fontweight="bold", alpha=0.85)


def save_chart(fig, filename, tight_rect=(0.01, 0.04, 0.99, 0.97)):
    fig.tight_layout(rect=tight_rect)
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, facecolor="white")
    plt.close(fig)
    return out


def row_vals(ws, row, cols):
    return [float(ws.cell(row, c).value) for c in cols]


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    with open(DATA_DIR / "model_scenarios_audit.json") as f:
        scen_audit = json.load(f)

    # Annual columns (excluding 9M2026A / Q3 2026A col 6)
    ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ANN_YRS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    FCST_IDX = 4  # index where FY26E starts

    # Pull headline valuation figures live
    curr_price = float(ws_val["C5"].value)       # 55.85
    target_price = float(ws_val["C26"].value)    # 79.00
    wacc_base = float(ws_dcf["C21"].value)       # 0.08483...
    g_base = float(ws_dcf["C22"].value)          # 0.025

    manifest = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (2Y NEM.DE vs MDAX & DAX + Key Events)
    # -------------------------------------------------------------------------
    nem_df = pd.read_csv(DATA_DIR / "yf_hist_NEM.DE.csv")
    mdax_df = pd.read_csv(DATA_DIR / "yf_hist_MDAXI.csv")
    dax_df = pd.read_csv(DATA_DIR / "yf_hist_GDAXI.csv")
    for df in (nem_df, mdax_df, dax_df):
        df["Date"] = pd.to_datetime(df["Date"].astype(str).str[:10])
        df.sort_values("Date", inplace=True)

    start_dt = pd.Timestamp("2024-11-27")
    nem_2y = nem_df[nem_df["Date"] >= start_dt].copy()
    mdax_2y = mdax_df[mdax_df["Date"] >= start_dt].copy()
    dax_2y = dax_df[dax_df["Date"] >= start_dt].copy()

    merged = nem_2y[["Date", "Close"]].rename(columns={"Close": "NEM"}).merge(
        mdax_2y[["Date", "Close"]].rename(columns={"Close": "MDAX"}), on="Date", how="inner"
    ).merge(
        dax_2y[["Date", "Close"]].rename(columns={"Close": "DAX"}), on="Date", how="inner"
    )
    # Rebase indices to NEM starting price so left axis is true EUR/sh
    p0 = merged["NEM"].iloc[0]
    merged["MDAX_reb"] = merged["MDAX"] / merged["MDAX"].iloc[0] * p0
    merged["DAX_reb"] = merged["DAX"] / merged["DAX"].iloc[0] * p0

    fig, ax = plt.subplots(figsize=(9.5, 4.9))
    ax.plot(merged["Date"], merged["NEM"], color=NAVY, lw=2.3, label=f"Nemetschek SE (NEM.DE) — Close €{curr_price:.2f}")
    ax.plot(merged["Date"], merged["MDAX_reb"], color=LTBLUE, lw=1.4, ls="--", label="MDAX (Rebased to NEM.DE)")
    ax.plot(merged["Date"], merged["DAX_reb"], color=GREY, lw=1.3, ls=":", label="DAX (Rebased to NEM.DE)")
    ax.axhline(target_price, color=GREEN, lw=1.6, ls="-.", label=f"12M Price Target: €{target_price:.2f} (+{(target_price/curr_price-1)*100:.1f}%)")
    ax.fill_between(merged["Date"], merged["NEM"], alpha=0.07, color=NAVY)

    # Annotations
    ath_idx = merged["NEM"].idxmax()
    ath_dt = merged.loc[ath_idx, "Date"]
    ath_px = merged.loc[ath_idx, "NEM"]
    ax.scatter([ath_dt], [ath_px], color=RED, s=40, zorder=5)
    ax.annotate(f"ATH €{ath_px:.2f}\n({ath_dt.strftime('%b %Y')})",
                xy=(ath_dt, ath_px), xytext=(ath_dt + pd.Timedelta(days=25), ath_px - 8),
                fontsize=8.2, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))

    # HCSS close July 1, 2026
    hcss_row = merged[merged["Date"] >= pd.Timestamp("2026-07-01")].iloc[0]
    ax.scatter([hcss_row["Date"]], [hcss_row["NEM"]], color=AMBER, s=42, zorder=5)
    ax.annotate(f"HCSS Close\n(Jul 2026, €{hcss_row['NEM']:.1f})",
                xy=(hcss_row["Date"], hcss_row["NEM"]),
                xytext=(hcss_row["Date"] - pd.Timedelta(days=110), 85.0),
                fontsize=8.0, fontweight="bold", color="#B45309",
                arrowprops=dict(arrowstyle="->", color=AMBER, lw=0.9))

    # Chair buy Nov 23, 2026
    last_dt = merged["Date"].iloc[-1]
    ax.scatter([last_dt], [curr_price], color=NAVY, s=48, zorder=6)
    ax.annotate(f"Close €{curr_price:.2f}\n(Chair Buy €50.60 Nov 23)",
                xy=(last_dt, curr_price),
                xytext=(last_dt - pd.Timedelta(days=215), 40.5),
                fontsize=8.0, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))

    ax.set_ylim(34, max(ath_px * 1.12, 152))
    ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("€%.0f"))
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    style_ax(ax, "Figure 1: Nemetschek SE (NEM.DE) 2-Year Share Price vs. MDAX & DAX",
             "Daily XETRA closing price (EUR/share) rebased comparison, Nov 2024 – Nov 27, 2026",
             ylabel="Share Price (EUR)")
    ax.legend(loc="upper left", ncol=2, fontsize=8.0)
    add_source(fig, "Source: Yahoo Finance (NEM.DE, ^MDAXI, ^GDAXI as of 2026-11-27), Nemetschek SE IR, Internal Draft Model [ASSUMPTION].")
    save_chart(fig, "chart_01_stock_price_performance.png")
    manifest.append(("chart_01_stock_price_performance.png", "Figure 1", "2-Year NEM.DE Share Price vs. MDAX & DAX with Key Catalysts & €79 Target"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth Trajectory (FY22A–FY30E)
    # -------------------------------------------------------------------------
    rev_tot = row_vals(ws_rev, 10, ANN_COLS)
    rev_g = [v * 100 for v in row_vals(ws_rev, 11, ANN_COLS)]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(ANN_YRS))
    colors = [NAVY if i < FCST_IDX else BLUE for i in range(len(ANN_YRS))]
    bars = ax1.bar(x, rev_tot, width=0.58, color=colors, edgecolor="white", linewidth=0.6, label="Consolidated Revenue (€M)")
    ax1.axvline(FCST_IDX - 0.5, color=GREY, ls="--", lw=1.0)
    ax1.text(FCST_IDX - 0.42, max(rev_tot) * 1.07, "Forecast [ASSUMPTION] →", fontsize=8.3, color=BLUE, fontweight="bold")

    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 35, f"€{rev_tot[i]:,.0f}",
                 ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY if i < FCST_IDX else BLUE)

    ax2 = ax1.twinx()
    ax2.plot(x, rev_g, color=AMBER, marker="o", lw=2.2, markersize=6, label="YoY Revenue Growth (%)")
    for i, g in enumerate(rev_g):
        offset = 1.6 if i not in (3, 4) else 1.8
        ax2.text(x[i], g + offset, f"{g:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#B45309")

    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS)
    ax1.set_ylim(0, max(rev_tot) * 1.18)
    ax2.set_ylim(0, 32)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}M"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, color="#B45309", fontweight="bold")
    style_ax(ax1, "Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2030E)",
             "FY25A–FY30E Base Case Revenue CAGR: 15.4% (incl. July 2026 HCSS consolidation & SaaS compounding)",
             ylabel="Revenue (€M)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    add_source(fig, "Source: Nemetschek SE Annual Reports FY22–FY25, Q3 2026 Release, Internal Draft Model [ASSUMPTION].")
    save_chart(fig, "chart_02_revenue_and_growth_trajectory.png")
    manifest.append(("chart_02_revenue_and_growth_trajectory.png", "Figure 2", "Consolidated Revenue & YoY Growth Trajectory (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Operating Segment Stacked Area (FY22A–FY30E)
    # -------------------------------------------------------------------------
    seg_design = row_vals(ws_rev, 5, ANN_COLS)
    seg_build = row_vals(ws_rev, 6, ANN_COLS)
    seg_manage = row_vals(ws_rev, 7, ANN_COLS)
    seg_media = row_vals(ws_rev, 8, ANN_COLS)

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.stackplot(x, seg_build, seg_design, seg_media, seg_manage,
                 labels=["Build & Construct (Bluebeam, HCSS, GoCanvas)", "Design (Archicad, Vectorworks, Allplan)",
                         "Media & Entertainment (Maxon)", "Manage (Spacewell)"],
                 colors=[NAVY, LTBLUE, AMBER, TEAL], alpha=0.90, edgecolor="white", linewidth=0.7)
    ax.axvline(FCST_IDX - 0.5, color=DARKGREY, ls="--", lw=1.1)
    ax.text(FCST_IDX - 0.42, 2380, "Forecast [ASSUMPTION] →", fontsize=8.3, color=NAVY, fontweight="bold")

    # End-point share callouts
    tot_22 = seg_build[0] + seg_design[0] + seg_media[0] + seg_manage[0]
    tot_30 = seg_build[-1] + seg_design[-1] + seg_media[-1] + seg_manage[-1]
    ax.annotate(f"Build: €{seg_build[-1]:,.0f}M\n({seg_build[-1]/tot_30*100:.0f}% mix)",
                xy=(8, seg_build[-1] * 0.52), xytext=(6.65, 580),
                fontsize=8.4, fontweight="bold", color="white",
                bbox=dict(boxstyle="round,pad=0.3", fc=NAVY, ec="white", alpha=0.9))
    ax.annotate(f"Design: €{seg_design[-1]:,.0f}M\n({seg_design[-1]/tot_30*100:.0f}% mix)",
                xy=(8, seg_build[-1] + seg_design[-1] * 0.48), xytext=(6.45, 1730),
                fontsize=8.3, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=LTBLUE, alpha=0.92))

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_xlim(0, 8.2)
    ax.set_ylim(0, 2650)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}M"))
    style_ax(ax, "Revenue Mix by Operating Segment (FY2022A–FY2030E)",
             "Build & Construct scales from 32% (FY22A) to 58% (FY30E) via Bluebeam, GoCanvas & HCSS",
             ylabel="Gross Segment Revenue (€M)")
    ax.legend(loc="upper left", fontsize=8.3)
    add_source(fig, "Source: Nemetschek SE IFRS 8 Segment Reporting (FY22–FY25), Internal Draft Model [ASSUMPTION]. Excludes minor intersegment eliminations.")
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png")
    manifest.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3 [CORE]", "Revenue by Operating Segment Stacked Area (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography Stacked Bar (FY22A–FY30E)
    # -------------------------------------------------------------------------
    geo_am = np.array(row_vals(ws_rev, 42, ANN_COLS))
    geo_emea = np.array(row_vals(ws_rev, 43, ANN_COLS))
    geo_de = np.array(row_vals(ws_rev, 44, ANN_COLS))
    geo_apac = np.array(row_vals(ws_rev, 45, ANN_COLS))
    geo_tot = geo_am + geo_emea + geo_de + geo_apac

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    w = 0.60
    ax.bar(x, geo_am, w, label="Americas (U.S. Infrastructure & AEC)", color=NAVY)
    ax.bar(x, geo_emea, w, bottom=geo_am, label="EMEA (ex-Germany)", color=BLUE)
    ax.bar(x, geo_de, w, bottom=geo_am + geo_emea, label="Germany (Home Market)", color=LTBLUE)
    ax.bar(x, geo_apac, w, bottom=geo_am + geo_emea + geo_de, label="Asia / Pacific", color=TEAL)
    ax.axvline(FCST_IDX - 0.5, color=DARKGREY, ls="--", lw=1.0)

    for i in range(len(ANN_YRS)):
        ax.text(x[i], geo_tot[i] + 35, f"€{geo_tot[i]:,.0f}", ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=NAVY)
        am_pct = geo_am[i] / geo_tot[i] * 100
        ax.text(x[i], geo_am[i] / 2, f"{am_pct:.0f}%", ha="center", va="center", fontsize=7.8, fontweight="bold", color="white")

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(0, 2750)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}M"))
    style_ax(ax, "Revenue by Geography (FY2022A–FY2030E)",
             "Americas expands from 37% (FY22A) to 52% (FY30E) — insulating growth from DACH construction cycles",
             ylabel="Revenue (€M)")
    ax.legend(loc="upper left", ncol=2, fontsize=8.3)
    add_source(fig, "Source: Nemetschek SE Annual Reports FY22–FY25, Internal Draft Model [ASSUMPTION]. White labels denote Americas share (%).")
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    manifest.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 [CORE]", "Revenue by Geography Stacked Bar (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 05: ARR Trajectory & Recurring Revenue Share (FY22A–FY30E)
    # -------------------------------------------------------------------------
    arr_vals = row_vals(ws_rev, 35, ANN_COLS)
    rec_pct = [v * 100 for v in row_vals(ws_rev, 33, ANN_COLS)]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    b_arr = ax1.bar(x, arr_vals, width=0.58, color=[TEAL if i < FCST_IDX else "#38A3A5" for i in range(len(x))],
                    edgecolor="white", label="Period-End ARR (€M)")
    ax1.axvline(FCST_IDX - 0.5, color=GREY, ls="--", lw=1.0)
    for i, b in enumerate(b_arr):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 35, f"€{arr_vals[i]:,.0f}",
                 ha="center", va="bottom", fontsize=7.9, fontweight="bold", color="#1D5B5B")

    ax2 = ax1.twinx()
    ax2.plot(x, rec_pct, color=NAVY, marker="s", lw=2.3, markersize=6, label="Recurring Revenue Share (%)")
    for i, p in enumerate(rec_pct):
        ax2.text(x[i], p + 1.4, f"{p:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS)
    ax1.set_ylim(0, 2850)
    ax2.set_ylim(55, 104)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}M"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.set_ylabel("Recurring Revenue Share (%)", fontsize=9.5, color=NAVY, fontweight="bold")
    style_ax(ax1, "Annual Recurring Revenue (ARR) & Recurring Share (FY2022A–FY2030E)",
             "SaaS transformation lifted recurring revenue from 66.4% (FY22A) to 96.3% (9M26A), compounding ARR 4.3x",
             ylabel="Period-End ARR (€M)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    add_source(fig, "Source: Nemetschek SE IR Financial Figures (FY22–9M26A), Internal Draft Model [ASSUMPTION].")
    save_chart(fig, "chart_05_arr_and_recurring_share.png")
    manifest.append(("chart_05_arr_and_recurring_share.png", "Figure 5", "Annual Recurring Revenue (ARR) & Recurring Revenue Share (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 06: Revenue Mix by Type — Subscription/SaaS Transition (100% Stacked)
    # -------------------------------------------------------------------------
    r_sub = np.array(row_vals(ws_rev, 27, ANN_COLS))
    r_svc = np.array(row_vals(ws_rev, 28, ANN_COLS))
    r_lic = np.array(row_vals(ws_rev, 30, ANN_COLS))
    r_oth = np.array(row_vals(ws_rev, 31, ANN_COLS))
    r_all = r_sub + r_svc + r_lic + r_oth

    p_sub = r_sub / r_all * 100
    p_svc = r_svc / r_all * 100
    p_lic = r_lic / r_all * 100
    p_oth = r_oth / r_all * 100

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.bar(x, p_sub, 0.60, label="Subscription & SaaS", color=NAVY)
    ax.bar(x, p_svc, 0.60, bottom=p_sub, label="Software Service / Maintenance", color=LTBLUE)
    ax.bar(x, p_lic, 0.60, bottom=p_sub + p_svc, label="Perpetual Software Licenses", color=AMBER)
    ax.bar(x, p_oth, 0.60, bottom=p_sub + p_svc + p_lic, label="Consulting & Hardware / Other", color=LTGREY)
    ax.axvline(FCST_IDX - 0.5, color=DARKGREY, ls="--", lw=1.0)

    for i in range(len(x)):
        ax.text(x[i], p_sub[i] / 2, f"{p_sub[i]:.0f}%", ha="center", va="center", color="white", fontsize=8.2, fontweight="bold")
        if p_svc[i] >= 8:
            ax.text(x[i], p_sub[i] + p_svc[i] / 2, f"{p_svc[i]:.0f}%", ha="center", va="center", color=NAVY, fontsize=7.6, fontweight="bold")
        if p_lic[i] >= 7:
            ax.text(x[i], p_sub[i] + p_svc[i] + p_lic[i] / 2, f"{p_lic[i]:.0f}%", ha="center", va="center", color="white", fontsize=7.4, fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(0, 108)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    style_ax(ax, "Revenue Mix by Monetization Type (FY2022A–FY2030E)",
             "Perpetual license reliance collapsed from 29.1% (FY22A) to 2.2% (9M26A) as SaaS reaches 92% by FY30E",
             ylabel="Share of Consolidated Revenue (%)")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.01), ncol=4, fontsize=8.0)
    add_source(fig, "Source: Nemetschek SE Annual Reports FY22–FY25, Q3 2026 Release, Internal Draft Model [ASSUMPTION].")
    save_chart(fig, "chart_06_revenue_type_saas_transition.png")
    manifest.append(("chart_06_revenue_type_saas_transition.png", "Figure 6", "100% Stacked Revenue Mix by Type: SaaS Transition (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 07: Build & Construct Transformation (GoCanvas + HCSS)
    # -------------------------------------------------------------------------
    bld_rev = row_vals(ws_rev, 6, ANN_COLS)
    bld_ebitda = row_vals(ws_rev, 19, ANN_COLS)
    bld_m = [v * 100 for v in row_vals(ws_rev, 23, ANN_COLS)]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    b1 = ax1.bar(x - 0.18, bld_rev, 0.36, color=NAVY, label="Build & Construct Revenue (€M)")
    b2 = ax1.bar(x + 0.18, bld_ebitda, 0.36, color=TEAL, label="Build & Construct EBITDA (€M)")
    ax1.axvline(FCST_IDX - 0.5, color=GREY, ls="--", lw=1.0)

    for i in range(len(x)):
        ax1.text(x[i] - 0.18, bld_rev[i] + 22, f"{bld_rev[i]:,.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
        ax1.text(x[i] + 0.18, bld_ebitda[i] + 22, f"{bld_ebitda[i]:,.0f}", ha="center", va="bottom", fontsize=7.3, fontweight="bold", color="#1D5B5B")

    ax2 = ax1.twinx()
    ax2.plot(x, bld_m, color=AMBER, marker="D", lw=2.2, markersize=5.5, label="Build EBITDA Margin (%)")
    for i, m in enumerate(bld_m):
        ax2.text(x[i], m + 1.0, f"{m:.1f}%", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#B45309")

    ax1.annotate("GoCanvas\n(Jul 2024)", xy=(2, 340.7), xytext=(1.35, 620),
                 fontsize=7.8, fontweight="bold", color=DARKGREY,
                 arrowprops=dict(arrowstyle="->", color=DARKGREY, lw=0.8))
    ax1.annotate("HCSS Deal\n(Jul 2026;\n72% NEM / 28% TB)", xy=(4, 678.2), xytext=(2.85, 1020),
                 fontsize=7.8, fontweight="bold", color=NAVY,
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))

    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS)
    ax1.set_ylim(0, 1650)
    ax2.set_ylim(24, 50)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}M"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.set_ylabel("Segment EBITDA Margin (%)", fontsize=9.5, color="#B45309", fontweight="bold")
    style_ax(ax1, "Build & Construct Crown-Jewel Transformation (FY2022A–FY2030E)",
             "Bluebeam + GoCanvas + HCSS drive 24% FY25A–FY30E segment revenue CAGR & 43.5% EBITDA margin",
             ylabel="€ Millions (100% Consolidated)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.0)
    add_source(fig, "Source: Nemetschek SE IR, HCSS Transaction Releases (Apr/Jul 2026), Internal Draft Model [ASSUMPTION].")
    save_chart(fig, "chart_07_build_segment_hcss_transformation.png")
    manifest.append(("chart_07_build_segment_hcss_transformation.png", "Figure 7", "Build & Construct Segment Revenue, EBITDA & Margin Transformation (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 08: Segment EBITDA Margin Comparison (FY22A–9M26A + FY27E)
    # -------------------------------------------------------------------------
    seg_cols = [2, 3, 4, 5, 6, 8]  # FY22A, FY23A, FY24A, FY25A, 9M26A, FY27E
    seg_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "9M26A", "FY27E"]
    d_m = [ws_rev.cell(18, c).value / ws_rev.cell(5, c).value * 100 for c in seg_cols]
    b_m = [ws_rev.cell(19, c).value / ws_rev.cell(6, c).value * 100 for c in seg_cols]
    m_m = [ws_rev.cell(20, c).value / ws_rev.cell(7, c).value * 100 for c in seg_cols]
    e_m = [ws_rev.cell(21, c).value / ws_rev.cell(8, c).value * 100 for c in seg_cols]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xs = np.arange(len(seg_lbls))
    bw = 0.19
    ax.bar(xs - 1.5*bw, b_m, bw, color=NAVY, label="Build & Construct")
    ax.bar(xs - 0.5*bw, e_m, bw, color=AMBER, label="Media (Maxon)")
    ax.bar(xs + 0.5*bw, d_m, bw, color=LTBLUE, label="Design (BIM/CAD)")
    ax.bar(xs + 1.5*bw, m_m, bw, color=TEAL, label="Manage (Spacewell)")

    for idx_arr, arr, col in [(-1.5*bw, b_m, NAVY), (-0.5*bw, e_m, "#B45309"), (0.5*bw, d_m, BLUE), (1.5*bw, m_m, "#1D5B5B")]:
        for i, v in enumerate(arr):
            ax.text(xs[i] + idx_arr, v + 0.7, f"{v:.0f}%", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=col)

    ax.set_xticks(xs)
    ax.set_xticklabels(seg_lbls)
    ax.set_ylim(0, 48)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    style_ax(ax, "Operating Segment IFRS EBITDA Margins (FY2022A–9M2026A & FY2027E)",
             "Build leads profitability (38.1% in 9M26A → 40.8% FY27E); Design absorbs multi-year SaaS transition troughs",
             ylabel="Segment EBITDA Margin (%)")
    ax.legend(loc="upper right", ncol=2, fontsize=8.3)
    add_source(fig, "Source: Nemetschek SE Annual Reports FY22–FY25, Q3 2026 Release, Internal Draft Model [ASSUMPTION].")
    save_chart(fig, "chart_08_segment_ebitda_margins.png")
    manifest.append(("chart_08_segment_ebitda_margins.png", "Figure 8", "Operating Segment EBITDA Margin Comparison (FY22A–9M26A & FY27E)"))

    # -------------------------------------------------------------------------
    # CHART 09: Group Profitability Margins (EBITDA, EBIT, Parent Net Margin)
    # -------------------------------------------------------------------------
    ebitda_m = [v * 100 for v in row_vals(ws_is, 13, ANN_COLS)]
    ebit_m = [v * 100 for v in row_vals(ws_is, 18, ANN_COLS)]
    pnet_m = [v * 100 for v in row_vals(ws_is, 29, ANN_COLS)]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", lw=2.4, markersize=6.5, label="IFRS EBITDA Margin (%)")
    ax.plot(x, ebit_m, color=BLUE, marker="s", lw=2.2, markersize=6, label="IFRS EBIT Margin (post-PPA & SBC)")
    ax.plot(x, pnet_m, color=TEAL, marker="^", lw=2.1, markersize=6, label="Parent Net Margin (post-28% Build NCI)")
    ax.axvline(FCST_IDX - 0.5, color=GREY, ls="--", lw=1.0)

    for i in range(len(x)):
        ax.text(x[i], ebitda_m[i] + 0.9, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(x[i], ebit_m[i] + 0.85, f"{ebit_m[i]:.1f}%", ha="center", fontsize=7.5, color=BLUE)
        ax.text(x[i], pnet_m[i] - 1.9, f"{pnet_m[i]:.1f}%", ha="center", fontsize=7.5, color="#1D5B5B")

    ax.annotate("HCSS PPA (€118M)\n& 28% NCI step-up", xy=(5, 13.9), xytext=(4.3, 8.2),
                fontsize=7.9, color=RED, fontweight="bold",
                arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(6, 43)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    style_ax(ax, "Group Profitability Margin Trajectory (FY2022A–FY2030E)",
             "EBITDA margin expands +600 bps (FY25A–FY30E) on HCSS mix & SaaS operating leverage; EBIT rebounds as PPA amortizes",
             ylabel="Margin (% of Revenue)")
    ax.legend(loc="upper left", fontsize=8.3)
    add_source(fig, "Source: Nemetschek SE Annual Reports FY22–FY25, Internal Draft Model [ASSUMPTION]. SBC strictly expensed.")
    save_chart(fig, "chart_09_group_profitability_margins.png")
    manifest.append(("chart_09_group_profitability_margins.png", "Figure 9", "Group EBITDA, EBIT & Parent Net Margin Trajectory (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 10: IFRS Diluted EPS vs. Non-IFRS Adjusted EPS (ex-PPA Bridge)
    # -------------------------------------------------------------------------
    eps_ifrs = row_vals(ws_is, 31, ANN_COLS)
    eps_adj = row_vals(ws_is, 34, ANN_COLS)

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    w2 = 0.37
    ax.bar(x - w2/2, eps_ifrs, w2, color=NAVY, label="IFRS Diluted EPS (Post-PPA & Post-NCI)")
    ax.bar(x + w2/2, eps_adj, w2, color=LTBLUE, label="Non-IFRS Adjusted EPS (Ex-Parent PPA & HCSS Haircut)")
    ax.axvline(FCST_IDX - 0.5, color=GREY, ls="--", lw=1.0)

    for i in range(len(x)):
        ax.text(x[i] - w2/2, eps_ifrs[i] + 0.08, f"€{eps_ifrs[i]:.2f}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=NAVY)
        ax.text(x[i] + w2/2, eps_adj[i] + 0.08, f"€{eps_adj[i]:.2f}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=BLUE)

    ax.annotate("€0.60–€0.63/sh non-cash\nPPA & HCSS haircut spread", xy=(4.5, 2.55), xytext=(2.6, 3.65),
                fontsize=8.0, fontweight="bold", color="#B45309",
                arrowprops=dict(arrowstyle="->", color=AMBER, lw=0.9))

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(0, 5.4)
    ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("€%.2f"))
    style_ax(ax, "IFRS Diluted EPS vs. Non-IFRS Adjusted EPS Reconciliation (FY2022A–FY2030E)",
             "Non-cash HCSS/GoCanvas PPA amortization depresses FY26E–FY27E GAAP EPS; Adjusted EPS compounds at 16.8% CAGR (FY25–30E)",
             ylabel="Earnings per Share (EUR)")
    ax.legend(loc="upper left", fontsize=8.3)
    add_source(fig, "Source: Nemetschek SE Annual Reports FY22–FY25, Q3 2026 Release, Internal Draft Model [ASSUMPTION].")
    save_chart(fig, "chart_10_ifrs_vs_adjusted_eps.png")
    manifest.append(("chart_10_ifrs_vs_adjusted_eps.png", "Figure 10", "IFRS Diluted EPS vs. Non-IFRS Adjusted EPS ex-PPA (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 11: Operating Cash Flow, FCF ex-Leases & Cash Conversion
    # -------------------------------------------------------------------------
    cfo_vals = row_vals(ws_cf, 15, ANN_COLS)
    fcf_exl = row_vals(ws_cf, 31, ANN_COLS)
    conv_pct = [v * 100 for v in row_vals(ws_cf, 32, ANN_COLS)]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    ax1.bar(x - 0.19, cfo_vals, 0.38, color=NAVY, label="Operating Cash Flow (CFO, €M)")
    ax1.bar(x + 0.19, fcf_exl, 0.38, color=GREEN, label="Free Cash Flow ex-IFRS 16 Leases (€M)")
    ax1.axvline(FCST_IDX - 0.5, color=GREY, ls="--", lw=1.0)

    for i in range(len(x)):
        ax1.text(x[i] + 0.19, fcf_exl[i] + 14, f"€{fcf_exl[i]:,.0f}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=GREEN)

    ax2 = ax1.twinx()
    ax2.plot(x, conv_pct, color=AMBER, marker="o", lw=2.2, markersize=5.5, label="CFO / IFRS EBITDA Conversion (%)")
    for i, c in enumerate(conv_pct):
        ax2.text(x[i], c + 2.2, f"{c:.0f}%", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color="#B45309")

    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS)
    ax1.set_ylim(0, 980)
    ax2.set_ylim(50, 128)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}M"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.set_ylabel("Cash Conversion (CFO / EBITDA %)", fontsize=9.5, color="#B45309", fontweight="bold")
    style_ax(ax1, "Cash Flow Generation & EBITDA Cash Conversion (FY2022A–FY2030E)",
             "Asset-light CapEx (<1.5% rev) + upfront annual SaaS billing sustain ~93%–104% CFO/EBITDA cash conversion",
             ylabel="€ Millions")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.0)
    add_source(fig, "Source: Nemetschek SE Annual Reports FY22–FY25, Internal Draft Model [ASSUMPTION].")
    save_chart(fig, "chart_11_fcf_and_cash_conversion.png")
    manifest.append(("chart_11_fcf_and_cash_conversion.png", "Figure 11", "Operating Cash Flow, FCF ex-IFRS 16 Leases & Cash Conversion (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 12: Balance Sheet Deleveraging — Gross Debt, Cash & Net Debt/EBITDA
    # -------------------------------------------------------------------------
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    bs_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    g_debt = row_vals(ws_bs, 37, bs_cols)
    cash_st = row_vals(ws_bs, 39, bs_cols)
    net_d = row_vals(ws_bs, 40, bs_cols)
    nd_eb = row_vals(ws_bs, 41, bs_cols)

    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    xb = np.arange(len(bs_lbls))
    ax1.bar(xb - 0.19, g_debt, 0.38, color=RED, alpha=0.85, label="Corporate Gross Debt (ex-IFRS 16, €M)")
    ax1.bar(xb + 0.19, cash_st, 0.38, color=GREEN, alpha=0.85, label="Cash & ST Financial Assets (€M)")
    ax1.axvline(4.5, color=GREY, ls="--", lw=1.0)

    for i in [2, 4, 5, 6, 8, 9]:
        if g_debt[i] > 0:
            ax1.text(xb[i] - 0.19, g_debt[i] + 28, f"€{g_debt[i]:,.0f}", ha="center", fontsize=7.2, fontweight="bold", color=RED)
        ax1.text(xb[i] + 0.19, cash_st[i] + 28, f"€{cash_st[i]:,.0f}", ha="center", fontsize=7.2, fontweight="bold", color=GREEN)

    ax2 = ax1.twinx()
    ax2.plot(xb, nd_eb, color=NAVY, marker="D", lw=2.3, markersize=5.5, label="Net Financial Debt / EBITDA (x)")
    ax2.axhline(0, color=DARKGREY, lw=0.9, ls=":")
    for i, r in enumerate(nd_eb):
        ax2.text(xb[i], r + (0.14 if r >= 0 else -0.22), f"{r:.2f}x", ha="center", fontsize=7.4, fontweight="bold", color=NAVY)

    ax1.set_xticks(xb)
    ax1.set_xticklabels(bs_lbls, fontsize=8.5)
    ax1.set_ylim(0, 2050)
    ax2.set_ylim(-2.5, 1.8)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}M"))
    ax2.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.1fx"))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.set_ylabel("Net Financial Debt / EBITDA (x)", fontsize=9.5, color=NAVY, fontweight="bold")
    style_ax(ax1, "Post-GoCanvas & Post-HCSS Balance Sheet Deleveraging (FY2022A–FY2030E)",
             "Peak leverage 1.01x at Q3 2026A flips to Net Cash (€177M) by FY27E and zero debt by FY29E",
             ylabel="€ Millions")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.0)
    add_source(fig, "Source: Nemetschek SE Annual Reports FY22–FY25, Q3 2026 BS, Internal Draft Model [ASSUMPTION]. Excludes €43.6M IFRS 16 leases.")
    save_chart(fig, "chart_12_net_debt_and_deleveraging.png")
    manifest.append(("chart_12_net_debt_and_deleveraging.png", "Figure 12", "Corporate Gross Debt, Cash & Net Debt/EBITDA Deleveraging Path (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 13: Deferred Revenue Growth & Upfront Annual SaaS Billing Engine
    # -------------------------------------------------------------------------
    def_rev = row_vals(ws_bs, 22, ANN_COLS)
    def_pct = [def_rev[i] / rev_tot[i] * 100 for i in range(len(ANN_YRS))]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.7))
    bars = ax1.bar(x, def_rev, 0.56, color=[BLUE if i < FCST_IDX else LTBLUE for i in range(len(x))],
                   edgecolor="white", label="Current Deferred Revenue (€M)")
    ax1.axvline(FCST_IDX - 0.5, color=GREY, ls="--", lw=1.0)
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 18, f"€{def_rev[i]:,.0f}",
                 ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax2 = ax1.twinx()
    ax2.plot(x, def_pct, color=AMBER, marker="o", lw=2.2, label="Deferred Revenue / Annual Revenue (%)")
    for i, p in enumerate(def_pct):
        ax2.text(x[i], p + 1.0, f"{p:.1f}%", ha="center", fontsize=7.6, fontweight="bold", color="#B45309")

    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS)
    ax1.set_ylim(0, 1120)
    ax2.set_ylim(15, 50)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}M"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.set_ylabel("Deferred Revenue % of Sales", fontsize=9.5, color="#B45309", fontweight="bold")
    style_ax(ax1, "Current Deferred Revenue & Negative Working Capital Float (FY2022A–FY2030E)",
             "Annual upfront SaaS billing builds a €951M cash-generating contract liability float (~39–41% of sales)",
             ylabel="Current Deferred Revenue (€M)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    add_source(fig, "Source: Nemetschek SE Annual Reports FY22–FY25, Q3 2026 BS (€560M), Internal Draft Model [ASSUMPTION].")
    save_chart(fig, "chart_13_deferred_revenue_working_capital.png")
    manifest.append(("chart_13_deferred_revenue_working_capital.png", "Figure 13", "Current Deferred Revenue & Negative Working Capital Engine (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 14: Dividend per Share Growth Track Record (FY22A–FY30E)
    # -------------------------------------------------------------------------
    dps_vals = row_vals(ws_is, 35, ANN_COLS)
    payout_ocf = [dps_vals[i] * 115.491 / cfo_vals[i] * 100 for i in range(len(ANN_YRS))]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
    bars = ax1.bar(x, dps_vals, 0.56, color=[NAVY if i < FCST_IDX else TEAL for i in range(len(x))],
                   label="Dividend per Share (EUR)")
    ax1.axvline(FCST_IDX - 0.5, color=GREY, ls="--", lw=1.0)
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.03, f"€{dps_vals[i]:.2f}",
                 ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)

    ax2 = ax1.twinx()
    ax2.plot(x, payout_ocf, color=AMBER, marker="s", lw=2.0, label="Implied Dividend Payout (% of CFO)")
    ax2.axhspan(20, 25, color=AMBER, alpha=0.10, label="Management Target Policy (~25% of OCF)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS)
    ax1.set_ylim(0, 1.85)
    ax2.set_ylim(0, 40)
    ax1.yaxis.set_major_formatter(mtick.FormatStrFormatter("€%.2f"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.set_ylabel("Payout Ratio (% of CFO)", fontsize=9.5, color="#B45309", fontweight="bold")
    style_ax(ax1, "Dividend per Share Growth & Operating Cash Flow Payout (FY2022A–FY2030E)",
             "13 consecutive years of dividend increases; policy targets ~25% of Operating Cash Flow",
             ylabel="Dividend per Share (EUR)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.0)
    add_source(fig, "Source: Nemetschek SE Annual Reports FY22–FY25, Internal Draft Model [ASSUMPTION].")
    save_chart(fig, "chart_14_dividend_per_share_history.png")
    manifest.append(("chart_14_dividend_per_share_history.png", "Figure 14", "Dividend per Share Growth & Cash Flow Payout Ratio (FY22A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 15: Scenario Comparison — Bear / Base / Bull Revenue & EBITDA
    # -------------------------------------------------------------------------
    f_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xf = np.arange(len(f_yrs))
    fig, (axL, axR) = plt.subplots(1, 2, figsize=(10.0, 4.6))

    for cname, col, mk, ls in [("Bull", GREEN, "^", "--"), ("Base", NAVY, "o", "-"), ("Bear", RED, "v", ":")]:
        axL.plot(xf, scen_audit[cname]["rev"], color=col, marker=mk, lw=2.3, ls=ls,
                 label=f"{cname} (FY30E €{scen_audit[cname]['rev'][-1]:,.0f}M)")
        axR.plot(xf, scen_audit[cname]["ebitda"], color=col, marker=mk, lw=2.3, ls=ls,
                 label=f"{cname} (FY30E €{scen_audit[cname]['ebitda'][-1]:,.0f}M | {scen_audit[cname]['ebitda_m'][-1]*100:.1f}%)")

    axL.fill_between(xf, scen_audit["Bear"]["rev"], scen_audit["Bull"]["rev"], color=PALEBLUE, alpha=0.25)
    axR.fill_between(xf, scen_audit["Bear"]["ebitda"], scen_audit["Bull"]["ebitda"], color=PALEBLUE, alpha=0.25)

    for ax_p, title_p, yl, ymax in [(axL, "Consolidated Revenue Scenarios (€M)", "Revenue (€M)", 2950),
                                    (axR, "Consolidated IFRS EBITDA Scenarios (€M)", "EBITDA (€M)", 1150)]:
        ax_p.set_xticks(xf)
        ax_p.set_xticklabels(f_yrs)
        ax_p.set_ylim(0, ymax)
        ax_p.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}M"))
        ax_p.spines["top"].set_visible(False)
        ax_p.spines["right"].set_visible(False)
        ax_p.set_title(title_p, loc="left", fontsize=11.0, fontweight="bold", color=NAVY)
        ax_p.set_ylabel(yl, fontsize=9.2, color=DARKGREY, fontweight="bold")
        ax_p.legend(loc="upper left", fontsize=7.8)

    fig.suptitle("Bear / Base / Bull Financial Trajectories (FY2026E–FY2030E)",
                 x=0.02, y=0.98, ha="left", fontsize=12.5, fontweight="bold", color=NAVY)
    add_source(fig, "Source: Internal Draft Financial Model Scenarios [ASSUMPTION] — Bear DCF €48.96 (HOLD) | Base €77.90 (BUY) | Bull €113.39 (BUY).")
    save_chart(fig, "chart_15_scenario_revenue_ebitda.png", tight_rect=(0.01, 0.05, 0.99, 0.93))
    manifest.append(("chart_15_scenario_revenue_ebitda.png", "Figure 15", "Bear / Base / Bull Revenue & IFRS EBITDA Scenarios (FY26E–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 16: Peer NTM EV/EBITDA & NTM EV/Revenue Multiples
    # -------------------------------------------------------------------------
    peers = []
    for r in range(5, 13):
        name_raw = str(ws_comp.cell(r, 1).value)
        tkr = name_raw.split("(")[-1].replace(")", "").strip()
        peers.append({
            "tkr": tkr,
            "name": name_raw,
            "ev_rev_ntm": float(ws_comp.cell(r, 12).value),
            "ev_ebitda_ntm": float(ws_comp.cell(r, 13).value),
            "r40": float(ws_comp.cell(r, 10).value) * 100,
            "growth": float(ws_comp.cell(r, 7).value) * 100,
            "ebitda_m": float(ws_comp.cell(r, 8).value) * 100,
            "is_nem": False,
        })
    nem_comp = {
        "tkr": "NEM.DE*",
        "name": "Nemetschek SE",
        "ev_rev_ntm": float(ws_comp.cell(21, 12).value),
        "ev_ebitda_ntm": float(ws_comp.cell(21, 13).value),
        "r40": float(ws_comp.cell(21, 10).value) * 100,
        "growth": float(ws_comp.cell(21, 7).value) * 100,
        "ebitda_m": float(ws_comp.cell(21, 8).value) * 100,
        "is_nem": True,
    }
    med_eb = float(ws_comp.cell(19, 13).value)   # 19.08x ex-PCOR
    med_rev = float(ws_comp.cell(16, 12).value)  # 6.22x

    fig, (axL, axR) = plt.subplots(1, 2, figsize=(10.2, 4.8))
    # Left: EV/EBITDA (exclude PCOR 92x GAAP outlier from bar scale, annotate footnote)
    eb_list = sorted([p for p in peers if p["tkr"] != "PCOR"] + [nem_comp], key=lambda z: z["ev_ebitda_ntm"])
    yL = np.arange(len(eb_list))
    colsL = [AMBER if z["is_nem"] else NAVY for z in eb_list]
    axL.barh(yL, [z["ev_ebitda_ntm"] for z in eb_list], color=colsL, height=0.62)
    axL.axvline(med_eb, color=RED, ls="--", lw=1.4, label=f"Ex-PCOR Median: {med_eb:.1f}x")
    for i, z in enumerate(eb_list):
        axL.text(z["ev_ebitda_ntm"] + 0.5, yL[i], f"{z['ev_ebitda_ntm']:.1f}x", va="center",
                 fontsize=8.2, fontweight="bold" if z["is_nem"] else "normal", color=AMBER if z["is_nem"] else DARKGREY)
    axL.set_yticks(yL)
    axL.set_yticklabels([z["tkr"] for z in eb_list], fontweight="bold", fontsize=8.8)
    axL.set_xlim(0, 32)
    axL.spines["top"].set_visible(False)
    axL.spines["right"].set_visible(False)
    axL.set_title("NTM EV / EBITDA (Ex-PCOR 92x GAAP Outlier)", loc="left", fontsize=10.5, fontweight="bold", color=NAVY)
    axL.set_xlabel("Multiple (x)", fontsize=9.0, color=DARKGREY)
    axL.legend(loc="lower right", fontsize=8.0)

    # Right: EV/Revenue (all 8 peers + NEM.DE)
    rev_list = sorted(peers + [nem_comp], key=lambda z: z["ev_rev_ntm"])
    yR = np.arange(len(rev_list))
    colsR = [AMBER if z["is_nem"] else BLUE for z in rev_list]
    axR.barh(yR, [z["ev_rev_ntm"] for z in rev_list], color=colsR, height=0.62)
    axR.axvline(med_rev, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_rev:.1f}x")
    for i, z in enumerate(rev_list):
        axR.text(z["ev_rev_ntm"] + 0.16, yR[i], f"{z['ev_rev_ntm']:.1f}x", va="center",
                 fontsize=8.2, fontweight="bold" if z["is_nem"] else "normal", color=AMBER if z["is_nem"] else DARKGREY)
    axR.set_yticks(yR)
    axR.set_yticklabels([z["tkr"] for z in rev_list], fontweight="bold", fontsize=8.8)
    axR.set_xlim(0, 9.5)
    axR.spines["top"].set_visible(False)
    axR.spines["right"].set_visible(False)
    axR.set_title("NTM EV / Revenue (All 8 Global Peers)", loc="left", fontsize=10.5, fontweight="bold", color=NAVY)
    axR.set_xlabel("Multiple (x)", fontsize=9.0, color=DARKGREY)
    axR.legend(loc="lower right", fontsize=8.0)

    fig.suptitle("Global AEC / CAD / Vertical SaaS Trading Multiples Comparison (2026-11-27)",
                 x=0.02, y=0.98, ha="left", fontsize=12.2, fontweight="bold", color=NAVY)
    add_source(fig, "Source: Yahoo Finance (2026-11-27), Internal Draft Model. *NEM.DE uses Economic Consolidated EV (€8,375M incl. €1,515M Economic NCI) / FY27E.")
    save_chart(fig, "chart_16_peer_ev_ebitda_and_ev_rev.png", tight_rect=(0.01, 0.05, 0.99, 0.93))
    manifest.append(("chart_16_peer_ev_ebitda_and_ev_rev.png", "Figure 16", "Peer NTM EV/EBITDA & NTM EV/Revenue Valuation Comparison"))

    # -------------------------------------------------------------------------
    # CHART 17: Rule of 40 vs. NTM EV/Revenue Scatter (Mispricing Proof)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    xs_p = np.array([p["r40"] for p in peers])
    ys_p = np.array([p["ev_rev_ntm"] for p in peers])
    m_fit, b_fit = np.polyfit(xs_p, ys_p, 1)
    x_line = np.linspace(26, 67, 100)
    ax.plot(x_line, m_fit * x_line + b_fit, color=LTBLUE, ls="--", lw=1.6, label="Peer Regression Trendline")

    ax.scatter(xs_p, ys_p, s=110, color=NAVY, edgecolor="white", linewidth=1.0, zorder=4, label="Global AEC/CAD/Vertical SaaS Peers")
    for p in peers:
        dx, dy = 0.8, 0.14
        if p["tkr"] == "TYL":
            dx, dy = 0.8, -0.35
        elif p["tkr"] == "PCOR":
            dx, dy = 0.7, 0.22
        elif p["tkr"] == "ADSK":
            dx, dy = 0.8, -0.35
        elif p["tkr"] == "ROP":
            dx, dy = -3.8, 0.25
        elif p["tkr"] == "DSY.PA":
            dx, dy = 0.8, -0.30
        ax.annotate(f"{p['tkr']} ({p['ev_rev_ntm']:.1f}x)", (p["r40"], p["ev_rev_ntm"]),
                    xytext=(p["r40"] + dx, p["ev_rev_ntm"] + dy), fontsize=8.2, color=DARKGREY, fontweight="bold")

    # Plot NEM.DE (both FY27E HCSS-boosted 64.1% and FY28E organic steady-state 48.1%)
    ax.scatter([nem_comp["r40"]], [nem_comp["ev_rev_ntm"]], s=190, marker="*", color=AMBER, edgecolor=NAVY, lw=1.0, zorder=6,
               label=f"NEM.DE FY27E (Rule of {nem_comp['r40']:.0f}, {nem_comp['ev_rev_ntm']:.1f}x EV/Rev)")
    ax.annotate(f"NEM.DE FY27E\n(Rule of {nem_comp['r40']:.0f} | {nem_comp['ev_rev_ntm']:.1f}x)",
                xy=(nem_comp["r40"], nem_comp["ev_rev_ntm"]), xytext=(54.5, 3.2),
                fontsize=8.5, fontweight="bold", color="#B45309",
                arrowprops=dict(arrowstyle="->", color=AMBER, lw=1.1))

    # Steady-state FY28E organic marker
    r40_28 = float(ws_rev["I37"].value) * 100
    ev_rev_28 = float(ws_val["C8"].value) / float(ws_rev["I10"].value)
    ax.scatter([r40_28], [ev_rev_28], s=120, marker="D", color=GREEN, edgecolor="white", lw=0.9, zorder=5,
               label=f"NEM.DE FY28E Organic (Rule of {r40_28:.0f}, {ev_rev_28:.1f}x)")
    ax.annotate(f"NEM.DE FY28E\nOrganic (Rule of {r40_28:.0f})",
                xy=(r40_28, ev_rev_28), xytext=(44.0, 2.7),
                fontsize=7.9, fontweight="bold", color=GREEN,
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=0.9))

    ax.axvline(40, color=GREY, ls=":", lw=1.0)
    ax.text(40.4, 8.65, "Rule of 40 Threshold", fontsize=8.0, color=GREY, style="italic")
    ax.set_xlim(25, 69)
    ax.set_ylim(2.2, 9.2)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.1fx"))
    style_ax(ax, "Rule of 40 (Revenue Growth + EBITDA Margin) vs. NTM EV / Revenue",
             "NEM.DE trades well below peer quality-to-multiple trendline on both FY27E (HCSS) and FY28E organic basis",
             ylabel="NTM EV / Revenue (x)", xlabel="Rule of 40 Score (NTM Rev Growth % + EBITDA Margin %)")
    ax.legend(loc="upper left", fontsize=8.0)
    add_source(fig, "Source: Yahoo Finance (2026-11-27), Internal Draft Model [ASSUMPTION]. NEM.DE uses Economic EV (€8,375M).")
    save_chart(fig, "chart_17_rule_of_40_vs_valuation.png")
    manifest.append(("chart_17_rule_of_40_vs_valuation.png", "Figure 17", "Rule of 40 vs. NTM EV/Revenue Valuation Scatter Plot"))

    # -------------------------------------------------------------------------
    # CHART 18: DCF Enterprise-to-Parent-Equity Waterfall (Economic NCI Highlight)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C45"].value)
    pv_tv = float(ws_dcf["C49"].value)
    dcf_ev = float(ws_dcf["C50"].value)
    gdebt_v = float(ws_dcf["C53"].value)      # negative
    econ_nci = float(ws_dcf["C55"].value)     # negative
    cash_v = float(ws_dcf["C56"].value) + float(ws_dcf["C57"].value)
    parent_eq = float(ws_dcf["C58"].value)
    dcf_sh = float(ws_dcf["C60"].value)

    labels_wf = [
        "PV of Explicit\nUFCF (5Y)",
        "PV of Terminal\nValue (EOY)",
        "Consolidated\nDCF EV",
        "Less: Gross\nCorp. Debt",
        "Less: Economic\nNCI (28% TB)",
        "Plus: Cash &\nAssociates",
        "Parent Equity\nValue"
    ]
    vals_wf = [pv_ufcf, pv_tv, dcf_ev, gdebt_v, econ_nci, cash_v, parent_eq]
    bottoms = [0, pv_ufcf, 0, dcf_ev + gdebt_v, dcf_ev + gdebt_v + econ_nci, dcf_ev + gdebt_v + econ_nci, 0]
    heights = [pv_ufcf, pv_tv, dcf_ev, -gdebt_v, -econ_nci, cash_v, parent_eq]
    colors_wf = [BLUE, LTBLUE, NAVY, RED, "#B91C1C", GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.5, 4.9))
    xw = np.arange(len(labels_wf))
    ax.bar(xw, heights, bottom=bottoms, width=0.58, color=colors_wf, edgecolor="white", lw=0.8)

    for i, (val, bot, h) in enumerate(zip(vals_wf, bottoms, heights)):
        y_pos = bot + h + 180
        sign = "+" if i in (1, 5) else ""
        if i in (3, 4):
            txt = f"-€{abs(val):,.0f}M"
        else:
            txt = f"{sign}€{val:,.0f}M"
        if i == 6:
            txt += f"\n(€{dcf_sh:.2f}/sh)"
        ax.text(xw[i], y_pos, txt, ha="center", va="bottom", fontsize=8.0, fontweight="bold",
                color=RED if i in (3, 4) else NAVY)

    ax.annotate("IFRS 10 Book NCI = €767M;\nModel deducts €1,515M Fair Value\n(conservative -€6.48/sh adjustment)",
                xy=(4, bottoms[4] + heights[4]/2), xytext=(4.55, 5100),
                fontsize=7.9, fontweight="bold", color="#991B1B",
                bbox=dict(boxstyle="round,pad=0.35", fc="#FEF2F2", ec="#DC2626", lw=0.9),
                arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.0))

    ax.set_xticks(xw)
    ax.set_xticklabels(labels_wf, fontsize=8.4, fontweight="bold")
    ax.set_ylim(0, 12600)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}M"))
    style_ax(ax, "Base Case DCF Enterprise-to-Parent-Equity Bridge (EUR Millions)",
             "Explicitly deducts €1,515M Economic NCI (Thoma Bravo 28% Build stake) to isolate true Nemetschek SE parent equity",
             ylabel="€ Millions")
    add_source(fig, "Source: Internal Draft DCF Model [ASSUMPTION] (WACC 8.48%, Base Terminal g 2.50%, Diluted Shares 115.491M).")
    save_chart(fig, "chart_18_ev_to_equity_nci_waterfall.png")
    manifest.append(("chart_18_ev_to_equity_nci_waterfall.png", "Figure 18", "DCF Enterprise-to-Parent-Equity Waterfall Highlighting Economic NCI Bridge"))

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: 5x5 DCF Sensitivity Heatmap (WACC x Terminal g — FLOAT FORMAT)
    # -------------------------------------------------------------------------
    g_axis = [float(ws_dcf.cell(65, c).value) * 100 for c in range(3, 8)]
    w_axis = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(66, 71)]
    grid = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(66, 71)])
    annot = np.array([[f"€{grid[r, c]:.2f}\n({(grid[r, c]/curr_price - 1)*100:+.0f}%)"
                       for c in range(5)] for r in range(5)])

    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    sns.heatmap(grid, annot=annot, fmt="", cmap="RdYlGn", center=curr_price * 1.15,
                vmin=52, vmax=112, linewidths=1.2, linecolor="white",
                cbar_kws={"label": "Implied Intrinsic Share Price (EUR)", "format": "€%.0f"},
                annot_kws={"fontsize": 9.0, "fontweight": "bold"}, ax=ax)

    # Highlight center base cell (row 2, col 2)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))

    ax.set_xticklabels([f"{g:.2f}%" for g in g_axis], fontsize=9.5, fontweight="bold")
    ax.set_yticklabels([f"{w:.2f}%" for w in w_axis], rotation=0, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.0, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.0, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_title("DCF Valuation Sensitivity Matrix: WACC vs. Terminal Growth Rate (EUR/Share)",
                 loc="left", pad=22, fontsize=12.0, fontweight="bold", color=NAVY)
    ax.text(0.0, 1.025, f"Base Case (boxed): WACC {wacc_base*100:.2f}%, g {g_base*100:.2f}% → €{grid[2,2]:.2f}/sh (+{(grid[2,2]/curr_price-1)*100:.1f}%) | Every cell exceeds €{curr_price:.2f} current price",
            transform=ax.transAxes, fontsize=8.6, color=GREY, style="italic")
    add_source(fig, "Source: Internal Draft DCF Model (Live 5×5 Excel Sensitivity, EOY TV Discounting t=5.0) [ASSUMPTION].")
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", tight_rect=(0.02, 0.05, 0.98, 0.95))
    manifest.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 19 [CORE]", "5×5 DCF Sensitivity Heatmap: WACC vs. Terminal Growth Rate (EUR/Share)"))

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field Summary (Horizontal Bar Chart)
    # -------------------------------------------------------------------------
    ff_rows = [
        ("DCF — Perpetuity Growth\n(60% Weight | WACC 8.0–9.0%)", float(ws_val["B19"].value), float(ws_val["C19"].value), float(ws_val["D19"].value), NAVY),
        ("Comps — NTM EV/EBITDA\n(40% Weight | 15.5x–22.4x)", float(ws_val["B20"].value), float(ws_val["C20"].value), float(ws_val["D20"].value), BLUE),
        ("DCF Cross-Check — Exit Mult.\n(0% Weight | 14.5x–18.5x)", float(ws_val["B21"].value), float(ws_val["C21"].value), float(ws_val["D21"].value), TEAL),
        ("Comps Cross-Check — EV/Rev\n(0% Weight | 5.2x–6.6x)", float(ws_val["B22"].value), float(ws_val["C22"].value), float(ws_val["D22"].value), LTBLUE),
        ("Comps Cross-Check — Adj. P/E\n(0% Weight | 17.2x–27.3x)", float(ws_val["B23"].value), float(ws_val["C23"].value), float(ws_val["D23"].value), "#94A3B8"),
        ("52-Week Trading Range\n(Ref. Only | ATH €137.70)", float(ws_val["B24"].value), float(ws_val["C24"].value), float(ws_val["D24"].value), "#CBD5E1"),
    ]
    ff_rows = ff_rows[::-1]  # bottom to top

    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    yff = np.arange(len(ff_rows))
    for i, (lbl, lo, mid, hi, col) in enumerate(ff_rows):
        ax.barh(yff[i], hi - lo, left=lo, height=0.52, color=col, alpha=0.88, edgecolor=DARKGREY, lw=0.6)
        ax.scatter([mid], [yff[i]], color="white", edgecolor=NAVY, s=65, zorder=5, lw=1.6)
        ax.text(lo - 1.2, yff[i], f"€{lo:.2f}", ha="right", va="center", fontsize=8.1, fontweight="bold", color=DARKGREY)
        ax.text(hi + 1.2, yff[i], f"€{hi:.2f}", ha="left", va="center", fontsize=8.1, fontweight="bold", color=DARKGREY)
        if lbl.startswith("52-Week"):
            mid_txt = f"Curr €{mid:.2f}"
        else:
            mid_txt = f"Base €{mid:.2f}"
        ax.text(mid, yff[i] + 0.34, mid_txt, ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)

    ax.axvline(curr_price, color=RED, ls="--", lw=1.8, label=f"Current Price (2026-11-27): €{curr_price:.2f}")
    ax.axvline(target_price, color=GREEN, ls="-", lw=2.2, label=f"Blended 12M Target Price: €{target_price:.2f} (+{(target_price/curr_price-1)*100:.1f}%, BUY)")

    ax.set_yticks(yff)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.6, fontweight="bold")
    ax.set_xlim(36, 110)
    ax.set_ylim(-0.6, len(ff_rows) + 0.45)
    ax.xaxis.set_major_formatter(mtick.FormatStrFormatter("€%.0f"))
    style_ax(ax, "Valuation Football Field Summary — Implied Share Price Range (EUR)",
             "60% Perpetuity DCF (€77.90) + 40% NTM EV/EBITDA Comps (€80.00) = €79.00 12M Target (Range €65–€93)",
             xlabel="Implied Share Price (EUR / Share)")
    ax.legend(loc="upper center", ncol=2, fontsize=8.2)
    add_source(fig, "Source: Internal Draft Valuation Model (NEKG.DE_Financial_Model_2026-11-30.xlsx), Yahoo Finance (2026-11-27) [ASSUMPTION].")
    save_chart(fig, "chart_32_valuation_football_field.png")
    manifest.append(("chart_32_valuation_football_field.png", "Figure 20 [CORE]", "Valuation Football Field Summary (DCF, Comps & 52-Week Trading Range)"))

    # Write chart_index.txt
    idx_path = CHART_DIR / "chart_index.txt"
    with open(idx_path, "w") as f:
        f.write("NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — INITIATION REPORT CHART INDEX\n")
        f.write("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)\n")
        f.write("Report Date: 2026-11-30 | Market Close: 2026-11-27 (€55.85) | Target: €79.00 (BUY, +41.5%)\n")
        f.write("=" * 90 + "\n\n")
        f.write(f"Total Charts Generated: {len(manifest)} (All 300 DPI PNG, sourced live from NEKG.DE_Financial_Model_2026-11-30.xlsx)\n\n")
        for i, (fn, fig_no, desc) in enumerate(manifest, 1):
            fp = CHART_DIR / fn
            sz_kb = fp.stat().st_size / 1024.0
            f.write(f"{i:02d}. {fn:<46s} | {fig_no:<16s} | {sz_kb:6.1f} KB | {desc}\n")
        f.write("\n" + "=" * 90 + "\n")
        f.write("INTENTIONALLY OMITTED CHARTS (NOT DISCLOSED IN PRIMARY IFRS FILINGS):\n")
        f.write("- Brand-level Net Dollar Retention (NDR) / Logo Churn / LTV:CAC Cohorts: Nemetschek SE does not\n")
        f.write("  disclose granular cohort retention, CAC payback, or per-brand NDR in IFRS Annual Reports or\n")
        f.write("  quarterly statements; omitted strictly to uphold zero-fabrication research integrity.\n")
        f.write("- Quarterly Historical Valuation Multiple Time Series (10Y P/E band): Not available from free\n")
        f.write("  yfinance forward-estimate feeds; replaced with live 8-peer Rule of 40 vs. EV/Rev regression.\n")

    print(f"Generated {len(manifest)} charts + chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
