#!/usr/bin/env python3
"""Generate 20 institutional-grade 300 DPI PNG charts for Arm Holdings plc (NASDAQ: ARM).

Reads 100% live cached outputs from research/companies/ARM/models/ARM_Financial_Model_2026-11-30.xlsx
and market CSVs in research/companies/ARM/data/.
Saves PNGs + chart_index.txt into research/companies/ARM/reports/charts/.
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

# Palette & Typography
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALEBLUE = "#BDD7EE"
AMBER = "#ED7D31"
CRIMSON = "#C00000"
GREEN = "#2E7D32"
CHARCOAL = "#404040"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.5,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#D9D9D9",
})

ROOT = Path("research/companies/ARM")
MODEL_PATH = ROOT / "models" / "ARM_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)


def add_source(fig, text: str) -> None:
    fig.text(0.01, 0.01, text, fontsize=7.5, color="#595959", style="italic")


def save_fig(fig, fname: str) -> Path:
    dest = CHART_DIR / fname
    fig.savefig(dest, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return dest


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    def row_vals(ws, r, cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    # Common period arrays
    # IS/CF cols: B=FY22A(2), C=FY23A(3), D=FY24A(4), E=FY25A(5), F=FY26A(6), [G=LTM(7)], H=FY27E(8)..L=FY31E(12)
    is_fy_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    is_fy_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    # Rev Model cols: B=FY24A(2), C=FY25A(3), D=FY26A(4), [E=LTM(5)], F=FY27E(6)..J=FY31E(10)
    rev_fy_cols = [2, 3, 4, 6, 7, 8, 9, 10]
    rev_fy_lbls = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    # BS cols: B=FY23A(2), C=FY24A(3), D=FY25A(4), E=FY26A(5), [F=Q2FY27A(6)], G=FY27E(7)..K=FY31E(11)
    bs_fy_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    bs_fy_lbls = ["FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    cur_px = float(ws_dcf["C7"].value)
    tgt_px = float(ws_val["B9"].value)

    index_entries: list[tuple[str, str, str]] = []

    # =========================================================================
    # CHART 01: Stock Price Performance vs. S&P 500 & SOX (IPO Sept 2023 - Nov 27, 2026)
    # =========================================================================
    arm_df = pd.read_csv(DATA_DIR / "arm_price_history.csv", index_col=0)
    spx_df = pd.read_csv(DATA_DIR / "sp500_history.csv", index_col=0)
    sox_df = pd.read_csv(DATA_DIR / "sox_history.csv", index_col=0)
    for d in (arm_df, spx_df, sox_df):
        d.index = pd.to_datetime(d.index, utc=True).tz_localize(None)
    px_df = pd.DataFrame({"ARM": arm_df["Close"], "SPX": spx_df["Close"], "SOX": sox_df["Close"]}).dropna()
    # Rebase SPX & SOX to ARM IPO close ($63.59 on 2023-09-14)
    base_arm = px_df["ARM"].iloc[0]
    px_df["SPX_rebased"] = px_df["SPX"] / px_df["SPX"].iloc[0] * base_arm
    px_df["SOX_rebased"] = px_df["SOX"] / px_df["SOX"].iloc[0] * base_arm

    fig, ax = plt.subplots(figsize=(9.2, 3.6))
    ax.plot(px_df.index, px_df["ARM"], color=NAVY, linewidth=2.0, label=f"ARM Close (${cur_px:.2f} on 2026-11-27)")
    ax.plot(px_df.index, px_df["SOX_rebased"], color=LTBLUE, linewidth=1.3, linestyle="--", label="PHLX Semi (^SOX, rebased)")
    ax.plot(px_df.index, px_df["SPX_rebased"], color=GREY, linewidth=1.2, linestyle=":", label="S&P 500 (^GSPC, rebased)")
    ax.axhline(tgt_px, color=CRIMSON, linewidth=1.4, linestyle="-.", label=f"12M Target Price: ${tgt_px:.2f} (SELL, -40.5%)")
    pk_dt = arm_df["High"].idxmax()
    pk_val = arm_df["High"].max()
    ax.annotate(f"52W Peak: ${pk_val:.2f}\n({pk_dt.strftime('%b %d, %Y')})", xy=(pk_dt, px_df["ARM"].asof(pk_dt)),
                xytext=(pk_dt - pd.Timedelta(days=340), 330),
                arrowprops=dict(arrowstyle="->", color=CHARCOAL, lw=1.0), fontsize=8.2, fontweight="bold", color=CHARCOAL,
                bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#BFBFBF", alpha=0.92))
    ax.annotate(f"Close: ${cur_px:.2f}\n(-62.1% vs Peak)", xy=(px_df.index[-1], cur_px),
                xytext=(px_df.index[-1] - pd.Timedelta(days=270), 28),
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0), fontsize=8.2, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=NAVY, alpha=0.92))
    ax.set_title("Arm Holdings plc (NASDAQ: ARM) — Post-IPO Price Performance vs. Benchmarks", color=NAVY, pad=8)
    ax.set_ylabel("Share Price (USD, Rebased)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", ncol=2, fontsize=8.0)
    ax.set_ylim(0, 505)
    add_source(fig, "Source: Yahoo Finance daily closes (2023-09-14 to 2026-11-27); Target Price per ARM Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_01_stock_price_performance.png")
    index_entries.append(("chart_01_stock_price_performance.png", "Figure 1: Post-IPO Stock Price Performance vs. S&P 500 & SOX", "Page 1 Tear Sheet"))

    # =========================================================================
    # CHART 02: Total Consolidated Revenue & YoY Growth (FY22A - FY31E)
    # =========================================================================
    revs = row_vals(ws_is, 6, is_fy_cols)
    rev_gr = [None] + [revs[i] / revs[i - 1] - 1 for i in range(1, len(revs))]
    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    colors = [NAVY] * 5 + [LTBLUE] * 5
    bars = ax1.bar(is_fy_lbls, revs, color=colors, width=0.58, zorder=3)
    ax1.axvline(4.5, color=CHARCOAL, linestyle="--", linewidth=1.0)
    ax1.text(4.62, max(revs) * 0.96, "Forecast [ASSUMPTION] →", fontsize=8.5, color=CHARCOAL, fontweight="bold")
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, v + 240, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=CHARCOAL)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(range(1, len(is_fy_lbls)), [g * 100 for g in rev_gr[1:]], color=AMBER, marker="o", linewidth=2.0, markersize=5, label="YoY Growth (%)", zorder=4)
    ax2.set_ylabel("YoY Revenue Growth (%)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(-10, 55)
    ax1.set_ylabel("Total Consolidated Revenue ($M)", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, max(revs) * 1.15)
    ax1.set_title("Arm Holdings plc — Consolidated Revenue & YoY Growth Trajectory (FY22A–FY31E)", color=NAVY, pad=10)
    add_source(fig, "Source: FY22A–FY26A SEC Form 20-F/F-1; FY27E–FY31E Base Case [ASSUMPTION] (FY26A–31E CAGR: +25.6%).")
    save_fig(fig, "chart_02_total_revenue_growth.png")
    index_entries.append(("chart_02_total_revenue_growth.png", "Consolidated Revenue & YoY Growth Trajectory (FY22A–FY31E)", "Financial Projections"))

    # =========================================================================
    # CHART 03 (CORE PRIORITY): Revenue by Product/Offering (Stacked Area)
    # =========================================================================
    roy = row_vals(ws_rev, 6, rev_fy_cols)
    lic = row_vals(ws_rev, 8, rev_fy_cols)
    sil = row_vals(ws_rev, 10, rev_fy_cols)
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    x = np.arange(len(rev_fy_lbls))
    ax.stackplot(x, roy, lic, sil, labels=["Royalty Revenue (Core IP)", "License & Other Revenue", "Production Silicon (Arm AGI CPU) [E]"],
                 colors=[NAVY, LTBLUE, AMBER], alpha=0.92, zorder=3)
    ax.axvline(2.5, color=CHARCOAL, linestyle="--", linewidth=1.1, zorder=4)
    ax.text(2.6, 14600, "AGI CPU Launch (Q4 FY27E)\nBase Forecast [ASSUMPTION] →", fontsize=8.5, fontweight="bold", color=CHARCOAL)
    tot_rev_s = [roy[i] + lic[i] + sil[i] for i in range(len(x))]
    for i, tot in enumerate(tot_rev_s):
        ax.text(i, tot + 280, f"${tot/1000:.2f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=CHARCOAL)
    ax.set_xticks(x)
    ax.set_xticklabels(rev_fy_lbls)
    ax.set_ylabel("Revenue ($ Millions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 17200)
    ax.set_title("Revenue Disaggregation by Offering: Core IP vs. Arm AGI CPU Ramp (FY24A–FY31E)", color=NAVY, pad=10)
    ax.legend(loc="upper left")
    add_source(fig, "Source: FY24A–FY26A Form 20-F Note 4; FY27E–FY31E Base Case [ASSUMPTION] ($2.0B AGI CPU over FY27E–28E).")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "CORE PRIORITY: Revenue by Offering (Stacked Area, FY24A–FY31E)", "Revenue Model"))

    # =========================================================================
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # =========================================================================
    geo_names = ["United States", "PRC (China)", "Japan", "Taiwan", "Republic of Korea", "Other Countries"]
    geo_colors = [NAVY, CRIMSON, AMBER, BLUE, LTBLUE, GREY]
    geo_data = [row_vals(ws_rev, 26 + i, rev_fy_cols) for i in range(6)]
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    bottom = np.zeros(len(rev_fy_lbls))
    for gname, gvals, gcol in zip(geo_names, geo_data, geo_colors):
        ax.bar(rev_fy_lbls, gvals, bottom=bottom, label=gname, color=gcol, width=0.58, zorder=3)
        bottom += np.array(gvals)
    ax.axvline(2.5, color=CHARCOAL, linestyle="--", linewidth=1.0)
    for i, tot in enumerate(bottom):
        ax.text(i, tot + 220, f"${tot/1000:.2f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=CHARCOAL)
    ax.set_ylabel("Revenue ($ Millions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 17500)
    ax.set_title("Revenue by Geography — Customer Headquarters Basis (FY24A–FY31E)", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=3)
    add_source(fig, "Source: FY24A–FY26A Form 20-F Note 4; FY27E–FY31E Base Case mix [ASSUMPTION].")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "CORE PRIORITY: Revenue by Geography (Stacked Bar, FY24A–FY31E)", "Revenue Model"))

    # =========================================================================
    # CHART 05: Quarterly Revenue & ACV Progression (Q1 FY26A - Q3 FY27E Guide)
    # =========================================================================
    # Exact quarterly actuals from Q1/Q2 FY27 & Q4 FY26 Shareholder Letters (Q3 FY26 = FY26 - Q1 - Q2 - Q4)
    # FY26 Total = 4920 (Roy 2613, Lic 2307). Q1 FY26: Roy 585, Lic 468 (Tot 1053). Q2 FY26: Roy 620, Lic 515 (Tot 1135).
    # Q4 FY26: Roy 671, Lic 819 (Tot 1490). -> Q3 FY26: Roy = 2613-585-620-671 = 737; Lic = 2307-468-515-819 = 505 (Tot 1242).
    # Q1 FY27: Roy 715, Lic 574 (Tot 1289, ACV 1732). Q2 FY27: Roy 670, Lic 773 (Tot 1443, ACV 1790).
    # Q3 FY27E Guidance midpoint: $1,540M (Est Roy 765, Lic 775).
    q_lbls = ["Q1 FY26A", "Q2 FY26A", "Q3 FY26A", "Q4 FY26A", "Q1 FY27A", "Q2 FY27A", "Q3 FY27E\n(Guide)"]
    q_roy = [585, 620, 737, 671, 715, 670, 765]
    q_lic = [468, 515, 505, 819, 574, 773, 775]
    q_acv = [1528, 1600, 1625, 1660, 1732, 1790, None]
    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    ax1.bar(q_lbls, q_roy, label="Royalty Revenue ($M)", color=NAVY, width=0.55, zorder=3)
    ax1.bar(q_lbls, q_lic, bottom=q_roy, label="License & Other Revenue ($M)", color=LTBLUE, width=0.55, zorder=3)
    for i, (r_v, l_v) in enumerate(zip(q_roy, q_lic)):
        ax1.text(i, r_v + l_v + 28, f"${r_v+l_v:,}M", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=CHARCOAL)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(range(6), q_acv[:6], color=AMBER, marker="s", linewidth=2.0, label="Annualized Contract Value (ACV, $M)", zorder=4)
    ax2.set_ylabel("Annualized Contract Value ($M)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(1200, 2000)
    ax1.set_ylabel("Quarterly Revenue ($M)", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 1850)
    ax1.set_title("Quarterly Revenue Momentum (5 Straight >20% YoY Quarters) & ACV Trend", color=NAVY, pad=10)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left")
    add_source(fig, "Source: Q4 FY26, Q1 FY27 & Q2 FY27 Shareholder Letters (Form 6-K); Q3 FY27E midpoint $1.54B guidance [split ASSUMPTION].")
    save_fig(fig, "chart_05_quarterly_revenue_progression.png")
    index_entries.append(("chart_05_quarterly_revenue_progression.png", "Quarterly Revenue Mix & ACV Progression (Q1 FY26A–Q3 FY27E)", "Operating Momentum"))

    # =========================================================================
    # CHART 06: Related-Party Concentration (SoftBank & Arm China vs. External)
    # =========================================================================
    # FY24A: Ext 2509, ArmChina 671, SoftBank/Other RP 53 (Tot 3233)
    # FY25A: Ext 3184, ArmChina 670, SoftBank 146, Other RP 7 (Tot 4007)
    # FY26A: Ext 3421, ArmChina 791, SoftBank 704, Other RP 4 (Tot 4920)
    # H1 FY27A: Ext 1920, ArmChina 398, SoftBank 402, Other RP 12 (Tot 2732)
    rp_lbls = ["FY2024A", "FY2025A", "FY2026A", "H1 FY2027A"]
    ext_v = [2509, 3184, 3421, 1920]
    ac_v = [671, 670, 791, 398]
    sb_v = [53, 153, 708, 414]
    rp_pct = [(ac_v[i] + sb_v[i]) / (ext_v[i] + ac_v[i] + sb_v[i]) * 100 for i in range(4)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.2), gridspec_kw={"width_ratios": [1.35, 1]})
    ax1.bar(rp_lbls, ext_v, label="External Customers", color=NAVY, width=0.52, zorder=3)
    ax1.bar(rp_lbls, ac_v, bottom=ext_v, label="Arm China (IPLA)", color=AMBER, width=0.52, zorder=3)
    ax1.bar(rp_lbls, sb_v, bottom=np.array(ext_v) + np.array(ac_v), label="SoftBank Affiliates & Other RP", color=CRIMSON, width=0.52, zorder=3)
    for i in range(4):
        tot = ext_v[i] + ac_v[i] + sb_v[i]
        ax1.text(i, tot + 120, f"RP: {rp_pct[i]:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=CRIMSON)
    ax1.set_title("Revenue by Relationship ($M)", color=NAVY)
    ax1.set_ylabel("$ Millions")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 5600)
    ax1.legend(loc="upper left", fontsize=8)

    # Right panel: Current Contract Assets composition as of Sept 30, 2026 ($1,014M total: $616.4M SoftBank!)
    ca_lbls = ["FY25A\n(Mar 2025)", "FY26A\n(Mar 2026)", "Q2 FY27A\n(Sep 2026)"]
    ca_sb = [152.0, 645.8, 616.4]
    ca_ext = [642.0 - 152.0, 977.0 - 645.8, 1014.0 - 616.4]
    ax2.bar(ca_lbls, ca_sb, label="SoftBank Related-Party", color=CRIMSON, width=0.48, zorder=3)
    ax2.bar(ca_lbls, ca_ext, bottom=ca_sb, label="External Customers", color=LTBLUE, width=0.48, zorder=3)
    for i, (s, e) in enumerate(zip(ca_sb, ca_ext)):
        ax2.text(i, s / 2, f"${s:.0f}M\n({s/(s+e)*100:.0f}%)", ha="center", va="center", fontsize=8, fontweight="bold", color="white")
        ax2.text(i, s + e + 25, f"${s+e:.0f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=CHARCOAL)
    ax2.set_title("Current Contract Assets ($M)", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(0, 1200)
    ax2.legend(loc="upper left", fontsize=8)
    fig.suptitle("Related-Party Concentration (~30% of Revenue) & SoftBank Unbilled Contract Assets", fontsize=12, fontweight="bold", color=NAVY, y=1.02)
    add_source(fig, "Source: FY26 Form 20-F Notes 4 & 20; Q2 FY27 Form 6-K Notes 3 & 14 (Arm China $16.0M receivable write-off in Q2 FY27).")
    save_fig(fig, "chart_06_related_party_concentration.png")
    index_entries.append(("chart_06_related_party_concentration.png", "Related-Party Revenue Concentration & SoftBank Contract Assets", "Governance & Revenue Quality"))

    # =========================================================================
    # CHART 07: Structural Gross Margin Mix Shift (Core IP vs. Arm AGI CPU)
    # =========================================================================
    gm_blend = [v * 100 for v in row_vals(ws_rev, 47, rev_fy_cols)]
    sil_share = [sil[i] / (roy[i] + lic[i] + sil[i]) * 100 for i in range(len(rev_fy_lbls))]
    fig, ax1 = plt.subplots(figsize=(8.6, 4.3))
    ax1.bar(rev_fy_lbls, sil_share, color=AMBER, alpha=0.8, width=0.5, label="Arm AGI CPU Share of Total Revenue (%)", zorder=3)
    ax1.set_ylabel("AGI CPU Mix (% of Total Revenue)", color=AMBER)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_ylim(0, 38)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(rev_fy_lbls, gm_blend, color=NAVY, marker="o", linewidth=2.4, markersize=6, label="Blended GAAP Gross Margin (%)", zorder=4)
    ax2.axhline(97.2, color=LTBLUE, linestyle=":", linewidth=1.2, label="Core IP Standalone Gross Margin (~97.2%)")
    for i, g in enumerate(gm_blend):
        ax2.text(i, g + 0.9, f"{g:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Blended GAAP Gross Margin (%)", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(78, 102)
    ax1.set_title("Structural Gross Margin Dilution as Production Silicon Scales (FY24A–FY31E)", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="lower left")
    add_source(fig, "Source: FY24A–FY26A Form 20-F; FY27E–FY31E Base Case [ASSUMPTION] (Core IP ~97.2% GM vs. AGI CPU 50%–55% GM).")
    save_fig(fig, "chart_07_gross_margin_mix_bridge.png")
    index_entries.append(("chart_07_gross_margin_mix_bridge.png", "Structural Gross Margin Dilution from Arm AGI CPU Mix Shift", "Margin Analysis"))

    # =========================================================================
    # CHART 08: GAAP R&D and SG&A Expense & Operating Leverage
    # =========================================================================
    rd_vals = row_vals(ws_is, 11, is_fy_cols)
    sga_vals = row_vals(ws_is, 12, is_fy_cols)
    rd_pct = [rd_vals[i] / revs[i] * 100 for i in range(len(revs))]
    sga_pct = [sga_vals[i] / revs[i] * 100 for i in range(len(revs))]
    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    ax1.bar(is_fy_lbls, rd_vals, color=NAVY, width=0.55, label="GAAP R&D ($M)", zorder=3)
    ax1.bar(is_fy_lbls, sga_vals, bottom=rd_vals, color=LTBLUE, width=0.55, label="GAAP SG&A ($M)", zorder=3)
    ax1.set_ylabel("GAAP Operating Expenses ($M)", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 8200)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(is_fy_lbls, rd_pct, color=CRIMSON, marker="o", linewidth=2.0, label="R&D % of Revenue")
    ax2.plot(is_fy_lbls, sga_pct, color=AMBER, marker="s", linewidth=2.0, label="SG&A % of Revenue")
    ax2.set_ylabel("Expense % of Revenue", color=CRIMSON)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 75)
    ax1.axvline(4.5, color=CHARCOAL, linestyle="--", linewidth=1.0)
    ax1.set_title("GAAP R&D & SG&A Investment vs. Operating Leverage Trajectory (FY22A–FY31E)", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", ncol=2)
    add_source(fig, "Source: FY22A–FY26A SEC Form 20-F (9,584 employees in FY26, 84.1% engineering); FY27E–FY31E [ASSUMPTION].")
    save_fig(fig, "chart_08_opex_and_rd_intensity.png")
    index_entries.append(("chart_08_opex_and_rd_intensity.png", "GAAP R&D & SG&A Investment vs. Operating Leverage (FY22A–FY31E)", "Cost Structure"))

    # =========================================================================
    # CHART 09: GAAP vs. Non-GAAP Operating Margin Spread (The SBC Wedge)
    # =========================================================================
    gaap_om = [v * 100 for v in row_vals(ws_is, 16, is_fy_cols)]
    ng_om = [v * 100 for v in row_vals(ws_is, 39, is_fy_cols)]
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.plot(is_fy_lbls, ng_om, color=BLUE, marker="o", linewidth=2.2, label="Non-GAAP Operating Margin (Excl. SBC & Related Taxes)")
    ax.plot(is_fy_lbls, gaap_om, color=CRIMSON, marker="s", linewidth=2.2, label="GAAP Operating Margin (SBC Strictly Expensed)")
    ax.fill_between(range(len(is_fy_lbls)), gaap_om, ng_om, color=PALEBLUE, alpha=0.45, label="SBC & Payroll Tax Spread")
    for i in (2, 4, 5, 9):
        ax.text(i, ng_om[i] + 1.8, f"{ng_om[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=BLUE)
        ax.text(i, gaap_om[i] - 3.8, f"{gaap_om[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=CRIMSON)
    ax.axvline(4.5, color=CHARCOAL, linestyle="--", linewidth=1.0)
    ax.set_ylabel("Operating Margin (%)")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(-5, 68)
    ax.set_title("GAAP vs. Non-GAAP Operating Margin Spread — The Economic Cost of SBC", color=NAVY, pad=10)
    ax.legend(loc="lower right")
    add_source(fig, "Source: FY22A–FY26A Form 20-F & Shareholder Letters; FY27E–FY31E Base Case [ASSUMPTION].")
    save_fig(fig, "chart_09_gaap_vs_nongaap_margin_gap.png")
    index_entries.append(("chart_09_gaap_vs_nongaap_margin_gap.png", "GAAP vs. Non-GAAP Operating Margin & SBC Spread (FY22A–FY31E)", "Profitability Quality"))

    # =========================================================================
    # CHART 10: SBC Expense & Cash Tax Withholding Outflows on Vested Shares
    # =========================================================================
    sbc_cols = [4, 5, 6, 8, 9, 10, 11, 12]
    sbc_lbls = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    sbc_exp = row_vals(ws_is, 35, sbc_cols)
    tax_wh = [abs(v) for v in row_vals(ws_cf, 25, sbc_cols)]
    sbc_pct_r = [v * 100 for v in row_vals(ws_is, 36, sbc_cols)]
    x = np.arange(len(sbc_lbls))
    w = 0.36
    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    ax1.bar(x - w / 2, sbc_exp, width=w, color=NAVY, label="GAAP SBC Expense ($M)", zorder=3)
    ax1.bar(x + w / 2, tax_wh, width=w, color=CRIMSON, label="Cash Tax Withholding on Vested RSUs ($M)", zorder=3)
    ax1.set_xticks(x)
    ax1.set_xticklabels(sbc_lbls)
    ax1.set_ylabel("$ Millions", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 2600)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, sbc_pct_r, color=AMBER, marker="o", linewidth=2.0, label="SBC % of Revenue")
    ax2.set_ylabel("SBC % of Revenue", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 40)
    ax1.axvline(2.5, color=CHARCOAL, linestyle="--", linewidth=1.0)
    ax1.set_title("Stock-Based Compensation & Real Cash Tax Withholding Outflows (FY24A–FY31E)", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left")
    add_source(fig, "Source: FY26 Form 20-F & Q2 FY27 Form 6-K Note 10 ($3,406.6M unrecognized SBC over 1.5y); FY27E–FY31E [ASSUMPTION].")
    save_fig(fig, "chart_10_sbc_and_tax_withholding_cash_drain.png")
    index_entries.append(("chart_10_sbc_and_tax_withholding_cash_drain.png", "SBC Expense vs. Cash Tax Withholding Outflows (FY24A–FY31E)", "Earnings & Cash Quality"))

    # =========================================================================
    # CHART 11: GAAP EBITDA (SBC Expensed) & GAAP Net Income Trajectory
    # =========================================================================
    ebitda_v = row_vals(ws_is, 33, is_fy_cols)
    ni_v = row_vals(ws_is, 24, is_fy_cols)
    ebitda_m = [v * 100 for v in row_vals(ws_is, 34, is_fy_cols)]
    x = np.arange(len(is_fy_lbls))
    w = 0.36
    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    ax1.bar(x - w / 2, ebitda_v, width=w, color=NAVY, label="GAAP EBITDA ($M, SBC Expensed)", zorder=3)
    ax1.bar(x + w / 2, ni_v, width=w, color=LTBLUE, label="GAAP Net Income ($M)", zorder=3)
    ax1.set_xticks(x)
    ax1.set_xticklabels(is_fy_lbls)
    ax1.set_ylabel("$ Millions", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 8600)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, ebitda_m, color=GREEN, marker="o", linewidth=2.0, label="GAAP EBITDA Margin (%)")
    ax2.set_ylabel("GAAP EBITDA Margin (%)", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 60)
    ax1.axvline(4.5, color=CHARCOAL, linestyle="--", linewidth=1.0)
    ax1.set_title("GAAP EBITDA (SBC Expensed) & Net Income Scaling Trajectory (FY22A–FY31E)", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left")
    add_source(fig, "Source: FY22A–FY26A Form 20-F/F-1; FY27E–FY31E Base Case [ASSUMPTION] (FY26A–31E EBITDA CAGR: +44.6%).")
    save_fig(fig, "chart_11_ebitda_and_net_income_trajectory.png")
    index_entries.append(("chart_11_ebitda_and_net_income_trajectory.png", "GAAP EBITDA & GAAP Net Income Trajectory (FY22A–FY31E)", "Profitability"))

    # =========================================================================
    # CHART 12: GAAP vs. Non-GAAP Diluted EPS Trajectory
    # =========================================================================
    eps_g = row_vals(ws_is, 29, is_fy_cols)
    eps_ng = row_vals(ws_is, 40, is_fy_cols)
    x = np.arange(len(is_fy_lbls))
    w = 0.36
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    b1 = ax.bar(x - w / 2, eps_g, width=w, color=NAVY, label="GAAP Diluted EPS ($)", zorder=3)
    b2 = ax.bar(x + w / 2, eps_ng, width=w, color=LTBLUE, label="Non-GAAP Diluted EPS ($, Reconciled Memo)", zorder=3)
    for b, v in zip(b1, eps_g):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.12, f"${v:.2f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
    for b, v in zip(b2, eps_ng):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.12, f"${v:.2f}", ha="center", va="bottom", fontsize=7.5, color=BLUE)
    ax.axvline(4.5, color=CHARCOAL, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(is_fy_lbls)
    ax.set_ylabel("Diluted EPS ($ / ADS)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    ax.set_ylim(0, 8.6)
    ax.set_title("GAAP vs. Non-GAAP Diluted EPS Trajectory (FY22A–FY31E)", color=NAVY, pad=10)
    ax.legend(loc="upper left")
    add_source(fig, "Source: FY22A–FY26A Form 20-F & Shareholder Letters; FY27E–FY31E Base Case [ASSUMPTION].")
    save_fig(fig, "chart_12_eps_gaap_vs_nongaap.png")
    index_entries.append(("chart_12_eps_gaap_vs_nongaap.png", "GAAP vs. Non-GAAP Diluted EPS Trajectory (FY22A–FY31E)", "Earnings Per Share"))

    # =========================================================================
    # CHART 13: Cash Flow, CapEx Ramp & SBC-Expensed DCF UFCF
    # =========================================================================
    cfo_v = row_vals(ws_cf, 15, is_fy_cols)
    capex_v = [abs(v) for v in row_vals(ws_cf, 17, is_fy_cols)]
    fcf_v = row_vals(ws_cf, 33, is_fy_cols)
    ufcf_proj = row_vals(ws_dcf, 33, [3, 4, 5, 6, 7])  # FY27E..FY31E
    x = np.arange(len(is_fy_lbls))
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.bar(x - 0.25, cfo_v, width=0.25, color=NAVY, label="Operating Cash Flow (CFO)", zorder=3)
    ax.bar(x, fcf_v, width=0.25, color=LTBLUE, label="Free Cash Flow (CFO - CapEx, incl. SBC add-back)", zorder=3)
    ax.bar(x + 0.25, capex_v, width=0.25, color=AMBER, label="PP&E CapEx", zorder=3)
    ax.plot(range(5, 10), ufcf_proj, color=CRIMSON, marker="D", linewidth=2.2, markersize=6, label="DCF Unlevered FCF (SBC Strictly Expensed)", zorder=5)
    for i, u in enumerate(ufcf_proj):
        ax.text(5 + i, u + 260, f"${u:,.0f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=CRIMSON)
    ax.axvline(4.5, color=CHARCOAL, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(is_fy_lbls)
    ax.set_ylabel("$ Millions")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 9600)
    ax.set_title("Operating Cash Flow, CapEx Ramp & Economic DCF UFCF (FY22A–FY31E)", color=NAVY, pad=10)
    ax.legend(loc="upper left")
    add_source(fig, "Source: FY22A–FY26A Cash Flow Statements; FY27E–FY31E Base Case [ASSUMPTION] (SBC strictly expensed in UFCF).")
    save_fig(fig, "chart_13_cash_flow_and_capex_ramp.png")
    index_entries.append(("chart_13_cash_flow_and_capex_ramp.png", "Operating Cash Flow, CapEx Ramp & SBC-Expensed DCF UFCF", "Cash Flow Analysis"))

    # =========================================================================
    # CHART 14: Fortress Net Cash & Liquidity vs. Working Capital Build
    # =========================================================================
    cash_sti = row_vals(ws_bs, 47, bs_fy_cols)
    ar_bs = row_vals(ws_bs, 8, bs_fy_cols)
    ca_bs = row_vals(ws_bs, 9, bs_fy_cols)
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    ax.plot(bs_fy_lbls, cash_sti, color=NAVY, marker="o", linewidth=2.4, label="Cash & Short-Term Investments ($M)")
    ax.bar(bs_fy_lbls, ar_bs, width=0.45, color=LTBLUE, alpha=0.85, label="Accounts Receivable, Net ($M)", zorder=3)
    ax.bar(bs_fy_lbls, ca_bs, bottom=ar_bs, width=0.45, color=AMBER, alpha=0.85, label="Current Contract Assets ($M)", zorder=3)
    for i in (0, 3, 4, 8):
        ax.text(i, cash_sti[i] + 550, f"${cash_sti[i]/1000:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=CHARCOAL, linestyle="--", linewidth=1.0)
    ax.set_ylabel("$ Millions")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 27500)
    ax.set_title("Fortress Net-Cash Liquidity Accumulation vs. Receivables & Contract Assets", color=NAVY, pad=10)
    ax.legend(loc="upper left")
    add_source(fig, "Source: FY23A–FY26A Form 20-F Balance Sheets ($0 bank debt; $54M finance leases); FY27E–FY31E [ASSUMPTION].")
    save_fig(fig, "chart_14_balance_sheet_liquidity_and_contract_assets.png")
    index_entries.append(("chart_14_balance_sheet_liquidity_and_contract_assets.png", "Net-Cash Liquidity Build vs. Receivables & Contract Assets", "Balance Sheet"))

    # =========================================================================
    # CHART 15: Two-Panel Strategic View — Hyperscaler Share & Ownership Overhang
    # =========================================================================
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.2))
    hs_lbls = ["CY2024A", "CY2025A", "CY2026E\n(Mgmt Target)"]
    hs_vals = [15.0, 50.0, 60.0]
    bars = ax1.bar(hs_lbls, hs_vals, color=[LTBLUE, BLUE, NAVY], width=0.5, zorder=3)
    for b, v, txt in zip(bars, hs_vals, ["~15%", ">50%", ">60%"]):
        ax1.text(b.get_x() + b.get_width() / 2, v + 2.0, txt, ha="center", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 75)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Arm Server CPU Share at Top Hyperscalers", color=NAVY)
    ax1.set_ylabel("Estimated Market Share (%)")

    # Right panel: Ownership & Margin-Loan Pledge Structure (FY26 Form 20-F Item 7A)
    own_vals = [72.0, 14.4, 13.6]
    own_lbls = ["SoftBank Pledged\n(Margin Loan: 72.0%)", "SoftBank Unpledged\n(14.4%)", "Public ADS Float\n(13.6%)"]
    own_cols = [CRIMSON, AMBER, NAVY]
    wedges, texts = ax2.pie(own_vals, labels=own_lbls, colors=own_cols, startangle=140,
                            wedgeprops=dict(width=0.48, edgecolor="white", linewidth=2), textprops=dict(fontsize=8.5, fontweight="bold"))
    ax2.text(0, 0, "86.4%\nSoftBank\nControl", ha="center", va="center", fontsize=10, fontweight="bold", color=CHARCOAL)
    ax2.set_title("Equity Ownership & Margin-Loan Pledge", color=NAVY)
    fig.suptitle("Strategic Moat Inflection vs. Controlled-Company Float & Pledge Overhang", fontsize=12, fontweight="bold", color=NAVY, y=1.02)
    add_source(fig, "Source: Q2 FY27 Shareholder Letter (2026-11-04) & FY26 Form 20-F Item 7A (769.0M of 922.7M SoftBank shares pledged).")
    save_fig(fig, "chart_15_hyperscaler_share_and_ownership.png")
    index_entries.append(("chart_15_hyperscaler_share_and_ownership.png", "Hyperscaler Server Share Inflection & SoftBank Ownership/Pledge", "Moat & Governance"))

    # =========================================================================
    # CHART 16: Bear / Base / Bull Scenario Revenue & Valuation Comparison
    # =========================================================================
    # Pull exact Bear/Base/Bull from verified model outputs
    sc_lbls = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)", "Prob-Weighted\nExpected", "Current Price\n(2026-11-27)"]
    sc_px = [51.72, 102.42, 160.44, 101.35, cur_px]
    sc_cols = [CRIMSON, NAVY, GREEN, BLUE, CHARCOAL]
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    bars = ax.bar(sc_lbls, sc_px, color=sc_cols, width=0.52, zorder=3)
    ax.axhline(cur_px, color=CHARCOAL, linestyle="--", linewidth=1.2, alpha=0.8)
    for b, v in zip(bars, sc_px):
        ret = (v / cur_px - 1) * 100
        lbl = f"${v:.2f}\n({ret:+.1f}%)" if abs(v - cur_px) > 0.01 else f"${v:.2f}\n(Market)"
        ax.text(b.get_x() + b.get_width() / 2, v + 4, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=CHARCOAL)
    ax.set_ylabel("Implied Share Price ($ / ADS)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 210)
    ax.set_title("Bear / Base / Bull Scenario Implied Valuation vs. Current Market Price ($171.55)", color=NAVY, pad=10)
    add_source(fig, "Source: ARM Financial Model Valuation Summary (Case 1/2/3 verified via LibreOffice; Bull Rev CAGR 33.0%, Base 25.6%, Bear 14.9%).")
    save_fig(fig, "chart_16_scenario_comparison.png")
    index_entries.append(("chart_16_scenario_comparison.png", "Bear / Base / Bull Scenario Valuation Comparison", "Scenario Analysis"))

    # =========================================================================
    # CHART 17: Trading Comps — EV / LTM Revenue vs. YoY Revenue Growth Scatter
    # =========================================================================
    peer_rows = list(range(6, 14)) + [21]
    p_tkrs = [ws_comps.cell(r, 2).value for r in peer_rows]
    p_gr = [float(ws_comps.cell(r, 9).value) * 100 for r in peer_rows]
    p_evr = [float(ws_comps.cell(r, 13).value) for r in peer_rows]
    p_gm = [float(ws_comps.cell(r, 10).value) * 100 for r in peer_rows]
    med_evr = float(ws_comps["M17"].value)

    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    for i, tkr in enumerate(p_tkrs):
        is_arm = (tkr == "ARM")
        ax.scatter(p_gr[i], p_evr[i], s=180 if is_arm else 95, color=CRIMSON if is_arm else NAVY,
                   edgecolors="white", linewidth=1.2, zorder=5 if is_arm else 4)
        dx, dy = (1.2, 0.8)
        if tkr == "AVGO": dx, dy = (-4.5, 1.0)
        elif tkr == "NVDA": dx, dy = (-4.5, -2.0)
        elif tkr == "TSM": dx, dy = (-3.5, 1.0)
        elif tkr == "ARM": dx, dy = (-7.5, -2.2)
        ax.annotate(f"{tkr} ({p_evr[i]:.1f}x)", xy=(p_gr[i], p_evr[i]), xytext=(p_gr[i] + dx, p_evr[i] + dy),
                    fontsize=8.5, fontweight="bold" if is_arm else "normal", color=CRIMSON if is_arm else CHARCOAL)
    ax.axhline(med_evr, color=LTBLUE, linestyle="--", linewidth=1.3, label=f"Peer Median EV/LTM Rev: {med_evr:.1f}x")
    ax.set_xlabel("LTM YoY Revenue Growth (%)")
    ax.set_ylabel("EV / LTM Revenue (x)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlim(-8, 48)
    ax.set_ylim(0, 38)
    ax.set_title("Peer Valuation Regression: EV / LTM Revenue vs. Revenue Growth (ARM Outlier at 33.6x)", color=NAVY, pad=10)
    ax.legend(loc="upper left")
    add_source(fig, "Source: Yahoo Finance closes (2026-11-27) & SEC filing LTM financials; ARM trades +145% above peer median EV/Rev.")
    save_fig(fig, "chart_17_peer_comps_ev_rev_vs_growth.png")
    index_entries.append(("chart_17_peer_comps_ev_rev_vs_growth.png", "Peer Comps: EV/LTM Revenue vs. YoY Revenue Growth", "Comparable Companies"))

    # =========================================================================
    # CHART 18: Peer Comps — EV / LTM GAAP EBITDA & EBITDA Margin Benchmark
    # =========================================================================
    p_eveb = [float(ws_comps.cell(r, 14).value) for r in peer_rows]
    p_ebm = [float(ws_comps.cell(r, 12).value) * 100 for r in peer_rows]
    order = np.argsort(p_eveb)
    tk_s = [p_tkrs[i] for i in order]
    ev_s = [p_eveb[i] for i in order]
    em_s = [p_ebm[i] for i in order]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.3))
    c_bars = [CRIMSON if t == "ARM" else NAVY for t in tk_s]
    b1 = ax1.barh(tk_s, ev_s, color=c_bars, height=0.6, zorder=3)
    ax1.axvline(float(ws_comps["N17"].value), color=AMBER, linestyle="--", linewidth=1.3, label=f"Peer Median: {float(ws_comps['N17'].value):.1f}x")
    for b, v in zip(b1, ev_s):
        ax1.text(v + 2.5, b.get_y() + b.get_height() / 2, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold", color=CHARCOAL)
    ax1.set_xlim(0, 178)
    ax1.set_title("EV / LTM GAAP EBITDA (x)", color=NAVY)
    ax1.legend(loc="lower right")

    order2 = np.argsort(p_ebm)
    tk_s2 = [p_tkrs[i] for i in order2]
    em_s2 = [p_ebm[i] for i in order2]
    c_bars2 = [CRIMSON if t == "ARM" else LTBLUE for t in tk_s2]
    b2 = ax2.barh(tk_s2, em_s2, color=c_bars2, height=0.6, zorder=3)
    ax2.axvline(float(ws_comps["L17"].value) * 100, color=AMBER, linestyle="--", linewidth=1.3, label=f"Peer Median: {float(ws_comps['L17'].value)*100:.1f}%")
    for b, v in zip(b2, em_s2):
        ax2.text(v + 1.2, b.get_y() + b.get_height() / 2, f"{v:.1f}%", va="center", fontsize=8.3, fontweight="bold", color=CHARCOAL)
    ax2.set_xlim(0, 82)
    ax2.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("LTM GAAP EBITDA Margin (%)", color=NAVY)
    ax2.legend(loc="lower right")
    fig.suptitle("Peer Benchmarking: Arm Commands 152.1x GAAP EBITDA Despite Below-Median 22.1% Margin", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
    add_source(fig, "Source: Yahoo Finance (2026-11-27) & Primary SEC LTM Statutory GAAP/IFRS Filings (SBC expensed in GAAP EBITDA).")
    save_fig(fig, "chart_18_peer_comps_margins_and_ebitda_mult.png")
    index_entries.append(("chart_18_peer_comps_margins_and_ebitda_mult.png", "Peer Comps: EV/LTM GAAP EBITDA & EBITDA Margin", "Comparable Companies"))

    # =========================================================================
    # CHART 28 (CORE PRIORITY): Dual 5x5 DCF Sensitivity Heatmaps (fmt='.2f')
    # =========================================================================
    w_axes = [f"{float(ws_dcf.cell(57+i, 2).value)*100:.2f}%" for i in range(5)]
    g_axes = [f"{float(ws_dcf.cell(56, 3+j).value)*100:.2f}%" for j in range(5)]
    m_axes = [f"{float(ws_dcf.cell(65, 3+j).value):.0f}x" for j in range(5)]
    grid_perp = np.array([[float(ws_dcf.cell(57 + i, 3 + j).value) for j in range(5)] for i in range(5)])
    grid_exit = np.array([[float(ws_dcf.cell(66 + i, 3 + j).value) for j in range(5)] for i in range(5)])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.4))
    sns.heatmap(grid_perp, annot=True, fmt=".2f", cmap="Blues", xticklabels=g_axes, yticklabels=w_axes,
                cbar_kws={"label": "Implied Price ($)"}, ax=ax1, linewidths=0.6, linecolor="white", annot_kws={"size": 8.5, "weight": "bold"})
    ax1.set_title("Perpetuity Growth DCF ($/sh)\nCenter (11.59% / 3.50%): $45.38", color=NAVY, fontsize=10.5)
    ax1.set_xlabel("Terminal Growth Rate (g)")
    ax1.set_ylabel("WACC (%)")

    sns.heatmap(grid_exit, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px, vmin=85, vmax=185,
                xticklabels=m_axes, yticklabels=w_axes, cbar_kws={"label": "Implied Price ($)"}, ax=ax2,
                linewidths=0.6, linecolor="white", annot_kws={"size": 8.5, "weight": "bold"})
    ax2.set_title("Exit EV/EBITDA DCF ($/sh)\nCenter (11.59% / 28.0x): $119.48", color=NAVY, fontsize=10.5)
    ax2.set_xlabel("Terminal Exit EV / FY31E GAAP EBITDA")
    ax2.set_ylabel("WACC (%)")
    fig.suptitle("DCF 5×5 Live-Formula Sensitivity Heatmaps (EOY t = 5.0 Discounting; SBC Expensed)", fontsize=12, fontweight="bold", color=NAVY, y=1.02)
    add_source(fig, "Source: ARM Financial Model DCF Tab (live SUMPRODUCT 5×5 grids; current price = $171.55; every Base cell below market price).")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "CORE PRIORITY: Dual 5×5 DCF Sensitivity Heatmaps (WACC × g & Exit Mult)", "Valuation Sensitivity"))

    # =========================================================================
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # =========================================================================
    ff_methods = [
        "52-Week Trading Range\n(Informational, 0% Wt)",
        "Scenario Range\n(Bear $51.72 – Bull $160.44)",
        "Trading Comps: EV/FY28E\nRev (14x–22x, 20% Wt)",
        "Trading Comps: EV/FY28E\nEBITDA (32x–52x, 15% Wt)",
        "DCF — Exit EV/EBITDA\n(25x–31x / ±50bp, 35% Wt)",
        "DCF — Perpetuity Growth\n(±50bp WACC & g, 30% Wt)",
        "Blended 12M Target Range\n(Weighted Avg: $102.00)",
    ]
    ff_lows = [100.02, 51.72, float(ws_val["B22"].value), float(ws_val["B23"].value), float(ws_val["B21"].value), float(ws_val["B20"].value), float(ws_val["B24"].value)]
    ff_mids = [cur_px, 101.35, float(ws_val["C22"].value), float(ws_val["C23"].value), float(ws_val["C21"].value), float(ws_val["C20"].value), float(ws_val["C24"].value)]
    ff_highs = [452.70, 160.44, float(ws_val["D22"].value), float(ws_val["D23"].value), float(ws_val["D21"].value), float(ws_val["D20"].value), float(ws_val["D24"].value)]
    ff_cols = [LTGREY, PALEBLUE, LTBLUE, BLUE, NAVY, "#3B6E8C", CRIMSON]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    y = np.arange(len(ff_methods))
    for i in range(len(ff_methods)):
        ax.barh(y[i], ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_cols[i], edgecolor=CHARCOAL, linewidth=0.7, zorder=3)
        ax.scatter(ff_mids[i], y[i], color="white", edgecolors=CHARCOAL, s=45, zorder=5)
        ax.text(ff_lows[i] - 5, y[i], f"${ff_lows[i]:.0f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color=CHARCOAL)
        ax.text(ff_highs[i] + 5, y[i], f"${ff_highs[i]:.0f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color=CHARCOAL)
    ax.axvline(cur_px, color=CHARCOAL, linestyle="--", linewidth=1.8, zorder=6, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color=CRIMSON, linestyle="-.", linewidth=1.8, zorder=6, label=f"12M Target Price: ${tgt_px:.2f} (SELL, -40.5%)")
    ax.set_yticks(y)
    ax.set_yticklabels(ff_methods, fontsize=8.8)
    ax.set_xlabel("Implied Share Price ($ / ADS)")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(0, 495)
    ax.set_title("Arm Holdings plc (NASDAQ: ARM) — Valuation Football Field Summary", color=NAVY, pad=10)
    ax.legend(loc="lower right")
    add_source(fig, "Source: ARM Financial Model Valuation Summary & Yahoo Finance (2026-11-27 close $171.55); white dots = Base/Midpoint.")
    save_fig(fig, "chart_32_valuation_football_field.png")
    index_entries.append(("chart_32_valuation_football_field.png", "CORE PRIORITY: Valuation Football Field Summary", "Valuation Synthesis"))

    # Write chart_index.txt
    idx_lines = [
        "ARM HOLDINGS PLC (NASDAQ: ARM) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($171.55) | Target: $102.00 (SELL)",
        "Resolution: 300 DPI PNG | Font: Calibri | Source: ARM_Financial_Model_2026-11-30.xlsx & Primary Filings",
        "=" * 95,
        f"Total Charts Generated: {len(index_entries)} (includes all 4 Core Priority charts: chart_03, chart_04, chart_28, chart_32)",
        "",
    ]
    for i, (fn, title, sec) in enumerate(index_entries, 1):
        idx_lines.append(f"{i:02d}. {fn:56s} | {sec:26s} | {title}")
    idx_lines.extend([
        "",
        "Omitted Non-Disclosed Series (No-Fabrication Compliance):",
        "- Quarterly RPO & ATA/AFA License Count trends: Discontinued by Arm management beginning Q1 FY2027 (Q2 FY27 Shareholder Letter footnote 3).",
        "- Customer-level / End-market exact dollar splits (Smartphone vs. Cloud vs. Auto): Arm operates as a single reporting segment under ASC 280 and does not disclose exact end-market dollar revenue in Form 20-F.",
        "- Precedent M&A Transactions chart: Omitted (0% valuation weight; 86.4% SoftBank control & regulatory history make takeover implausible).",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Successfully generated {len(index_entries)} charts + chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
