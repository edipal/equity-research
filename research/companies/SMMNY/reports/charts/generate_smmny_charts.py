#!/usr/bin/env python3
"""
Task 4: Institutional 300 DPI Chart Generator for Siemens Healthineers AG (SHL.DE / SMMNY)
Reads all financial & valuation data directly from LibreOffice-recalculated
SMMNY_Financial_Model_2026-11-30.xlsx (data_only=True) + verified market CSVs.
Generates 23 institutional 300 DPI PNGs + chart_index.txt.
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

ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = ROOT / "research/companies/SMMNY/models/SMMNY_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "research/companies/SMMNY/data"
OUT_DIR = ROOT / "research/companies/SMMNY/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2B8C8C"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8


def finalize(fig, filename: str, source_text: str) -> Path:
    clean_src = source_text.replace("`", "")
    fig.text(0.01, 0.01, f"Source: {clean_src}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.04, 1, 0.98))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify readable image
    with Image.open(out) as im:
        w, h = im.size
        assert w > 800 and h > 400, f"Chart {filename} too small: {w}x{h}"
    return out


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    scen_audit = json.loads((DATA_DIR / "scenario_audit_summary.json").read_text())

    years = [ws_is.cell(3, c).value for c in range(2, 11)]
    yrs_short = [y.replace("FY20", "FY") for y in years]
    fc_split = 3.5  # vertical line between FY26A (idx 3) and FY27E (idx 4)

    def row_vals(ws, r, c1=2, c2=10):
        return [float(ws.cell(r, c).value or 0.0) for c in range(c1, c2 + 1)]

    rev_tot = row_vals(ws_is, 4)
    rev_g = [None] + [float(ws_is.cell(5, c).value) * 100 for c in range(3, 11)]
    gp = row_vals(ws_is, 7)
    gm = [x * 100 for x in row_vals(ws_is, 8)]
    rd = row_vals(ws_is, 9)
    rd_pct = [x * 100 for x in row_vals(ws_is, 10)]
    sga = row_vals(ws_is, 11)
    sga_pct = [x * 100 for x in row_vals(ws_is, 12)]
    ebit = row_vals(ws_is, 14)
    ebit_m = [x * 100 for x in row_vals(ws_is, 15)]
    adj_ebit_m = [x * 100 for x in row_vals(ws_is, 39)]
    ebitda = row_vals(ws_is, 33)
    ebitda_m = [x * 100 for x in row_vals(ws_is, 34)]
    eps_ifrs = row_vals(ws_is, 29)
    eps_adj = row_vals(ws_is, 40)

    cfo = row_vals(ws_cf, 15)
    capex = [-x for x in row_vals(ws_cf, 17)]
    lease_capex = [-x for x in row_vals(ws_cf, 13)]
    fcf = row_vals(ws_cf, 20)
    fcf_m = [x * 100 for x in row_vals(ws_cf, 21)]

    gross_debt = row_vals(ws_bs, 41)
    net_debt = row_vals(ws_bs, 42)
    nd_ebitda = row_vals(ws_bs, 43)

    # Working capital days
    ar = row_vals(ws_bs, 6)
    inv = row_vals(ws_bs, 8)
    ap = row_vals(ws_bs, 22)
    cogs = row_vals(ws_is, 6)
    dso = [ar[i] / rev_tot[i] * 365 for i in range(9)]
    dio = [inv[i] / cogs[i] * 365 for i in range(9)]
    dpo = [ap[i] / cogs[i] * 365 for i in range(9)]

    # Segments & Geos
    seg_img = row_vals(ws_rev, 5)
    seg_var = row_vals(ws_rev, 7)
    seg_at = row_vals(ws_rev, 9)
    seg_diag = row_vals(ws_rev, 15)

    geo_am = row_vals(ws_rev, 26)
    geo_em = row_vals(ws_rev, 28)
    geo_apj = row_vals(ws_rev, 30)
    geo_cn = row_vals(ws_rev, 32)

    px_curr = float(ws_val["C6"].value)
    px_tgt = float(ws_val["C8"].value)
    adr_curr = float(ws_val["D6"].value)
    adr_tgt = float(ws_val["D8"].value)
    fx_rate = float(ws_dcf["G5"].value)

    index_lines = [
        "SIEMENS HEALTHINEERS AG (XETRA: SHL.DE / OTCMKTS: SMMNY) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "=" * 90,
        "",
    ]

    def log_chart(fig_num: int, fn: str, section: str, title: str, src: str):
        index_lines.append(f"Figure {fig_num:02d} | {fn}")
        index_lines.append(f"  Section: {section}")
        index_lines.append(f"  Title:   {title}")
        index_lines.append(f"  Source:  {src}")
        index_lines.append("")

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M SHL.DE vs. DAX Indexed + 12M Target)
    # -------------------------------------------------------------------------
    shl_df = pd.read_csv(DATA_DIR / "SHL_DE_price_5y.csv", index_col=0, parse_dates=True)
    dax_df = pd.read_csv(DATA_DIR / "gdaxi_5y.csv", index_col=0, parse_dates=True)
    shl_df.index = pd.to_datetime(shl_df.index, utc=True).tz_convert(None)
    dax_df.index = pd.to_datetime(dax_df.index, utc=True).tz_convert(None)
    shl_24 = shl_df[(shl_df.index >= "2024-11-27") & (shl_df.index <= "2026-11-27")]["Close"].dropna()
    dax_24 = dax_df[(dax_df.index >= "2024-11-27") & (dax_df.index <= "2026-11-27")]["Close"].dropna()
    merged = pd.concat([shl_24.rename("SHL"), dax_24.rename("DAX")], axis=1).ffill().dropna()
    dax_rebased = merged["DAX"] / merged["DAX"].iloc[0] * merged["SHL"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(merged.index, merged["SHL"], color=NAVY, lw=2.2, label="Siemens Healthineers (SHL.DE, €)")
    ax.plot(merged.index, dax_rebased, color=GREY, lw=1.5, ls="--", label="DAX Index (^GDAXI, Rebased to SHL.DE)")
    ax.axhline(px_tgt, color=GREEN, lw=1.6, ls=":", label=f"12M Target: €{px_tgt:.2f} (${adr_tgt:.2f} ADR, +18.3%)")
    ax.scatter([merged.index[-1]], [px_curr], color=RED, s=45, zorder=5)
    ax.annotate(f"Close: €{px_curr:.2f}\n(${adr_curr:.2f} ADR)", xy=(merged.index[-1], px_curr),
                xytext=(-95, -28), textcoords="offset points", fontsize=8.5, fontweight="bold",
                color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
    ax.set_ylabel("Share Price (EUR)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 1 — SHL.DE 24M Performance vs. DAX", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily closes 2024-11-27 to 2026-11-27; draft model target.")
    log_chart(1, "chart_01_stock_price_performance.png", "Page 1 Summary", "SHL.DE 24M Stock Price Performance vs. DAX", "yfinance through 2026-11-27")

    # -------------------------------------------------------------------------
    # CHART 02: Revenue & YoY Growth (FY23A-FY31E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(yrs_short))
    colors = [NAVY]*4 + [SKY]*5
    bars = ax1.bar(x, [v/1000 for v in rev_tot], width=0.58, color=colors, edgecolor="white")
    ax1.axvline(fc_split, color="#595959", ls="--", lw=1.1)
    ax1.text(fc_split + 0.12, max(rev_tot)/1000 * 1.07, "Forecast [ASSUMPTION] →", fontsize=8.5, color="#595959", fontweight="bold")
    for b in bars:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.4, f"€{b.get_height():.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Consolidated Revenue (€ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_tot)/1000 * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs_short, fontsize=9)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.2, label="YoY Revenue Growth (%)")
    for xi, gv in zip(x[1:], rev_g[1:]):
        ax2.text(xi, gv + 0.4, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 10.5); ax2.grid(False)
    ax1.set_title("Figure 2 — Consolidated Revenue & YoY Growth (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finalize(fig, "chart_02_revenue_growth.png", "Audited AR 2024 & AR 2026 (IFRS); FY27E–FY31E draft model (Base Case [ASSUMPTION]).")
    log_chart(2, "chart_02_revenue_growth.png", "Financial Analysis", "Consolidated Revenue & YoY Growth", "AR 2024/2026 & Model")

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Segment — Stacked Area (FY23A-FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.stackplot(
        x,
        [v/1000 for v in seg_img],
        [v/1000 for v in seg_var],
        [v/1000 for v in seg_at],
        [v/1000 for v in seg_diag],
        labels=["Imaging (CT, MRI, MI, X-Ray)", "Varian (Precision Therapy)", "Adv. Therapies & Ultrasound (PT)", "Diagnostics (Olyrian)"],
        colors=[NAVY, BLUE, TEAL, ORANGE],
        alpha=0.90,
    )
    ax.axvline(fc_split, color="#333333", ls="--", lw=1.2)
    ax.text(fc_split + 0.12, 31.8, "Projected [ASSUMPTION] →", fontsize=9, fontweight="bold", color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(yrs_short, fontsize=9)
    ax.set_ylabel("Segment Revenue (€ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 35)
    ax.set_title("Figure 3 — Revenue Mix by Operating Segment (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_03_revenue_by_product_stacked_area.png", "AR 2024/2026 Note 29 (FY26 3-seg structure; excl. minor eliminations); FY27E–FY31E draft model [ASSUMPTION].")
    log_chart(3, "chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core ⭐)", "Revenue by Operating Segment (Stacked Area)", "AR 2026 & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography — Stacked Bar (FY23A-FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.60
    b1 = np.array(geo_am)/1000; b2 = np.array(geo_em)/1000; b3 = np.array(geo_apj)/1000; b4 = np.array(geo_cn)/1000
    ax.bar(x, b1, w, label="Americas (86% US)", color=NAVY)
    ax.bar(x, b2, w, bottom=b1, label="EMEA (incl. Germany)", color=BLUE)
    ax.bar(x, b3, w, bottom=b1+b2, label="Asia Pacific Japan (incl. India)", color=SKY)
    ax.bar(x, b4, w, bottom=b1+b2+b3, label="China", color=ORANGE)
    ax.axvline(fc_split, color="#333333", ls="--", lw=1.2)
    ax.text(fc_split + 0.12, 31.8, "Projected [ASSUMPTION] →", fontsize=9, fontweight="bold", color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(yrs_short, fontsize=9)
    ax.set_ylabel("Geographic Revenue (€ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 35)
    ax.set_title("Figure 4 — Revenue by Geographic Region (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_04_revenue_by_geography_stacked_bar.png", "AR 2024 p.15 & AR 2026 Note 28; FY27E–FY31E draft model [ASSUMPTION].")
    log_chart(4, "chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core ⭐)", "Revenue by Geography (Stacked Bar)", "AR 2026 & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 05: Segment Profitability Comparison (FY25A vs FY26A Adj EBIT & Margin)
    # -------------------------------------------------------------------------
    segs = ["Imaging", "Precision Therapy\n(Total)", "therein:\nVarian", "Diagnostics\n(Olyrian)", "Group\nAdjusted EBIT"]
    m25 = [23.2, 14.8, 17.2, 7.7, 16.5]
    m26 = [23.1, 14.9, 16.9, 3.2, 16.2]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    xs = np.arange(len(segs))
    b_25 = ax.bar(xs - 0.19, m25, 0.36, label="FY2025A", color=SKY)
    b_26 = ax.bar(xs + 0.19, m26, 0.36, label="FY2026A", color=NAVY)
    for bars_g, c in [(b_25, BLUE), (b_26, NAVY)]:
        for b in bars_g:
            ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.4, f"{b.get_height():.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=c)
    ax.set_xticks(xs); ax.set_xticklabels(segs, fontsize=9)
    ax.set_ylabel("Management Adjusted EBIT Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 27.5)
    ax.set_title("Figure 5 — Segment Adjusted EBIT Margin Divergence (FY2025A vs. FY2026A)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_05_segment_ebit_margin_comparison.png", "Siemens Healthineers Q4 FY2026 Earnings Release (p. 6) & Annual Report 2026 Note 29.")
    log_chart(5, "chart_05_segment_ebit_margin_comparison.png", "Company Overview", "Segment Adjusted EBIT Margin Divergence", "Q4 FY2026 Release")

    # -------------------------------------------------------------------------
    # CHART 06: Corporate History & 2026-2028 Transformation Timeline
    # -------------------------------------------------------------------------
    milestones = [
        ("2018", "Frankfurt IPO\n(€28/sh, 15% float)"),
        ("2021", "Varian $16.4B Close\nDAX-40 & NAEOTOM Alpha"),
        ("2023", "Diagnostics Transf.\n(>€400M savings)"),
        ("Nov 2025", "CMD 'Elevating' &\nSiemens Deconsol. Plan"),
        ("Nov 2026", "Olyrian Carve-Out &\n34.1% Spin-Off Terms"),
        ("Feb–Spr 2027", "ASM Vote, Rebrand\n'Healthineers', 67% Float"),
        ("Mid-2028", "Olyrian Diagnostics\nStandalone Separation"),
    ]
    fig, ax = plt.subplots(figsize=(9.4, 3.8))
    ax.axhline(0, color=NAVY, lw=2.5, zorder=1)
    xm = np.arange(len(milestones))
    for i, (yr, desc) in enumerate(milestones):
        col = ORANGE if i >= 4 else NAVY
        ax.scatter([i], [0], s=140, color=col, zorder=3, edgecolor="white", lw=1.5)
        y_off = 0.42 if i % 2 == 0 else -0.45
        va = "bottom" if y_off > 0 else "top"
        ax.plot([i, i], [0, y_off * 0.72], color=col, lw=1.2)
        ax.text(i, y_off, f"{yr}\n{desc}", ha="center", va=va, fontsize=8.2, fontweight="bold",
                color=col, bbox=dict(boxstyle="round,pad=0.3", facecolor="#F2F6FA" if i < 4 else "#FFF4EC", edgecolor=col, lw=0.8))
    ax.set_xlim(-0.7, len(milestones) - 0.3); ax.set_ylim(-1.15, 1.15)
    ax.axis("off")
    ax.set_title("Figure 6 — Siemens Healthineers Strategic Evolution & 2026–2028 Catalysts", fontsize=12, fontweight="bold", pad=8)
    finalize(fig, "chart_06_milestones_timeline.png", "Siemens Healthineers Annual Reports 2018–2026, Q4 FY2026 Release (Nov 5, 2026), Siemens AG Release (Nov 12, 2026).")
    log_chart(6, "chart_06_milestones_timeline.png", "Company History", "Strategic Milestones & 2026-2028 Transformation Timeline", "Company Filings & Press Releases")

    # -------------------------------------------------------------------------
    # CHART 08: Recurring Revenue Mix & Book-to-Bill Resilience
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    cats = ["Imaging &\nPrecision Therapy", "Diagnostics\n(Olyrian)", "Consolidated\nGroup (Blended)"]
    rec_pct = [50, 90, 58]
    non_rec = [50, 10, 42]
    xc = np.arange(len(cats))
    ax1.bar(xc, rec_pct, 0.55, color=NAVY, label="Recurring (Service/Reagents/AI/VP)")
    ax1.bar(xc, non_rec, 0.55, bottom=rec_pct, color=LGREY, label="Capital Equipment")
    for i, r in enumerate(rec_pct):
        ax1.text(i, r/2, f"~{r}%", ha="center", va="center", color="white", fontweight="bold", fontsize=10)
    ax1.set_xticks(xc); ax1.set_xticklabels(cats, fontsize=8.5)
    ax1.set_ylabel("Revenue Mix (%)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Recurring Revenue Quality (CMD 2025)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower center", bbox_to_anchor=(0.5, -0.26), ncol=1, fontsize=8, frameon=False)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    btb_yrs = ["FY23A", "FY24A", "FY25A", "FY26A", "Q4 FY26A"]
    btb_vals = [1.16, 1.11, 1.15, 1.14, 1.15]
    xb = np.arange(len(btb_yrs))
    bars = ax2.bar(xb, btb_vals, 0.52, color=[BLUE, BLUE, BLUE, NAVY, GREEN])
    ax2.axhline(1.00, color=RED, ls="--", lw=1.2, label="1.00x Neutral Threshold")
    for b in bars:
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 0.015, f"{b.get_height():.2f}x", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_xticks(xb); ax2.set_xticklabels(btb_yrs, fontsize=8.5)
    ax2.set_ylim(0.85, 1.28)
    ax2.set_ylabel("Equipment Book-to-Bill (x)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Equipment Book-to-Bill Track Record", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", fontsize=8, frameon=True, facecolor="white")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 7 — Revenue Durability: Recurring Mix & Sustained >1.1x Book-to-Bill", fontsize=12, fontweight="bold", y=1.01)
    finalize(fig, "chart_08_recurring_revenue_value_partnerships.png", "CMD 2025 Presentation (Slide 44), AR 2024 p. 15, Q4 FY2026 Earnings Release (p. 6).")
    log_chart(7, "chart_08_recurring_revenue_value_partnerships.png", "Customers & GTM", "Recurring Revenue Mix & Book-to-Bill", "CMD 2025 & AR 2026")

    # -------------------------------------------------------------------------
    # CHART 10: Gross Profit & Gross Margin Trajectory (FY23A-FY31E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(x, [v/1000 for v in gp], 0.58, color=[NAVY]*4 + [SKY]*5)
    ax1.axvline(fc_split, color="#595959", ls="--", lw=1.1)
    ax1.set_ylabel("Gross Profit (€ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs_short, fontsize=9)
    ax1.set_ylim(0, 15.5)
    ax2 = ax1.twinx()
    ax2.plot(x, gm, color=GREEN, marker="s", lw=2.3, label="IFRS Gross Margin (%)")
    for xi, gmv in zip(x, gm):
        ax2.text(xi, gmv + 0.35, f"{gmv:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=GREEN)
    ax2.set_ylabel("IFRS Gross Margin (%)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(33, 44); ax2.grid(False)
    ax1.set_title("Figure 8 — IFRS Gross Profit & Gross Margin Expansion (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finalize(fig, "chart_10_gross_margin_trajectory.png", "Audited AR 2024 & AR 2026; FY27E–FY31E draft model (Base Case [ASSUMPTION]).")
    log_chart(8, "chart_10_gross_margin_trajectory.png", "Financial Analysis", "IFRS Gross Profit & Gross Margin", "AR 2026 & Income Statement")

    # -------------------------------------------------------------------------
    # CHART 11: IFRS EBIT vs. Adjusted EBIT vs. IFRS EBITDA Margins
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", lw=2.3, label="IFRS EBITDA Margin (%)")
    ax.plot(x, adj_ebit_m, color=BLUE, marker="s", lw=2.1, ls="--", label="Management Adjusted EBIT Margin (Non-GAAP %)")
    ax.plot(x, ebit_m, color=ORANGE, marker="^", lw=2.3, label="IFRS EBIT Margin (SBC & Sep. Costs Expensed %)")
    ax.axvline(fc_split, color="#595959", ls="--", lw=1.1)
    ax.annotate("FY27E ~€600M One-Time\nDeconsol./Carve-Out Trough", xy=(4, ebit_m[4]), xytext=(4.35, 9.6),
                fontsize=8.2, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.1))
    for xi in [0, 3, 4, 8]:
        ax.text(xi, ebitda_m[xi] + 0.5, f"{ebitda_m[xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(xi, ebit_m[xi] - 1.1, f"{ebit_m[xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax.set_xticks(x); ax.set_xticklabels(yrs_short, fontsize=9)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold")
    ax.set_ylim(7.5, 24.5)
    ax.set_title("Figure 9 — GAAP/IFRS vs. Non-GAAP Margin Bridge (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_11_ebit_ebitda_margins.png", "AR 2024/2026 & Q4 FY2026 Slide 28; FY27E–FY31E draft model [ASSUMPTION].")
    log_chart(9, "chart_11_ebit_ebitda_margins.png", "Financial Analysis", "IFRS EBIT, Adjusted EBIT & EBITDA Margin Bridge", "Income Statement Tab")

    # -------------------------------------------------------------------------
    # CHART 12: Cash Flow Generation & Free Cash Flow Margin
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.bar(x - 0.18, [v/1000 for v in cfo], 0.34, color=NAVY, label="Cash from Operations (CFO)")
    ax1.bar(x + 0.18, [v/1000 for v in fcf], 0.34, color=TEAL, label="Management FCF (CFO − CapEx)")
    ax1.axvline(fc_split, color="#595959", ls="--", lw=1.1)
    for xi, fv in zip(x, fcf):
        ax1.text(xi + 0.18, fv/1000 + 0.1, f"€{fv/1000:.1f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=TEAL)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs_short, fontsize=9)
    ax1.set_ylabel("Cash Flow (€ Billions)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 5.6)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", lw=2.0, label="FCF Margin (%)")
    ax2.set_ylabel("FCF Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 16); ax2.grid(False)
    ax1.set_title("Figure 10 — Operating Cash Flow & Management Free Cash Flow (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finalize(fig, "chart_12_free_cash_flow_conversion.png", "AR 2024/2026 Cash Flow Statement; FY27E–FY31E draft model (Base Case [ASSUMPTION]).")
    log_chart(10, "chart_12_free_cash_flow_conversion.png", "Financial Analysis", "CFO & Free Cash Flow Trajectory", "Cash Flow Statement Tab")

    # -------------------------------------------------------------------------
    # CHART 13: 4-Panel Operating Metrics Dashboard (R&D, SG&A, EPS, Deleveraging)
    # -------------------------------------------------------------------------
    fig, axs = plt.subplots(2, 2, figsize=(9.4, 6.2))
    # Panel 1: R&D %
    axs[0,0].plot(x, rd_pct, color=NAVY, marker="o", lw=2.0)
    axs[0,0].axhspan(8.0, 9.0, color=SKY, alpha=0.18, label="CFO Target (8–9%)")
    axs[0,0].axvline(fc_split, color=GREY, ls="--", lw=1)
    axs[0,0].set_title("R&D Intensity (% of Revenue)", fontsize=10, fontweight="bold")
    axs[0,0].set_ylim(7.5, 9.5); axs[0,0].set_xticks(x[::2]); axs[0,0].set_xticklabels(yrs_short[::2], fontsize=8)
    axs[0,0].legend(fontsize=7.5, frameon=False)
    # Panel 2: SG&A %
    axs[0,1].plot(x, sga_pct, color=ORANGE, marker="s", lw=2.0)
    axs[0,1].axvline(fc_split, color=GREY, ls="--", lw=1)
    axs[0,1].set_title("SG&A % of Revenue (FY27 Sep. Spike)", fontsize=10, fontweight="bold")
    axs[0,1].set_ylim(15.0, 20.0); axs[0,1].set_xticks(x[::2]); axs[0,1].set_xticklabels(yrs_short[::2], fontsize=8)
    # Panel 3: EPS (IFRS vs Adj)
    axs[1,0].plot(x, eps_adj, color=NAVY, marker="o", lw=2.0, label="Adj. Basic EPS (€)")
    axs[1,0].plot(x, eps_ifrs, color=TEAL, marker="^", lw=2.0, ls="--", label="IFRS Diluted EPS (€)")
    axs[1,0].axvline(fc_split, color=GREY, ls="--", lw=1)
    axs[1,0].set_title("IFRS Diluted vs. Management Adjusted EPS (€)", fontsize=10, fontweight="bold")
    axs[1,0].set_xticks(x[::2]); axs[1,0].set_xticklabels(yrs_short[::2], fontsize=8)
    axs[1,0].legend(fontsize=7.5, frameon=False)
    # Panel 4: Net Debt / EBITDA Deleveraging
    axs[1,1].bar(x, nd_ebitda, 0.58, color=[NAVY]*4 + [GREEN]*5)
    axs[1,1].axhline(2.5, color=RED, ls="--", lw=1.2, label="Buyback Threshold (≤2.5x)")
    axs[1,1].set_title("Net Financial Debt / IFRS EBITDA (x)", fontsize=10, fontweight="bold")
    axs[1,1].set_xticks(x[::2]); axs[1,1].set_xticklabels(yrs_short[::2], fontsize=8)
    axs[1,1].legend(fontsize=7.5, frameon=False)
    for ax in axs.flat:
        ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.suptitle("Figure 11 — Operating Efficiency, Earnings & Balance-Sheet Deleveraging Dashboard", fontsize=12, fontweight="bold", y=0.99)
    finalize(fig, "chart_13_operating_metrics_dashboard.png", "AR 2024/2026 & draft financial model (Base Case [ASSUMPTION]).")
    log_chart(11, "chart_13_operating_metrics_dashboard.png", "Financial Analysis", "Operating Efficiency & Deleveraging Dashboard", "IS & BS Tabs")

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (FY31E Revenue, EBIT%, Target)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_revs = [scen_audit["Bear"]["fy31_rev"]/1000, scen_audit["Base"]["fy31_rev"]/1000, scen_audit["Bull"]["fy31_rev"]/1000]
    sc_ebits = [scen_audit["Bear"]["fy31_ebit_m"]*100, scen_audit["Base"]["fy31_ebit_m"]*100, scen_audit["Bull"]["fy31_ebit_m"]*100]
    sc_px = [scen_audit["Bear"]["blended_rounded_eur"], scen_audit["Base"]["blended_rounded_eur"], scen_audit["Bull"]["blended_rounded_eur"]]
    sc_cols = [RED, NAVY, GREEN]

    bars1 = ax1.bar(sc_names, sc_revs, 0.52, color=sc_cols, alpha=0.88)
    for b, em in zip(bars1, sc_ebits):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.6, f"€{b.get_height():.1f}B\n({em:.1f}% EBIT)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_ylabel("FY2031E Revenue (€ Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 41)
    ax1.set_title("FY2031E Revenue & IFRS EBIT Margin", fontsize=10.5, fontweight="bold")

    bars2 = ax2.bar(sc_names, sc_px, 0.52, color=sc_cols, alpha=0.88)
    ax2.axhline(px_curr, color="#333333", ls="--", lw=1.4, label=f"Current: €{px_curr:.2f}")
    for b in bars2:
        ret = (b.get_height()/px_curr - 1)*100
        ax2.text(b.get_x()+b.get_width()/2, b.get_height()+1.3, f"€{b.get_height():.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax2.set_ylabel("Implied 12M Target (SHL.DE €)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 86)
    ax2.set_title("Implied Target Price & Return Skew (2.6:1)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    for ax in (ax1, ax2):
        ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.suptitle("Figure 12 — Bear / Base / Bull Scenario Analysis (Live Case 1 / 2 / 3)", fontsize=12, fontweight="bold", y=1.01)
    finalize(fig, "chart_14_scenario_revenue_ebit.png", "Internal draft model (`Scenarios` & `Valuation Summary` tabs, audited LibreOffice Case 1/2/3 [ASSUMPTION]).")
    log_chart(12, "chart_14_scenario_revenue_ebit.png", "Scenario Analysis", "Bear / Base / Bull Revenue, Margin & Target Skew", "Scenarios & Valuation Summary")

    # -------------------------------------------------------------------------
    # CHART 15: Global TAM (~€83B) & SHL Market Position
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    t_segs = ["Diagnostic Imaging\n(38% Share #1)", "In-Vitro Diagnostics\n(12% Share)", "Adv. Therapies &\nProc. US (32% #2)", "Radiation Oncology\n(Varian >60% #1)"]
    shl_s = [12.5, 4.0, 2.8, 4.3]
    rest_tam = [20.5, 30.0, 6.2, 2.7]
    yt = np.arange(len(t_segs))
    ax.barh(yt, shl_s, 0.55, color=NAVY, label="Siemens Healthineers FY26 Revenue (€B)")
    ax.barh(yt, rest_tam, 0.55, left=shl_s, color=LGREY, label="Remaining Global Addressable Market (€B)")
    for i, (s, r) in enumerate(zip(shl_s, rest_tam)):
        ax.text(s + r + 0.6, i, f"TAM ~€{s+r:.0f}B (SHL €{s:.1f}B)", va="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.set_yticks(yt); ax.set_yticklabels(t_segs, fontsize=9)
    ax.set_xlabel("Global Market Size (€ Billions, 2026E)", fontsize=10, fontweight="bold")
    ax.set_xlim(0, 44)
    ax.set_title("Figure 13 — ~€83B Global Addressable Market & Siemens Healthineers Capture", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_15_tam_evolution.png", "Triangulated from CMD 2025 disclosed shares (Slide 6) & AR 2026 segment revenues [ASSUMPTION].")
    log_chart(13, "chart_15_tam_evolution.png", "Market Opportunity", "Global TAM (~€83B) & Segment Penetration", "CMD 2025 & AR 2026")

    # -------------------------------------------------------------------------
    # CHART 16: Competitive Positioning Matrix (Share vs. Margin / Growth)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    pts = [
        ("Imaging\n(€12.5B)", 38, 23.1, 1250, NAVY),
        ("Varian Oncology\n(€4.3B)", 60, 16.9, 430, BLUE),
        ("Adv. Therapies & US\n(€2.8B)", 32, 11.8, 280, TEAL),
        ("Diagnostics / Olyrian\n(€4.0B — Carve-Out)", 12, 3.2, 400, ORANGE),
    ]
    for lbl, sx, sy, sz, col in pts:
        ax.scatter([sx], [sy], s=sz*0.95, color=col, alpha=0.82, edgecolor="white", lw=1.8)
        dy = -2.8 if sy > 20 else 2.2
        ax.text(sx, sy + dy, f"{lbl}\n({sx}% Share | {sy:.1f}% EBIT)", ha="center", va="center", fontsize=8.5, fontweight="bold", color=col)
    ax.axhline(15.0, color=GREY, ls="--", lw=1.0); ax.axvline(25.0, color=GREY, ls="--", lw=1.0)
    ax.text(46, 25.0, "SYNERGETIC CORE\n(High Share, High Margin)", fontsize=8.5, fontweight="bold", color=NAVY, ha="center")
    ax.text(13, 8.5, "CARVE-OUT CANDIDATE\n(Sub-Scale Margin)", fontsize=8.2, fontweight="bold", color=ORANGE, ha="center")
    ax.set_xlabel("Disclosed Global Market Share (%, CMD 2025)", fontsize=10, fontweight="bold")
    ax.set_ylabel("FY2026A Segment Adjusted EBIT Margin (%)", fontsize=10, fontweight="bold")
    ax.set_xlim(0, 72); ax.set_ylim(0, 27)
    ax.set_title("Figure 14 — Portfolio Positioning Matrix: Why Olyrian Diagnostics Is Being Carved Out", fontsize=11.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_16_competitive_positioning_matrix.png", "CMD 2025 Slide 6 (market shares) & Q4 FY2026 Release p. 6 (FY26 Adj. EBIT margins; AT/US implied ex-Varian).")
    log_chart(14, "chart_16_competitive_positioning_matrix.png", "Competitive Landscape", "Portfolio Positioning Matrix (Share vs. Margin)", "CMD 2025 & Q4 FY2026 Release")

    # -------------------------------------------------------------------------
    # CHART 17: Market Share Gains Since IPO / Varian Acquisition
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.4))
    m_cats = ["Diagnostic Imaging\n(2018 IPO → FY2025/26)", "Varian Radiation Oncology\n(2021 Close → FY2025/26)"]
    before = [31, 50]
    after = [38, 60]
    xm2 = np.arange(len(m_cats))
    b_bef = ax.bar(xm2 - 0.18, before, 0.34, color=LGREY, label="Prior Share (IPO / Closing)")
    b_aft = ax.bar(xm2 + 0.18, after, 0.34, color=NAVY, label="Current Global Market Share (CMD 2025)")
    for i in range(2):
        ax.text(xm2[i]-0.18, before[i]+1, f"~{before[i]}%", ha="center", fontsize=9.5, color="#555555", fontweight="bold")
        lbl_a = f">{after[i]}% (+10pp)" if i == 1 else f"{after[i]}% (+7pp)"
        ax.text(xm2[i]+0.18, after[i]+1, lbl_a, ha="center", fontsize=9.5, color=GREEN, fontweight="bold")
    ax.set_xticks(xm2); ax.set_xticklabels(m_cats, fontsize=9.5)
    ax.set_ylabel("Global Market Share (%)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 72)
    ax.set_title("Figure 15 — Sustained Market Share Expansion Across Core Franchises", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_17_market_share_gains.png", "Siemens Healthineers Capital Markets Day 2025 Presentation (Slides 6–7).")
    log_chart(15, "chart_17_market_share_gains.png", "Competitive Landscape", "Market Share Expansion Since IPO & Varian", "CMD 2025 Slides 6-7")

    # -------------------------------------------------------------------------
    # CHART 25: Working Capital Efficiency (DSO, DIO, DPO FY23A-FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x, dio, color=NAVY, marker="o", lw=2.2, label="DIO (Inventory Days)")
    ax.plot(x, dso, color=BLUE, marker="s", lw=2.2, label="DSO (Receivables Days)")
    ax.plot(x, dpo, color=GREEN, marker="^", lw=2.2, label="DPO (Payables Days)")
    ax.axvline(fc_split, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs_short, fontsize=9)
    ax.set_ylabel("Days", fontsize=10, fontweight="bold")
    ax.set_ylim(45, 130)
    ax.set_title("Figure 16 — Working Capital Days Trajectory (DSO / DIO / DPO, FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_25_working_capital_cycle.png", "Audited AR 2024 & AR 2026 Balance Sheets; FY27E–FY31E draft model [ASSUMPTION].")
    log_chart(16, "chart_25_working_capital_cycle.png", "Financial Analysis", "Working Capital Efficiency (DSO / DIO / DPO)", "Balance Sheet & IS Tabs")

    # -------------------------------------------------------------------------
    # CHART 26: Siemens Group Loan Maturity Wall & Post-Spin-Off Refinancing
    # -------------------------------------------------------------------------
    # Exact audited maturities from Annual Report 2026 Note 14 (p. 160) & Q4 Presentation Slide 36!
    mat_yrs = ["FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032", "FY2041", "FY2046"]
    usd_hedged = [1487, 1095, 0, 0, 1532, 0, 1309, 0]       # USD loans hedged into EUR
    usd_unhedged = [0, 0, 0, 0, 0, 0, 0, 872]                # US subsidiary 2046 loan
    eur_loans = [70, 1000, 1950, 1700, 0, 1450, 0, 0]        # EUR loans (incl. €70M other ST)
    xm3 = np.arange(len(mat_yrs))
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.bar(xm3, [v/1000 for v in eur_loans], 0.56, color=NAVY, label="EUR Loans from Siemens Group (€6.17B)")
    ax.bar(xm3, [v/1000 for v in usd_hedged], 0.56, bottom=[v/1000 for v in eur_loans], color=SKY, label="USD Loans FX-Hedged to EUR (€5.42B)")
    ax.bar(xm3, [v/1000 for v in usd_unhedged], 0.56, bottom=[(a+b)/1000 for a,b in zip(eur_loans, usd_hedged)], color=ORANGE, label="USD Unhedged Loan — US Sub (€0.87B)")
    totals = [(a+b+c)/1000 for a,b,c in zip(eur_loans, usd_hedged, usd_unhedged)]
    for i, t in enumerate(totals):
        ax.text(i, t + 0.06, f"€{t:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xm3); ax.set_xticklabels(mat_yrs, fontsize=9)
    ax.set_ylabel("Principal Maturing (€ Billions, Spot 2026-09-30)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 2.55)
    ax.set_title("Figure 17 — Siemens Group Intercompany Loan Maturity Profile (€12.5B Spot / €11.4B Hedged)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_26_debt_maturity_profile.png", "Annual Report 2026 Note 14 (p. 160) & Q4 FY2026 Analyst Presentation (Slide 36). Subject to post-deconsolidation A3 bond refinancing.")
    log_chart(17, "chart_26_debt_maturity_profile.png", "Balance Sheet & Debt", "Siemens Group Intercompany Loan Maturity Profile", "AR 2026 Note 14 & Slide 36")

    # -------------------------------------------------------------------------
    # CHART 27: Ownership & Free-Float Transformation (Siemens AG 34.1% Spin-Off)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    stages = ["2018 IPO\n(Post-Listing)", "2021 Post-Varian\n(Capital Raises)", "Current (Nov 2026)\nPre-Spin-Off", "Spring 2027E\nPost-34.1% Spin-Off"]
    siemens_pct = [85.0, 75.4, 67.0, 32.9]
    float_pct = [15.0, 24.6, 33.0, 67.1]
    xo = np.arange(len(stages))
    ax.bar(xo, siemens_pct, 0.54, color=GREY, label="Siemens AG Shareholding (%)")
    ax.bar(xo, float_pct, 0.54, bottom=siemens_pct, color=NAVY, label="Public Free Float (%)")
    for i in range(4):
        ax.text(i, siemens_pct[i]/2, f"{siemens_pct[i]:.1f}%", ha="center", va="center", color="white", fontweight="bold", fontsize=9.5)
        ax.text(i, siemens_pct[i] + float_pct[i]/2, f"{float_pct[i]:.1f}%", ha="center", va="center", color="white", fontweight="bold", fontsize=9.5)
    ax.axhline(50, color=RED, ls="--", lw=1.2, label="50% Consolidation / Control Line")
    ax.set_xticks(xo); ax.set_xticklabels(stages, fontsize=8.8)
    ax.set_ylabel("Ownership Split (%)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 108)
    ax.set_title("Figure 18 — Free-Float Doubling (~33% → ~67%) via Siemens AG 34.1% Direct Spin-Off", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_27_ownership_free_float_transformation.png", "Siemens AG Q4 FY2026 Release (Nov 12, 2026: 34.1% spin-off, 1-for-2 ratio); Siemens Healthineers historical filings.")
    log_chart(18, "chart_27_ownership_free_float_transformation.png", "Governance & Catalysts", "Ownership & Free-Float Transformation", "Siemens AG Nov 12, 2026 Release")

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: 5x5 DCF Sensitivity Heatmap (WACC × Terminal g, float-safe!)
    # -------------------------------------------------------------------------
    w_axes = [float(ws_dcf.cell(r, 2).value)*100 for r in range(50, 55)]
    g_axes = [float(ws_dcf.cell(49, c).value)*100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(50, 55)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_axes], columns=[f"{g:.2f}%" for g in g_axes])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=px_curr,
        cbar_kws={"label": "Implied Share Price — SHL.DE (€)"},
        linewidths=0.8, linecolor="white", annot_kws={"size": 10, "weight": "bold"}, ax=ax
    )
    # Highlight Base center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("EUR Nominal WACC", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 — DCF Sensitivity Analysis: WACC × Terminal Growth (SHL.DE €/sh)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finalize(fig, "chart_28_dcf_sensitivity_heatmap.png", "SMMNY_Financial_Model_2026-11-30.xlsx (`DCF` tab live SUMPRODUCT grid; Base = €51.74 at 7.30% WACC / 2.50% g).")
    log_chart(19, "chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core ⭐)", "5×5 DCF Sensitivity Heatmap (WACC × g)", "DCF Tab (Live SUMPRODUCT)")

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C34"].value)/1000
    pv_tv = float(ws_dcf["C36"].value)/1000
    ev_dcf = float(ws_dcf["C37"].value)/1000
    debt_b = -float(ws_dcf["C9"].value)/1000
    nci_b = -float(ws_dcf["G10"].value)/1000
    cash_eq = (float(ws_dcf["G9"].value) + float(ws_dcf["C11"].value))/1000
    eq_dcf = float(ws_dcf["C42"].value)/1000

    labels_wf = ["PV Explicit\nUFCF", "PV Terminal\nValue", "Implied\nEV", "Gross Debt\n(incl. Siemens)", "NCI &\nPref.", "Cash &\nEq. Inv.", "Implied\nEquity Val"]
    vals_wf = [pv_ufcf, pv_tv, ev_dcf, debt_b, nci_b, cash_eq, eq_dcf]
    bottoms = [0, pv_ufcf, 0, ev_dcf + debt_b, ev_dcf + debt_b + nci_b, ev_dcf + debt_b + nci_b, 0]
    heights = [pv_ufcf, pv_tv, ev_dcf, abs(debt_b), abs(nci_b), cash_eq, eq_dcf]
    cols_wf = [SKY, BLUE, NAVY, RED, RED, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xw = np.arange(len(labels_wf))
    bars = ax.bar(xw, heights, bottom=bottoms, width=0.56, color=cols_wf, edgecolor="white")
    for i, (v, bt, ht) in enumerate(zip(vals_wf, bottoms, heights)):
        y_txt = bt + ht + 1.2
        lbl_v = f"€{v:+.1f}B" if i in (3, 4, 5) else f"€{v:.1f}B"
        if i == 6:
            lbl_v += f"\n(€{float(ws_dcf['C43'].value):.2f}/sh)"
        ax.text(i, y_txt, lbl_v, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=cols_wf[i])
    ax.set_xticks(xw); ax.set_xticklabels(labels_wf, fontsize=8.5)
    ax.set_ylabel("Value (€ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 82)
    ax.set_title("Figure 20 — DCF Enterprise-to-Equity Valuation Bridge (Base Case Perpetuity)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_29_dcf_value_bridge_waterfall.png", "SMMNY_Financial_Model_2026-11-30.xlsx (`DCF` tab; AR 2026 Note 14 Gross Debt €14.7B).")
    log_chart(20, "chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF Enterprise-to-Equity Value Bridge Waterfall", "DCF Tab")

    # -------------------------------------------------------------------------
    # CHART 30: Global MedTech Peers — EBITDA Margin vs. EV/EBITDA Scatter
    # -------------------------------------------------------------------------
    p_names, p_ebm, p_mult = [], [], []
    for r in range(7, 17):
        nm = ws_comp.cell(r, 1).value
        tkr = nm.split("(")[-1].replace(")", "")
        p_names.append(tkr)
        p_ebm.append(float(ws_comp.cell(r, 9).value)*100)
        p_mult.append(float(ws_comp.cell(r, 12).value))
    shl_ebm = float(ws_comp.cell(24, 9).value)*100
    shl_mult = float(ws_comp.cell(24, 12).value)

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.scatter(p_ebm, p_mult, s=90, color=BLUE, alpha=0.82, label="Global MedTech & Diagnostics Peers")
    ax.scatter([shl_ebm], [shl_mult], s=180, color=RED, marker="*", zorder=6, label=f"Siemens Healthineers (SHL.DE: {shl_ebm:.1f}%, {shl_mult:.1f}x)")
    # Linear regression trendline across peers
    z = np.polyfit(p_ebm, p_mult, 1)
    xs_line = np.linspace(min(p_ebm)-1, max(p_ebm)+1, 50)
    ax.plot(xs_line, np.poly1d(z)(xs_line), color=GREY, ls="--", lw=1.2, label="Peer Trendline")
    for tkr, mx, my in zip(p_names, p_ebm, p_mult):
        ax.annotate(tkr, (mx, my), xytext=(5, 4), textcoords="offset points", fontsize=8.2, color="#333333")
    ax.annotate("SHL.DE", (shl_ebm, shl_mult), xytext=(7, -12), textcoords="offset points", fontsize=9, fontweight="bold", color=RED)
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 21 — Global MedTech Peers: LTM EBITDA Margin vs. EV/EBITDA Multiple", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_30_comps_margin_vs_multiple_scatter.png", "SMMNY_Financial_Model_2026-11-30.xlsx (`Comparable Companies` tab; 2026-11-27 close).")
    log_chart(21, "chart_30_comps_margin_vs_multiple_scatter.png", "Valuation Analysis", "Peer EBITDA Margin vs. EV/EBITDA Scatter", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 31: Peer LTM EV/EBITDA Multiples Bar Chart
    # -------------------------------------------------------------------------
    pairs = sorted(zip(p_names + ["SHL.DE"], p_mult + [shl_mult]), key=lambda kv: kv[1])
    lbls_b = [k for k, _ in pairs]
    vals_b = [v for _, v in pairs]
    cols_b = [RED if k == "SHL.DE" else (NAVY if k in ("GEHC", "PHIA.AS", "EKTA-B.ST") else SKY) for k in lbls_b]
    med_mult = float(ws_comp["L20"].value)
    q25_mult = float(ws_comp["L21"].value)

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xb3 = np.arange(len(lbls_b))
    bars = ax.bar(xb3, vals_b, 0.60, color=cols_b)
    ax.axhline(med_mult, color=NAVY, ls="--", lw=1.4, label=f"10-Peer Median: {med_mult:.1f}x")
    ax.axhline(q25_mult, color=ORANGE, ls=":", lw=1.4, label=f"25th Percentile: {q25_mult:.1f}x (Applied: 13.5x)")
    for b in bars:
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.35, f"{b.get_height():.1f}x", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax.set_xticks(xb3); ax.set_xticklabels(lbls_b, rotation=25, ha="right", fontsize=8.8)
    ax.set_ylabel("LTM EV / EBITDA Multiple (x)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 26.5)
    ax.set_title("Figure 22 — Global MedTech & Diagnostics Trading Multiples (LTM EV/EBITDA)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finalize(fig, "chart_31_peer_multiples_comparison.png", "SMMNY_Financial_Model_2026-11-30.xlsx (`Comparable Companies` tab; 2026-11-27 close). Dark navy = closest direct Imaging/Oncology peers.")
    log_chart(22, "chart_31_peer_multiples_comparison.png", "Valuation Analysis", "Peer LTM EV/EBITDA Comparison", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field (Horizontal Range Bars — SHL.DE € & SMMNY $ ADR)
    # -------------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range\n(0% Weight — Cross-Check)",
        "Global MedTech Comps\n(12.0x–15.5x FY28E EBITDA | 25%)",
        "DCF Exit Multiple\n(12.0x–14.0x FY31E EBITDA | 25%)",
        "DCF Perpetuity Growth\n(±50bps WACC, ±25bps g | 50%)",
        "Blended 12M Valuation\n(50% Perp / 25% Exit / 25% Comps)",
    ]
    ff_rows = [20, 19, 18, 17, 21]
    ff_lows = [float(ws_val.cell(r, 2).value) for r in ff_rows]
    ff_highs = [float(ws_val.cell(r, 4).value) for r in ff_rows]
    ff_bases = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    ff_cols = [GREY, TEAL, BLUE, NAVY, GREEN]

    fig, ax = plt.subplots(figsize=(9.4, 5.1))
    yf_pos = np.arange(len(ff_methods))
    for i, (m, lo, hi, bs_v, col) in enumerate(zip(ff_methods, ff_lows, ff_highs, ff_bases, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor="white")
        ax.scatter([bs_v], [i], color="white", edgecolor="#111111", s=45, zorder=5)
        ax.text(lo - 0.8, i, f"€{lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=col)
        ax.text(hi + 0.8, i, f"€{hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=col)

    ax.axvline(px_curr, color=RED, ls="--", lw=1.9, label=f"Current SHL.DE: €{px_curr:.2f} (${adr_curr:.2f} ADR)")
    ax.axvline(px_tgt, color="#111111", ls="-", lw=2.0, label=f"12M Target: €{px_tgt:.2f} (${adr_tgt:.2f} ADR | +18.3%)")
    ax.set_xlim(25, 71)
    ax.set_yticks(yf_pos); ax.set_yticklabels(ff_methods, fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Share Price — XETRA: SHL.DE (EUR / Share)", fontsize=10, fontweight="bold")
    # Secondary top axis in USD ADR (2:1 ratio)
    ax_top = ax.twiny()
    ax_top.set_xlim(25 * fx_rate / 2.0, 71 * fx_rate / 2.0)
    ax_top.set_xlabel("Implied 2:1 ADR Price — OTCMKTS: SMMNY (USD / ADR @ EUR/USD 1.0972)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_title("Figure 23 — Valuation Football Field (Primary SHL.DE EUR & 2:1 SMMNY USD ADR)", fontsize=11.8, fontweight="bold", pad=22)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax_top.spines["right"].set_visible(False); ax_top.spines["left"].set_visible(False)
    finalize(fig, "chart_32_valuation_football_field.png", "SMMNY_Financial_Model_2026-11-30.xlsx (`Valuation Summary` tab; 2026-11-27 close). White dots = Base point estimates.")
    log_chart(23, "chart_32_valuation_football_field.png", "Valuation Analysis (Core ⭐)", "Valuation Football Field (Dual EUR/USD ADR)", "Valuation Summary Tab")

    # Add Omitted Charts Documentation per Task 4 No-Fabrication Rule
    index_lines.extend([
        "=" * 90,
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION POLICY)",
        "- chart_09 (Customer Cohort Retention / Net Dollar Retention): Not applicable/disclosed; Siemens Healthineers is a MedTech capital equipment & diagnostics enterprise, not a SaaS cohort issuer.",
        "- chart_19 / chart_20 (SaaS CAC / LTV / Unit Economics): Not disclosed in IFRS Annual Reports; replaced with disclosed Recurring Revenue Mix & Book-to-Bill (chart_08).",
        "- chart_34 / chart_35 (Historical Multiples / Street Target Distribution): Third-party consensus target feeds (Bloomberg/FactSet) unavailable without subscription; omitted rather than estimated.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines), encoding="utf-8")
    pngs = sorted(OUT_DIR.glob("chart_*.png"))
    print(f"Successfully generated {len(pngs)} charts @ 300 DPI + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
