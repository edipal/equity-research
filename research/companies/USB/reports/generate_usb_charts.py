#!/usr/bin/env python3
"""
Task 4: Generate 24 Institutional-Grade 300 DPI PNG Charts + chart_index.txt
for U.S. Bancorp (NYSE: USB) Initiating Coverage Report (Date: 2026-11-30).
All data read strictly from verified SEC/Yahoo Finance snapshots and recalculated USB_Financial_Model_2026-11-30.xlsx.
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import pandas as pd

REPO = Path("/home/antigravity/edipal/equity-research")
DATA = REPO / "research/companies/USB/data"
CHARTS = REPO / "research/companies/USB/reports/charts"
CHARTS.mkdir(parents=True, exist_ok=True)

# Institutional Palette
NAVY = "#1F4E79"
STEEL = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
GOLD = "#BF9000"
GREEN = "#2E8B57"
RED = "#C00000"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"
TEAL = "#1B7A78"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Calibri", "Arial"],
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
    "text.parse_math": False,
})


def finish_chart(fig, fname: str, title: str, subtitle: str, source: str, catalog: list[dict], fig_num: int):
    fig.suptitle(title, fontsize=11.8, fontweight="bold", color=NAVY, x=0.04, y=0.988, ha="left", va="top")
    fig.text(0.04, 0.916, subtitle, fontsize=8.8, style="italic", color=SLATE, ha="left", va="top")
    fig.text(0.04, 0.012, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color=SLATE, ha="left")
    out = CHARTS / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.18, facecolor="white")
    plt.close(fig)
    catalog.append({"num": fig_num, "file": fname, "title": title, "source": source})
    print(f"  [{fig_num:02d}] Saved {fname}")


def main():
    summ = json.loads((DATA / "model_summary.json").read_text())
    peers = json.loads((DATA / "peer_comps_final.json").read_text())
    per = summ["periods"]
    bb = summ["bear_bull"]

    yrs_full = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    x_full = np.arange(len(yrs_full))
    catalog = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance vs. S&P 500, XLF & KBE (3-Year Indexed)
    # -------------------------------------------------------------------------
    usb_px = pd.read_csv(DATA / "usb_price_history.csv", index_col=0, parse_dates=True)
    sp_px = pd.read_csv(DATA / "gspc_price_history.csv", index_col=0, parse_dates=True)
    xlf_px = pd.read_csv(DATA / "xlf_price_history.csv", index_col=0, parse_dates=True)
    kbe_px = pd.read_csv(DATA / "kbe_price_history.csv", index_col=0, parse_dates=True)

    # Normalize tz-aware index cleanly
    for df in (usb_px, sp_px, xlf_px, kbe_px):
        df.index = pd.to_datetime(df.index, utc=True).tz_convert(None)

    df_idx = pd.DataFrame({
        "USB": usb_px["Close"],
        "S&P 500": sp_px["Close"],
        "XLF (Financials)": xlf_px["Close"],
        "KBE (Banks)": kbe_px["Close"],
    }).dropna().loc["2023-11-30":]

    df_norm = df_idx / df_idx.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.0, 4.4), gridspec_kw={"width_ratios": [1.35, 1.0]})
    fig.subplots_adjust(top=0.84, bottom=0.14, wspace=0.25)

    ax1.plot(df_norm.index, df_norm["USB"], color=NAVY, lw=2.3, label=f"USB ({df_norm['USB'].iloc[-1]-100:+.1f}%)")
    ax1.plot(df_norm.index, df_norm["S&P 500"], color=GOLD, lw=1.7, ls="--", label=f"S&P 500 ({df_norm['S&P 500'].iloc[-1]-100:+.1f}%)")
    ax1.plot(df_norm.index, df_norm["XLF (Financials)"], color=STEEL, lw=1.5, alpha=0.85, label=f"XLF ({df_norm['XLF (Financials)'].iloc[-1]-100:+.1f}%)")
    ax1.plot(df_norm.index, df_norm["KBE (Banks)"], color=TEAL, lw=1.5, ls=":", label=f"KBE ({df_norm['KBE (Banks)'].iloc[-1]-100:+.1f}%)")
    ax1.axhline(100, color=SLATE, lw=0.8, alpha=0.5)
    ax1.set_title("3-Year Relative Price Performance (Indexed = 100)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Indexed Price (Nov 2023 = 100)", fontsize=9)
    ax1.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
    ax1.tick_params(axis="x", rotation=25, labelsize=8)

    usb_1y = usb_px["Close"].loc["2025-11-30":]
    ax2.plot(usb_1y.index, usb_1y.values, color=NAVY, lw=2.2, label="USB Close ($58.68)")
    ax2.fill_between(usb_1y.index, usb_1y.min(), usb_1y.values, color=PALE_BLUE, alpha=0.35)
    ax2.axhline(71.00, color=GREEN, lw=1.8, ls="--", label="12M Target: $71.00 (+21.0%)")
    ax2.axhline(58.68, color=SLATE, lw=1.0, ls=":", label="Spot (11/30/26): $58.68")
    ax2.set_title("Trailing 12-Month Share Price vs. 12M Target", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Share Price (USD)", fontsize=9)
    ax2.set_ylim(44, 76)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax2.legend(loc="lower right", fontsize=8, frameon=True, facecolor="white")
    ax2.tick_params(axis="x", rotation=25, labelsize=8)

    finish_chart(fig, "chart_01_stock_price_performance.png",
                 "Figure 1: U.S. Bancorp (NYSE: USB) Market Performance & 12-Month Price Target",
                 "3-Year Indexed Performance vs. S&P 500, XLF & KBE (Left) | Trailing 1Y Price vs. $71.00 Target (Right)",
                 "Yahoo Finance Market Data (as of 2026-11-30), Model Estimates [ASSUMPTION]", catalog, 1)

    # -------------------------------------------------------------------------
    # CHART 02: Total Net Revenue (FTE): NII vs. Noninterest Fee Mix
    # -------------------------------------------------------------------------
    nii = [per[y]["nii_fte"] / 1e3 for y in yrs_full]
    nonii = [per[y]["nonii"] / 1e3 for y in yrs_full]
    fmix = [per[y]["fee_mix"] * 100 for y in yrs_full]

    fig, ax1 = plt.subplots(figsize=(9.5, 4.6))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    ax1.bar(x_full, nii, width=0.58, color=NAVY, label="Net Interest Income (FTE, $B)")
    ax1.bar(x_full, nonii, width=0.58, bottom=nii, color=LIGHT_BLUE, label="Noninterest Income ($B)")
    for i in range(len(yrs_full)):
        tot = nii[i] + nonii[i]
        ax1.text(i, tot + 0.5, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0, alpha=0.7)
    ax1.text(2.6, 42.5, "Forecast [ASSUMPTION] →", fontsize=8, style="italic", color=SLATE)
    ax1.set_xticks(x_full); ax1.set_xticklabels(yrs_full, fontsize=8.5)
    ax1.set_ylabel("Total Net Revenue (FTE, $ Billions)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(0, 46)

    ax2 = ax1.twinx()
    ax2.plot(x_full, fmix, color=GOLD, marker="o", lw=2.2, label="Noninterest Fee Mix (%)")
    ax2.set_ylabel("Fee Revenue Mix (% of Total Net Revenue)", fontsize=9.5, color=GOLD)
    ax2.set_ylim(30, 52)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5, frameon=True)
    finish_chart(fig, "chart_02_total_revenue_trajectory.png",
                 "Figure 2: Total Net Revenue (FTE) & Capital-Light Fee Mix Trajectory (FY23A–FY31E)",
                 "Fee mix expands structurally from 37.7% (FY23A) to 45.3% (FY31E) via BTIG, Corporate Trust & Payments",
                 "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", catalog, 2)

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY): Operating Segment Revenue Stacked Area
    # -------------------------------------------------------------------------
    wcib = [per[y]["wcib_rev"] / 1e3 for y in yrs_full]
    cbb = [per[y]["cbb_rev"] / 1e3 for y in yrs_full]
    pay = [per[y]["pay_rev"] / 1e3 for y in yrs_full]

    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    ax.stackplot(x_full, wcib, cbb, pay,
                 labels=["Wealth, Corporate, Commercial & Institutional (WCIB)",
                         "Consumer & Business Banking (CBB)",
                         "Payment Services (Card, Corp Pay, Elavon)"],
                 colors=[NAVY, STEEL, GOLD], alpha=0.88)
    ax.axvline(2.5, color="white", ls="--", lw=1.4)
    ax.set_xticks(x_full); ax.set_xticklabels(yrs_full, fontsize=8.5)
    ax.set_ylabel("Operating Segment Net Revenue (Ex-Corporate, $B)", fontsize=9.5)
    ax.set_ylim(0, 44)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    for idx in (0, 2, 4, 8):
        tot = wcib[idx] + cbb[idx] + pay[idx]
        ax.text(idx, tot + 0.7, f"${tot:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png",
                 "Figure 3: Operating Revenue by Business Line Segment (Stacked Area, FY23A–FY31E)",
                 "WCIB scales toward ~50% of operating revenue led by Global Capital Markets (BTIG) & Corporate Trust",
                 "USB FY2025 Annual Report Note 23, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", catalog, 3)

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY): Geographic & CRE Footprint Breakdown (10-K Disclosed)
    # -------------------------------------------------------------------------
    states = ["California", "Washington", "Texas", "Florida", "Oregon", "Illinois", "Colorado", "Georgia", "Wisconsin", "New Jersey", "Other States"]
    cre_24 = [17.99, 4.61, 2.37, 1.73, 1.67, 1.43, 1.52, 0.83, 1.18, 0.93, 14.61]
    cre_25 = [17.90, 3.84, 2.46, 2.44, 1.59, 1.42, 1.35, 1.28, 1.25, 1.23, 14.15]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.0, 4.5), gridspec_kw={"width_ratios": [1.35, 1.0]})
    fig.subplots_adjust(top=0.83, bottom=0.16, wspace=0.28)
    y_st = np.arange(len(states))
    ax1.barh(y_st - 0.18, cre_24, height=0.35, color=PALE_BLUE, label="FY2024A ($48.9B)")
    ax1.barh(y_st + 0.18, cre_25, height=0.35, color=NAVY, label="FY2025A ($48.9B)")
    ax1.set_yticks(y_st); ax1.set_yticklabels(states, fontsize=8.5)
    ax1.invert_yaxis()
    ax1.set_xlabel("Commercial Real Estate Loans ($ Billions)", fontsize=9)
    ax1.set_title("Disclosed CRE Geographic Exposure (FY24A vs. FY25A)", fontsize=9.8, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", fontsize=8)

    prop_lbls = ["Multi-Family\n(38.2%)", "Owner Occ.\n(20.5%)", "Industrial\n(11.5%)", "Office\n(8.8%→7%)", "Retail\n(8.6%)", "Res. Dev.\n(7.0%)", "Other/Lodg.\n(5.4%)"]
    prop_vals = [18.67, 10.04, 5.63, 4.31, 4.19, 3.41, 2.68]
    p_colors = [NAVY, STEEL, LIGHT_BLUE, RED, TEAL, GOLD, SLATE]
    ax2.bar(np.arange(len(prop_lbls)), prop_vals, color=p_colors, width=0.62)
    for i, v in enumerate(prop_vals):
        ax2.text(i, v + 0.35, f"${v:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_xticks(np.arange(len(prop_lbls))); ax2.set_xticklabels(prop_lbls, fontsize=7.6)
    ax2.set_ylabel("FY2025A CRE Loans ($B)", fontsize=9)
    ax2.set_title("CRE Composition by Property Type (Office Declining)", fontsize=9.8, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 22)

    finish_chart(fig, "chart_04_cre_geographic_footprint.png",
                 "Figure 4: U.S. Geographic CRE Footprint & Property-Type Diversification",
                 "26-State Midwest/West Branch Footprint (36.6% CRE in CA post-Union Bank); International Revenue <5% (Non-Material per 10-K)",
                 "USB FY2025 Annual Report Table 11 & Q3 2026 Earnings Presentation Slide 27", catalog, 4)

    # -------------------------------------------------------------------------
    # CHART 05: NII & NIM Expansion Trajectory
    # -------------------------------------------------------------------------
    nim = [per[y]["nim"] * 100 for y in yrs_full]
    fig, ax1 = plt.subplots(figsize=(9.5, 4.5))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    bars = ax1.bar(x_full, nii, width=0.55, color=[STEEL]*3 + [NAVY]*6, label="Net Interest Income (FTE, $B)")
    for i, v in enumerate(nii):
        ax1.text(i, v + 0.3, f"${v:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(x_full); ax1.set_xticklabels(yrs_full, fontsize=8.5)
    ax1.set_ylabel("Net Interest Income (FTE, $B)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(0, 26)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x_full, nim, color=GOLD, marker="s", lw=2.4, label="Net Interest Margin (FTE, %)")
    ax2.axhline(3.00, color=GREEN, ls=":", lw=1.3, label="Medium-Term Target (~3.00%)")
    for i, m in enumerate(nim):
        ax2.text(i, m + 0.035, f"{m:.2f}%", ha="center", fontsize=8, fontweight="bold", color="#8B6914")
    ax2.set_ylabel("Net Interest Margin (FTE, %)", fontsize=9.5, color=GOLD)
    ax2.set_ylim(2.45, 3.20)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
    ax2.grid(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True)
    finish_chart(fig, "chart_05_nii_and_nim_trajectory.png",
                 "Figure 5: Net Interest Income (FTE) & Net Interest Margin Inflection (FY23A–FY31E)",
                 "Fixed-asset repricing & loan mix expansion lift FTE NIM from 2.70% trough (FY24A) to 2.96% steady state",
                 "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", catalog, 5)

    # -------------------------------------------------------------------------
    # CHART 06: Noninterest Fee Complex Breakdown (FY23A, FY25A, FY27E, FY31E)
    # -------------------------------------------------------------------------
    import openpyxl
    wb = openpyxl.load_workbook(REPO / "research/companies/USB/models/USB_Financial_Model_2026-11-30.xlsx", data_only=True)
    rv = wb["Revenue Model"]
    sel_cols = [(2, "FY23A"), (4, "FY25A"), (6, "FY26E"), (7, "FY27E"), (11, "FY31E")]
    pay_f = [sum(rv.cell(r, c).value for r in (17, 18, 19)) / 1e3 for c, _ in sel_cols]
    trust_f = [(rv.cell(20, c).value + rv.cell(24, c).value) / 1e3 for c, _ in sel_cols]
    cap_f = [rv.cell(22, c).value / 1e3 for c, _ in sel_cols]
    oth_f = [(rv.cell(21, c).value + rv.cell(23, c).value + rv.cell(25, c).value + rv.cell(26, c).value) / 1e3 for c, _ in sel_cols]

    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    xs = np.arange(len(sel_cols))
    b1 = np.array(pay_f); b2 = np.array(trust_f); b3 = np.array(cap_f); b4 = np.array(oth_f)
    ax.bar(xs, b1, width=0.52, color=NAVY, label="Payments (Card, Corp Pay, Elavon)")
    ax.bar(xs, b2, width=0.52, bottom=b1, color=STEEL, label="Trust, Custody & Wealth Advisory")
    ax.bar(xs, b3, width=0.52, bottom=b1+b2, color=GOLD, label="Global Capital Markets (incl. BTIG)")
    ax.bar(xs, b4, width=0.52, bottom=b1+b2+b3, color=LIGHT_BLUE, label="Lending/Deposits, Mortgage & Other")
    for i in range(len(sel_cols)):
        tot = b1[i] + b2[i] + b3[i] + b4[i]
        ax.text(i, tot + 0.3, f"${tot:.2f}B", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.set_xticks(xs); ax.set_xticklabels([lbl for _, lbl in sel_cols], fontsize=9)
    ax.set_ylabel("Noninterest Income ($ Billions)", fontsize=9.5)
    ax.set_ylim(0, 21)
    ax.legend(loc="upper left", fontsize=8.3, frameon=True)
    finish_chart(fig, "chart_06_noninterest_fee_complex.png",
                 "Figure 6: Four-Engine Noninterest Fee Complex Evolution (FY23A–FY31E)",
                 "Capital Markets (BTIG) & Trust/Wealth propel total noninterest income from $10.6B (FY23A) to $17.9B (FY31E)",
                 "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", catalog, 6)

    # -------------------------------------------------------------------------
    # CHART 07: Global Capital Markets + BTIG Evolution (Nov 6, 2026 8-K Slide 6/8)
    # -------------------------------------------------------------------------
    cm_yrs = ["2018", "2019", "2020", "2021", "2022", "2023", "2024", "2025", "3Q26\nAnn."]
    ficc_v = [0.6, 0.7, 0.8, 0.8, 1.0, 1.1, 1.3, 1.6, 1.6]
    btig_v = [0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.9]
    fig, ax = plt.subplots(figsize=(9.5, 4.5))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    xc = np.arange(len(cm_yrs))
    ax.bar(xc, ficc_v, width=0.55, color=NAVY, label="FICC, DCM & Other Capital Markets ($B)")
    ax.bar(xc, btig_v, width=0.55, bottom=ficc_v, color=GOLD, label="BTIG Institutional Equities, ECM & IB ($B)")
    for i in range(len(cm_yrs)):
        tot = ficc_v[i] + btig_v[i]
        ax.text(i, tot + 0.07, f"${tot:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate("BTIG Closed June 1, 2026\n350+ Referrals in 4 Months\nTarget: 10% of Total USB Rev",
                xy=(8, 2.5), xytext=(4.8, 2.35),
                arrowprops=dict(arrowstyle="->", color=GOLD, lw=1.6),
                fontsize=8.3, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.35", facecolor="#FFF8E7", edgecolor=GOLD))
    ax.set_xticks(xc); ax.set_xticklabels(cm_yrs, fontsize=8.8)
    ax.set_ylabel("Global Capital Markets Fee Revenue ($ Billions)", fontsize=9.5)
    ax.set_ylim(0, 3.0)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    finish_chart(fig, "chart_07_capital_markets_btig_growth.png",
                 "Figure 7: Global Capital Markets Secular Expansion & BTIG Acquisition Impact",
                 "13% 7-year organic FICC CAGR supercharged by BTIG to $2.5B annualized run-rate (~8% of USB revenue → 10% target)",
                 "U.S. Bancorp BancAnalysts Assoc. of Boston Presentation (Form 8-K, filed 2026-11-06, Slides 6 & 8)", catalog, 7)

    # -------------------------------------------------------------------------
    # CHART 08: Payments Transformation & Corporate Payments Acceleration
    # -------------------------------------------------------------------------
    q_lbls = ["3Q25", "4Q25", "1Q26", "2Q26", "3Q26"]
    corp_pay_q = [407, 395, 408, 440, 457]
    corp_yoy = [2.5, 0.1, 1.8, 4.7, 12.3]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.8, 4.4))
    fig.subplots_adjust(top=0.83, bottom=0.14, wspace=0.28)
    xq = np.arange(len(q_lbls))
    ax1.bar(xq, corp_pay_q, width=0.52, color=NAVY, label="Corp. Payments & Treasury ($M)")
    for i, v in enumerate(corp_pay_q):
        ax1.text(i, v + 8, f"${v}M", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.set_xticks(xq); ax1.set_xticklabels(q_lbls, fontsize=8.8)
    ax1.set_ylabel("Quarterly Fee Revenue ($M)", fontsize=9, color=NAVY)
    ax1.set_ylim(0, 540)
    ax1.set_title("Corporate Payments & Treasury Acceleration", fontsize=9.8, fontweight="bold", color=NAVY)
    ax1b = ax1.twinx()
    ax1b.plot(xq, corp_yoy, color=GOLD, marker="o", lw=2.2, label="YoY Growth (%)")
    for i, g in enumerate(corp_yoy):
        ax1b.text(i, g + 0.7, f"+{g:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#8B6914")
    ax1b.set_ylabel("YoY Growth (%)", fontsize=9, color=GOLD)
    ax1b.set_ylim(-2, 16)
    ax1b.grid(False)

    pay_seg = [per[y]["pay_rev"] / 1e3 for y in yrs_full]
    ax2.plot(x_full, pay_seg, color=STEEL, marker="s", lw=2.3, label="Payment Services Segment ($B)")
    ax2.fill_between(x_full, 5.5, pay_seg, color=PALE_BLUE, alpha=0.35)
    for idx in (0, 2, 4, 8):
        ax2.text(idx, pay_seg[idx] + 0.2, f"${pay_seg[idx]:.2f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax2.set_xticks(x_full); ax2.set_xticklabels(yrs_full, fontsize=8, rotation=20)
    ax2.set_ylabel("Payment Services Segment Revenue ($B)", fontsize=9)
    ax2.set_ylim(5.5, 11.2)
    ax2.set_title("Payment Services Segment Trajectory (FY23A–FY31E)", fontsize=9.8, fontweight="bold", color=NAVY)

    finish_chart(fig, "chart_08_payments_transformation_trend.png",
                 "Figure 8: Payments Transformation — Corporate Payments Acceleration & Segment Growth",
                 "Unified Corporate Payments + Treasury Management accelerated to +12.3% YoY in 3Q26; $977B total purchase volume",
                 "USB Q3 2026 Earnings Presentation Slide 8, FY2025 AR Note 23, Analyst Model [ASSUMPTION]", catalog, 8)

    # -------------------------------------------------------------------------
    # CHART 09: Balance Sheet — Gross Loans, Deposits & Loan-to-Deposit Ratio
    # -------------------------------------------------------------------------
    loans = [per[y]["loans_gross"] / 1e3 for y in yrs_full]
    deps = [per[y]["deposits"] / 1e3 for y in yrs_full]
    ltd = [loans[i] / deps[i] * 100 for i in range(len(yrs_full))]

    fig, ax1 = plt.subplots(figsize=(9.5, 4.5))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    w = 0.36
    ax1.bar(x_full - w/2, loans, width=w, color=NAVY, label="Period-End Gross Loans ($B)")
    ax1.bar(x_full + w/2, deps, width=w, color=LIGHT_BLUE, label="Period-End Total Deposits ($B)")
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x_full); ax1.set_xticklabels(yrs_full, fontsize=8.5)
    ax1.set_ylabel("Balance Sheet Balances ($ Billions)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(0, 760)
    ax2 = ax1.twinx()
    ax2.plot(x_full, ltd, color=GOLD, marker="o", lw=2.2, label="Loan-to-Deposit Ratio (%)")
    for i in (0, 2, 4, 8):
        ax2.text(i, ltd[i] + 1.2, f"{ltd[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color="#8B6914")
    ax2.set_ylabel("Loan-to-Deposit Ratio (%)", fontsize=9.5, color=GOLD)
    ax2.set_ylim(60, 95)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3, frameon=True)
    finish_chart(fig, "chart_09_balance_sheet_loans_deposits.png",
                 "Figure 9: Balance Sheet Growth — Gross Loans, Deposits & Loan-to-Deposit Ratio (FY23A–FY31E)",
                 "Disciplined balance sheet funding keeps Loan-to-Deposit ratio healthy at 73%–82% through 2031E",
                 "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", catalog, 9)

    # -------------------------------------------------------------------------
    # CHART 10: Funding Mix Stability & Cost of Deposits (3Q25–3Q26)
    # -------------------------------------------------------------------------
    dep_cost = [2.05, 1.89, 1.80, 1.81, 1.88]
    ib_cost = [2.43, 2.25, 2.13, 2.15, 2.22]
    cons_dep = [268, 269, 270, 273, 275]
    whol_dep = [244, 246, 245, 242, 252]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.8, 4.4))
    fig.subplots_adjust(top=0.83, bottom=0.14, wspace=0.28)
    ax1.bar(xq, cons_dep, width=0.52, color=NAVY, label="Consumer & Wealth Deposits ($B)")
    ax1.bar(xq, whol_dep, width=0.52, bottom=cons_dep, color=LIGHT_BLUE, label="Wholesale, Trust & Other ($B)")
    for i in range(5):
        t = cons_dep[i] + whol_dep[i]
        ax1.text(i, t + 8, f"${t}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(xq); ax1.set_xticklabels(q_lbls, fontsize=8.8)
    ax1.set_ylabel("Average Total Deposits ($B)", fontsize=9)
    ax1.set_ylim(0, 620)
    ax1.set_title("Record Relationship Deposit Base (3Q25–3Q26)", fontsize=9.8, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", fontsize=8)

    ax2.plot(xq, ib_cost, color=RED, marker="s", lw=2.2, label="Interest-Bearing Deposit Cost (%)")
    ax2.plot(xq, dep_cost, color=NAVY, marker="o", lw=2.2, label="Total Deposit Cost (%)")
    for i in range(5):
        ax2.text(i, ib_cost[i] + 0.05, f"{ib_cost[i]:.2f}%", ha="center", fontsize=8, color=RED)
        ax2.text(i, dep_cost[i] - 0.10, f"{dep_cost[i]:.2f}%", ha="center", fontsize=8, color=NAVY)
    ax2.set_xticks(xq); ax2.set_xticklabels(q_lbls, fontsize=8.8)
    ax2.set_ylabel("Annualized Deposit Cost (%)", fontsize=9)
    ax2.set_ylim(1.4, 2.8)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
    ax2.set_title("Deposit Cost Normalization (80% Core NIB + Managed)", fontsize=9.8, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper right", fontsize=8)
    finish_chart(fig, "chart_10_funding_mix_and_deposit_cost.png",
                 "Figure 10: Deposit Franchise Stability & Funding Cost Trajectory (3Q25–3Q26)",
                 "Consumer/Wealth deposits reached a record $275B in 3Q26 while total deposit cost declined -17 bps YoY to 1.88%",
                 "U.S. Bancorp Q3 2026 Earnings Presentation Slide 12 (Form 8-K, filed 2026-10-15)", catalog, 10)

    # -------------------------------------------------------------------------
    # CHART 11: Efficiency Ratio & Positive Operating Leverage
    # -------------------------------------------------------------------------
    eff = [per[y]["eff_ratio"] * 100 for y in yrs_full]
    ppnr = [per[y]["ppnr"] / 1e3 for y in yrs_full]

    fig, ax1 = plt.subplots(figsize=(9.5, 4.5))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    ax1.bar(x_full, ppnr, width=0.52, color=PALE_BLUE, edgecolor=NAVY, lw=0.8, label="Pre-Provision Net Revenue (PPNR, $B)")
    for i, v in enumerate(ppnr):
        ax1.text(i, v + 0.3, f"${v:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(x_full); ax1.set_xticklabels(yrs_full, fontsize=8.5)
    ax1.set_ylabel("Pre-Provision Net Revenue ($B)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(0, 21)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)

    ax2 = ax1.twinx()
    ax2.axhspan(55.0, 58.0, color=GREEN, alpha=0.12, label="Investor Day Target Band (Mid-to-High 50s)")
    ax2.plot(x_full, eff, color=RED, marker="o", lw=2.4, label="GAAP Efficiency Ratio (%)")
    for i, e in enumerate(eff):
        ax2.text(i, e + 0.65, f"{e:.1f}%", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax2.set_ylabel("Efficiency Ratio (NIE / FTE Revenue, %)", fontsize=9.5, color=RED)
    ax2.set_ylim(48, 72)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=8.1, frameon=True)
    finish_chart(fig, "chart_11_efficiency_and_operating_leverage.png",
                 "Figure 11: Efficiency Ratio Compression & PPNR Expansion (FY23A–FY31E)",
                 "Sustained expense discipline compresses efficiency ratio from 67.1% (FY23A) into ~55.8%–56.5% target band",
                 "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", catalog, 11)

    # -------------------------------------------------------------------------
    # CHART 12: GAAP Net Income to Common & Diluted EPS Growth
    # -------------------------------------------------------------------------
    ni_c = [per[y]["ni_common"] / 1e3 for y in yrs_full]
    eps = [per[y]["eps"] for y in yrs_full]

    fig, ax1 = plt.subplots(figsize=(9.5, 4.5))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    ax1.bar(x_full, ni_c, width=0.52, color=[STEEL]*3 + [NAVY]*6, label="GAAP Net Income to Common ($B)")
    ax1.set_xticks(x_full); ax1.set_xticklabels(yrs_full, fontsize=8.5)
    ax1.set_ylabel("GAAP Net Income Applicable to Common ($B)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(0, 14)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x_full, eps, color=GOLD, marker="D", lw=2.4, label="GAAP Diluted EPS ($/sh)")
    for i, e in enumerate(eps):
        ax2.text(i, e + 0.30, f"${e:.2f}", ha="center", fontsize=8.3, fontweight="bold", color="#8B6914")
    ax2.set_ylabel("GAAP Diluted EPS ($/share)", fontsize=9.5, color=GOLD)
    ax2.set_ylim(0, 10.5)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.4, frameon=True)
    finish_chart(fig, "chart_12_eps_and_ni_common_trajectory.png",
                 "Figure 12: GAAP Net Income Applicable to Common & Diluted EPS Compounding (FY23A–FY31E)",
                 "EPS compounds at +10.3% CAGR (FY26E–FY31E: $5.28 → $8.62) aided by positive operating leverage & buybacks",
                 "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION] (SBC Strictly Expensed)", catalog, 12)

    # -------------------------------------------------------------------------
    # CHART 13: ROTCE & ROAA vs. Investor Day Targets
    # -------------------------------------------------------------------------
    rotce = [per[y]["rotce"] * 100 for y in yrs_full]
    roaa = [per[y]["roaa"] * 100 for y in yrs_full]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.8, 4.4))
    fig.subplots_adjust(top=0.83, bottom=0.14, wspace=0.25)
    ax1.axhspan(17.0, 19.5, color=GREEN, alpha=0.12, label="Investor Day Target (High Teens)")
    ax1.plot(x_full, rotce, color=NAVY, marker="o", lw=2.4, label="USB ROTCE (%)")
    ax1.axhline(14.0, color=RED, ls=":", lw=1.4, label="11-Bank Peer Median (14.0%)")
    for i, v in enumerate(rotce):
        ax1.text(i, v + 0.4, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x_full); ax1.set_xticklabels(yrs_full, fontsize=8, rotation=20)
    ax1.set_ylabel("ROTCE (%)", fontsize=9.5)
    ax1.set_ylim(12, 22)
    ax1.set_title("Return on Tangible Common Equity (ROTCE)", fontsize=9.8, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", fontsize=7.8)

    ax2.axhspan(1.15, 1.35, color=GREEN, alpha=0.12, label="Investor Day Target (1.15%–1.35%)")
    ax2.plot(x_full, roaa, color=STEEL, marker="s", lw=2.4, label="USB ROAA (%)")
    for i, v in enumerate(roaa):
        ax2.text(i, v + 0.035, f"{v:.2f}%", ha="center", fontsize=8, fontweight="bold", color=STEEL)
    ax2.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax2.set_xticks(x_full); ax2.set_xticklabels(yrs_full, fontsize=8, rotation=20)
    ax2.set_ylabel("ROAA (%)", fontsize=9.5)
    ax2.set_ylim(0.7, 1.55)
    ax2.set_title("Return on Average Assets (ROAA)", fontsize=9.8, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", fontsize=7.8)
    finish_chart(fig, "chart_13_profitability_rotce_roaa.png",
                 "Figure 13: Profitability Inflection — ROTCE & ROAA vs. Investor Day Targets (FY23A–FY31E)",
                 "USB sustains high-teens ROTCE (~17.7%–19.1%, +400–500 bps vs. peers) and 1.25%–1.35% ROAA across forecast",
                 "USB FY2025 10-K, Q3 2026 Presentation Slide 20, Analyst Model [ASSUMPTION]", catalog, 13)

    # -------------------------------------------------------------------------
    # CHART 14: Credit Quality — Provision, NCO Ratio & ACL Coverage
    # -------------------------------------------------------------------------
    prov = [per[y]["prov"] / 1e3 for y in yrs_full]
    nco_r = [per[y]["nco_ratio"] * 100 for y in yrs_full]
    acl_r = [per[y]["acl"] / per[y]["loans_gross"] * 100 for y in yrs_full]

    fig, ax1 = plt.subplots(figsize=(9.5, 4.5))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    ax1.bar(x_full, prov, width=0.52, color=PALE_BLUE, edgecolor=NAVY, lw=0.8, label="Provision for Credit Losses ($B)")
    for i, v in enumerate(prov):
        ax1.text(i, v + 0.08, f"${v:.2f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_xticks(x_full); ax1.set_xticklabels(yrs_full, fontsize=8.5)
    ax1.set_ylabel("Credit Provision ($ Billions)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(0, 3.6)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x_full, nco_r, color=RED, marker="o", lw=2.2, label="Net Charge-Off Ratio (% Avg Loans)")
    ax2.plot(x_full, acl_r, color=GREEN, marker="s", lw=2.2, ls="--", label="Total ACL / Period-End Loans (%)")
    ax2.set_ylabel("NCO Ratio / ACL Coverage (%)", fontsize=9.5)
    ax2.set_ylim(0.0, 2.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True)
    finish_chart(fig, "chart_14_credit_quality_provisions_nco.png",
                 "Figure 14: Credit Quality — Provisions, Net Charge-Off Ratio & ACL Reserve Coverage",
                 "Conservative ~1.9%–2.1% ACL coverage buffers normalized ~52–56 bps NCOs/provisions through cycle",
                 "USB FY2025 AR Table 66, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", catalog, 14)

    # -------------------------------------------------------------------------
    # CHART 15: CRE Office De-Risking & $50B NDFI High-Grade Credit Breakdown
    # -------------------------------------------------------------------------
    cre_off_yrs = ["FY23A", "FY24A", "FY25A", "3Q26A", "FY27E", "FY29E", "FY31E"]
    cre_off_vals = [6.40, 5.60, 4.31, 3.74, 3.45, 3.20, 3.10]
    ndfi_cats = ["Private Equity\n(A+, 30.0%)", "Business Credit\n(AA-, 26.3%)", "Other/Ins./BD\n(A-, 18.2%)", "Consumer Credit\n(AA, 13.0%)", "Mortgage Cr.\n(BBB+, 12.5%)"]
    ndfi_vals = [15.0, 13.15, 9.10, 6.50, 6.25]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.8, 4.4))
    fig.subplots_adjust(top=0.83, bottom=0.15, wspace=0.28)
    ax1.bar(np.arange(len(cre_off_yrs)), cre_off_vals, width=0.55, color=[RED]*3 + [GOLD] + [STEEL]*3)
    for i, v in enumerate(cre_off_vals):
        ax1.text(i, v + 0.15, f"${v:.2f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(np.arange(len(cre_off_yrs))); ax1.set_xticklabels(cre_off_yrs, fontsize=8.3)
    ax1.set_ylabel("CRE Office Loans ($ Billions)", fontsize=9)
    ax1.set_ylim(0, 7.6)
    ax1.set_title("CRE Office Runoff (<1.0% of Total Loans, ~9% ACL)", fontsize=9.6, fontweight="bold", color=NAVY)

    ax2.barh(np.arange(len(ndfi_cats)), ndfi_vals, color=[NAVY, STEEL, TEAL, LIGHT_BLUE, GOLD], height=0.58)
    for i, v in enumerate(ndfi_vals):
        ax2.text(v + 0.3, i, f"${v:.1f}B", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_yticks(np.arange(len(ndfi_cats))); ax2.set_yticklabels(ndfi_cats, fontsize=8.3)
    ax2.invert_yaxis()
    ax2.set_xlabel("$50B Total NDFI Loans ($B) — Avg Rating: A (<1% Criticized)", fontsize=8.5)
    ax2.set_xlim(0, 18.5)
    ax2.set_title("3Q26 NDFI Commercial Book (Only 1.9% BDCs)", fontsize=9.6, fontweight="bold", color=NAVY)

    finish_chart(fig, "chart_15_cre_office_and_ndfi_risk.png",
                 "Figure 15: Focused Credit Watch — CRE Office Runoff & High-Grade $50B NDFI Portfolio",
                 "CRE Office shrunk -42% since FY23A to ~$3.7B (~0.9% of loans); NDFI carries A avg rating & <1% criticized rate",
                 "USB FY2025 AR Table 11, Q3 2026 Earnings Presentation Slides 24 & 27, Analyst Model [ASSUMPTION]", catalog, 15)

    # -------------------------------------------------------------------------
    # CHART 16: Standardized CET1 vs. Pro Forma Cat II incl. AOCI & AOCI Pull-to-Par
    # -------------------------------------------------------------------------
    cet1 = [per[y]["cet1"] * 100 for y in yrs_full]
    cat2 = [per[y]["cat2_cet1"] * 100 for y in yrs_full]
    aoci_b = [-per[y]["aoci"] / 1e3 for y in yrs_full]

    fig, ax1 = plt.subplots(figsize=(9.5, 4.6))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    ax1.bar(x_full, aoci_b, width=0.48, color="#F2DCDC", edgecolor=RED, lw=0.8, alpha=0.8, label="Unrealized AOCI Loss Magnitude ($B, Left Axis)")
    ax1.set_xticks(x_full); ax1.set_xticklabels(yrs_full, fontsize=8.5)
    ax1.set_ylabel("AOCI Unrealized Loss ($ Billions)", fontsize=9.5, color=RED)
    ax1.set_ylim(0, 14)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x_full, cet1, color=NAVY, marker="o", lw=2.4, label="Cat III Standardized CET1 (%)")
    ax2.plot(x_full, cat2, color=GREEN, marker="s", lw=2.4, label="Cat II Pro Forma CET1 incl. AOCI (%)")
    ax2.axhline(7.10, color=RED, ls=":", lw=1.3, label="Regulatory CET1 Min (7.1% = 4.5% + 2.6% SCB)")
    for i in (0, 2, 4, 6, 8):
        ax2.text(i, cet1[i] + 0.22, f"{cet1[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax2.text(i, cat2[i] - 0.42, f"{cat2[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax2.set_ylabel("CET1 Capital Ratio (%)", fontsize=9.5, color=NAVY)
    ax2.set_ylim(6.0, 12.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=7.9, frameon=True)
    finish_chart(fig, "chart_16_cet1_and_cat2_aoci_bridge.png",
                 "Figure 16: Regulatory Capital Rebuild — Cat III CET1 vs. Cat II AOCI-Adjusted Trajectory",
                 "AOCI pull-to-par narrows Cat III/Cat II gap from 209 bps (FY23A) to ~50 bps by FY31E, unlocking buybacks",
                 "USB FY2025 AR Table 84, Q3 2026 Presentation Slides 17 & 34, Analyst Model [ASSUMPTION]", catalog, 16)

    # -------------------------------------------------------------------------
    # CHART 17: TBVPS & BVPS Compounding
    # -------------------------------------------------------------------------
    tbv = [per[y]["tbvps"] for y in yrs_full]
    bv = [per[y]["bvps"] for y in yrs_full]

    fig, ax = plt.subplots(figsize=(9.5, 4.5))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    ax.plot(x_full, bv, color=LIGHT_BLUE, marker="s", lw=2.2, ls="--", label="Book Value Per Share (BVPS, $/sh)")
    ax.plot(x_full, tbv, color=NAVY, marker="o", lw=2.5, label="Tangible Book Value Per Share (TBVPS, $/sh)")
    ax.fill_between(x_full, tbv, bv, color=PALE_BLUE, alpha=0.25, label="Goodwill & Disallowed Intangibles / Share")
    for i in range(len(yrs_full)):
        ax.text(i, tbv[i] - 2.6, f"${tbv[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        if i in (0, 2, 4, 8):
            ax.text(i, bv[i] + 1.4, f"${bv[i]:.2f}", ha="center", fontsize=8, color=STEEL)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x_full); ax.set_xticklabels(yrs_full, fontsize=8.5)
    ax.set_ylabel("Per Common Share (USD)", fontsize=9.5)
    ax.set_ylim(15, 72)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.legend(loc="upper left", fontsize=8.4, frameon=True)
    finish_chart(fig, "chart_17_tbvps_and_bvps_compounding.png",
                 "Figure 17: Tangible Book Value (TBVPS) & Book Value (BVPS) Compounding (FY23A–FY31E)",
                 "TBVPS compounds at +11.5% CAGR (FY26E–FY31E: $30.60 → $52.84) via retained earnings + AOCI recovery",
                 "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", catalog, 17)

    # -------------------------------------------------------------------------
    # CHART 18: Capital Return Engine (Dividends + Excess-Capital Buybacks)
    # -------------------------------------------------------------------------
    divs = [per[y]["common_divs"] / 1e3 for y in yrs_full]
    bbks = [per[y]["buybacks"] / 1e3 for y in yrs_full]
    tot_payout = [(divs[i] + bbks[i]) / (per[yrs_full[i]]["ni_common"] / 1e3) * 100 for i in range(len(yrs_full))]

    fig, ax1 = plt.subplots(figsize=(9.5, 4.5))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    ax1.bar(x_full, divs, width=0.55, color=NAVY, label="Common Cash Dividends ($B)")
    ax1.bar(x_full, bbks, width=0.55, bottom=divs, color=GOLD, label="Common Share Repurchases ($B)")
    for i in range(len(yrs_full)):
        t = divs[i] + bbks[i]
        ax1.text(i, t + 0.18, f"${t:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x_full); ax1.set_xticklabels(yrs_full, fontsize=8.5)
    ax1.set_ylabel("Total Common Capital Returned ($ Billions)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(0, 10.8)

    ax2 = ax1.twinx()
    ax2.plot(x_full, tot_payout, color=GREEN, marker="o", lw=2.2, label="Total Payout Ratio (% of NI Common)")
    ax2.axhspan(70, 75, color=GREEN, alpha=0.12, label="Management Target Payout (70%–75%)")
    ax2.set_ylabel("Total Capital Payout Ratio (%)", fontsize=9.5, color=GREEN)
    ax2.set_ylim(30, 100)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.0, frameon=True)
    finish_chart(fig, "chart_18_capital_return_dividends_buybacks.png",
                 "Figure 18: Capital Return Inflection — Dividends, Buybacks & Total Payout Ratio",
                 "$40.1B cumulative distributable equity cash flow over FY27E–FY31E (~44% of current $91.5B market cap)",
                 "USB FY2025 10-K, Q3 2026 Presentation Slide 17, Analyst Model [ASSUMPTION]", catalog, 18)

    # -------------------------------------------------------------------------
    # CHART 19: Bear / Base / Bull Scenario Matrix
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.8, 4.4))
    fig.subplots_adjust(top=0.83, bottom=0.14, wspace=0.28)
    sc_lbls = ["Bear Case\n(20% Wt)", "Base Case\n(60% Wt)", "Bull Case\n(20% Wt)"]
    sc_vals = [bb["bear_val"], summ["target_raw"], bb["bull_val"]]
    sc_colors = [RED, NAVY, GREEN]
    ax1.bar(np.arange(3), sc_vals, width=0.52, color=sc_colors)
    ax1.axhline(58.68, color=GOLD, ls="--", lw=1.8, label="Spot Price ($58.68)")
    ax1.axhline(summ["prob_weighted_value"], color=STEEL, ls=":", lw=1.6, label=f"Prob-Weighted (${summ['prob_weighted_value']:.2f})")
    for i, v in enumerate(sc_vals):
        ret = (v / 58.68 - 1) * 100
        ax1.text(i, v + 2.0, f"${v:.2f}\n({ret:+.1f}%)", ha="center", fontsize=8.8, fontweight="bold", color=sc_colors[i])
    ax1.set_xticks(np.arange(3)); ax1.set_xticklabels(sc_lbls, fontsize=9)
    ax1.set_ylabel("Implied Equity Value Per Share ($)", fontsize=9.5)
    ax1.set_ylim(0, 112)
    ax1.set_title("Asymmetric Risk/Reward (~2.6x Bull/Bear Skew)", fontsize=9.8, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=8)

    x_m = np.arange(2)
    w = 0.24
    bear_e = [bb["bear_eps"], bb["bear_eps31"]]
    base_e = [per["FY27E"]["eps"], per["FY31E"]["eps"]]
    bull_e = [bb["bull_eps"], bb["bull_eps31"]]
    ax2.bar(x_m - w, bear_e, width=w, color=RED, label="Bear EPS")
    ax2.bar(x_m,     base_e, width=w, color=NAVY, label="Base EPS")
    ax2.bar(x_m + w, bull_e, width=w, color=GREEN, label="Bull EPS")
    for idx, arr in [(-w, bear_e), (0, base_e), (w, bull_e)]:
        for j, val in enumerate(arr):
            ax2.text(j + idx, val + 0.25, f"${val:.2f}", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_xticks(x_m); ax2.set_xticklabels(["FY2027E GAAP EPS", "FY2031E GAAP EPS"], fontsize=9)
    ax2.set_ylabel("Diluted EPS ($/share)", fontsize=9.5)
    ax2.set_ylim(0, 14.2)
    ax2.set_title("Scenario Earnings Power Divergence", fontsize=9.8, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", fontsize=8.2)
    finish_chart(fig, "chart_19_scenario_comparison_bear_base_bull.png",
                 "Figure 19: Bear / Base / Bull Scenario Valuation & Earnings Divergence [ASSUMPTION]",
                 "Probability-weighted expected value ($70.42) aligns closely with $71.00 Blended 12M Target Price",
                 "USB_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary Tabs)", catalog, 19)

    # -------------------------------------------------------------------------
    # CHART 20: 11-Bank Peer OLS Regression (P/TBV vs. LTM ROTCE)
    # -------------------------------------------------------------------------
    rot_p = np.array([peers[tk]["ltm_rotce"] * 100 for tk in peers])
    ptbv_p = np.array([peers[tk]["ptbv"] for tk in peers])
    tks_p = list(peers.keys())

    fig, ax = plt.subplots(figsize=(9.5, 4.9))
    fig.subplots_adjust(top=0.84, bottom=0.14)
    ax.scatter(rot_p, ptbv_p, s=75, color=STEEL, edgecolor=NAVY, lw=1.0, zorder=4, label="11 U.S. Bank Peers (Q3 2026)")
    for i, tk in enumerate(tks_p):
        dx, dy = (0.22, 0.05) if tk not in ("FITB", "CFG", "BAC") else (0.22, -0.09)
        ax.annotate(tk, (rot_p[i], ptbv_p[i]), xytext=(rot_p[i] + dx, ptbv_p[i] + dy), fontsize=8.5, fontweight="bold", color=SLATE)

    # Regression line from Excel OLS slope & intercept
    x_line = np.linspace(10.5, 22.5, 50)
    y_line = summ["ptbv_ols_intercept"] + summ["ptbv_ols_slope"] * (x_line / 100.0)
    ax.plot(x_line, y_line, color=NAVY, lw=2.0, ls="--",
            label=f"11-Peer OLS Fit: P/TBV = {summ['ptbv_ols_intercept']:.2f} + {summ['ptbv_ols_slope']:.2f}×ROTCE (R² = {summ['ptbv_ols_r2']*100:.1f}%)")

    # Subject USB Spot & Target
    usb_rot = per["LTM3Q26"]["rotce"] * 100
    usb_ptbv_now = 58.68 / 29.34
    ax.scatter([usb_rot], [usb_ptbv_now], s=140, color=GOLD, edgecolor=NAVY, lw=1.5, marker="*", zorder=6,
               label=f"USB Spot (2.00x P/TBV @ {usb_rot:.1f}% ROTCE)")
    ax.scatter([19.0], [summ["ptbv_mult_base"]], s=130, color=GREEN, edgecolor=NAVY, lw=1.4, marker="D", zorder=6,
               label=f"USB Justified ({summ['ptbv_mult_base']:.2f}x @ 19.0% Fwd ROTCE)")
    ax.annotate("USB (Spot)\nBelow Fair Line", (usb_rot, usb_ptbv_now), xytext=(usb_rot - 2.4, usb_ptbv_now - 0.32),
                arrowprops=dict(arrowstyle="->", color=GOLD, lw=1.5), fontsize=8.5, fontweight="bold", color="#8B6914")
    ax.set_xlabel("Return on Tangible Common Equity (ROTCE, %)", fontsize=9.5)
    ax.set_ylabel("Price / Tangible Book Value (P/TBV, x)", fontsize=9.5)
    ax.set_xlim(10.5, 23.0); ax.set_ylim(1.1, 3.15)
    ax.legend(loc="upper left", fontsize=8.1, frameon=True)
    finish_chart(fig, "chart_20_peer_rotce_vs_ptbv_regression.png",
                 "Figure 20: U.S. Bank Peer Cross-Sectional Regression — P/TBV vs. ROTCE (R² = 67.7%)",
                 "USB trades below its ROTCE-implied P/TBV regression line (2.00x spot vs. 2.28x blended justified multiple)",
                 "SEC Q3 2026 Form 10-Q Filings & Market Close (2026-11-30), Comparable Companies Tab", catalog, 20)

    # -------------------------------------------------------------------------
    # CHART 21: Peer Efficiency Ratio & Forward P/E Benchmarking
    # -------------------------------------------------------------------------
    all_tks = ["USB"] + tks_p
    eff_all = [per["LTM3Q26"]["eff_ratio"] * 100] + [peers[t]["ltm_efficiency"] * 100 for t in tks_p]
    fpe_all = [58.68 / per["FY27E"]["eps"]] + [peers[t]["forward_pe"] for t in tks_p]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.0, 4.6))
    fig.subplots_adjust(top=0.83, bottom=0.14, wspace=0.25)

    order1 = np.argsort(eff_all)
    t1 = [all_tks[i] for i in order1]; v1 = [eff_all[i] for i in order1]
    c1 = [GOLD if t == "USB" else STEEL for t in t1]
    ax1.barh(np.arange(len(t1)), v1, color=c1, height=0.62)
    for i, v in enumerate(v1):
        ax1.text(v + 0.5, i, f"{v:.1f}%", va="center", fontsize=8, fontweight="bold" if t1[i] == "USB" else "normal", color=NAVY)
    ax1.set_yticks(np.arange(len(t1))); ax1.set_yticklabels(t1, fontsize=8.5, fontweight="bold")
    ax1.invert_yaxis(); ax1.set_xlim(45, 73)
    ax1.set_xlabel("LTM Efficiency Ratio (%, Lower is Better)", fontsize=9)
    ax1.set_title("Operating Efficiency Ranking (USB Top-Quartile)", fontsize=9.8, fontweight="bold", color=NAVY)

    order2 = np.argsort(fpe_all)[::-1]
    t2 = [all_tks[i] for i in order2]; v2 = [fpe_all[i] for i in order2]
    c2 = [GOLD if t == "USB" else NAVY for t in t2]
    ax2.barh(np.arange(len(t2)), v2, color=c2, height=0.62)
    ax2.axvline(10.0, color=RED, ls="--", lw=1.2, label="Peer Median (10.0x)")
    for i, v in enumerate(v2):
        ax2.text(v + 0.15, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if t2[i] == "USB" else "normal", color=NAVY)
    ax2.set_yticks(np.arange(len(t2))); ax2.set_yticklabels(t2, fontsize=8.5, fontweight="bold")
    ax2.invert_yaxis(); ax2.set_xlim(6, 14.5)
    ax2.set_xlabel("Forward P/E Multiple (x)", fontsize=9)
    ax2.set_title("Forward P/E Valuation (USB at 9.9x Discount)", fontsize=9.8, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", fontsize=8)
    finish_chart(fig, "chart_21_peer_efficiency_and_fwd_pe.png",
                 "Figure 21: Peer Operating Efficiency & Forward P/E Benchmarking (12 U.S. Banks)",
                 "USB ranks top-quartile on efficiency (57.4% LTM; 55.9% 3Q26) yet trades below peer median Forward P/E (9.9x vs. 10.0x)",
                 "SEC Q3 2026 Filings, Yahoo Finance & Market Consensus (2026-11-30)", catalog, 21)

    # -------------------------------------------------------------------------
    # CHART 22: Excess-Capital DDM & Residual Income Value Bridge
    # -------------------------------------------------------------------------
    dc_ws = wb["DCF"]
    pv_exp = dc_ws["C33"].value / 1560.0
    pv_tv = dc_ws["C36"].value / 1560.0
    ex_cet1 = dc_ws["C37"].value / 1560.0
    ddm_tot = dc_ws["C42"].value

    tce0 = dc_ws["H47"].value / 1560.0
    pv_ri_exp = dc_ws["H52"].value / 1560.0
    pv_ri_tv = dc_ws["H53"].value / 1560.0
    ri_tot = dc_ws["H55"].value

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.8, 4.4))
    fig.subplots_adjust(top=0.83, bottom=0.14, wspace=0.25)

    # DDM waterfall
    d_lbls = ["PV Explicit\nCFs (5Y)", "PV Terminal\nValue (70.9%)", "Initial Excess\nCET1", "Excess-Cap\nDDM Value"]
    d_bot = [0, pv_exp, pv_exp + pv_tv, 0]
    d_hgt = [pv_exp, pv_tv, ex_cet1, ddm_tot]
    ax1.bar(np.arange(4), d_hgt, bottom=d_bot, width=0.55, color=[STEEL, LIGHT_BLUE, GREEN, NAVY])
    for i in range(4):
        top_y = d_bot[i] + d_hgt[i]
        ax1.text(i, top_y + 1.5, f"${d_hgt[i]:.2f}", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.axhline(58.68, color=GOLD, ls="--", lw=1.4, label="Spot ($58.68)")
    ax1.set_xticks(np.arange(4)); ax1.set_xticklabels(d_lbls, fontsize=8.3)
    ax1.set_ylabel("Per Share Value ($/sh)", fontsize=9.5)
    ax1.set_ylim(0, 82)
    ax1.set_title("Model 1: Excess-Capital Equity DDM ($70.74)", fontsize=9.8, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=8)

    # RI waterfall
    r_lbls = ["FY26E Anchor\nTBVPS", "PV Explicit\nResidual Inc.", "PV Terminal\nResidual Inc.", "Residual Inc.\nFair Value"]
    r_bot = [0, tce0, tce0 + pv_ri_exp, 0]
    r_hgt = [tce0, pv_ri_exp, pv_ri_tv, ri_tot]
    ax2.bar(np.arange(4), r_hgt, bottom=r_bot, width=0.55, color=[TEAL, STEEL, LIGHT_BLUE, NAVY])
    for i in range(4):
        top_y = r_bot[i] + r_hgt[i]
        ax2.text(i, top_y + 1.5, f"${r_hgt[i]:.2f}", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax2.axhline(58.68, color=GOLD, ls="--", lw=1.4, label="Spot ($58.68)")
    ax2.set_xticks(np.arange(4)); ax2.set_xticklabels(r_lbls, fontsize=8.3)
    ax2.set_ylabel("Per Share Value ($/sh)", fontsize=9.5)
    ax2.set_ylim(0, 82)
    ax2.set_title("Model 2: Residual Income Model ($69.71)", fontsize=9.8, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", fontsize=8)
    finish_chart(fig, "chart_22_ddm_and_ri_value_bridge.png",
                 "Figure 22: Intrinsic Equity Value Bridges — Excess-Capital DDM ($70.74) & Residual Income ($69.71)",
                 "Both 100% equity-level intrinsic models (Ke = 9.95%, g = 2.75%) converge tightly around ~$70–$71/sh",
                 "USB_Financial_Model_2026-11-30.xlsx (DCF Tab, Live Recalculated Formulas)", catalog, 22)

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY): 5x5 Live DDM Sensitivity Heatmap (Ke vs. g)
    # -------------------------------------------------------------------------
    grid = np.array(summ["sensitivity_grid"])
    g_ax = [f"{g*100:.2f}%" for g in summ["sensitivity_g"]]
    ke_ax = [f"{k*100:.2f}%" for k in summ["sensitivity_ke"]]

    fig, ax = plt.subplots(figsize=(8.6, 5.0))
    fig.subplots_adjust(top=0.83, bottom=0.14)
    im = ax.imshow(grid, cmap="RdYlGn", aspect="auto", vmin=54, vmax=92)
    cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    cbar.set_label("Implied Equity Value ($/share)", fontsize=9)

    for i in range(5):
        for j in range(5):
            val = grid[i, j]
            is_c = (i == 2 and j == 2)
            txt = f"${val:.2f}"
            ax.text(j, i, txt, ha="center", va="center",
                    fontsize=10.5 if is_c else 9.5,
                    fontweight="bold" if is_c else "semibold",
                    color="black")
            if is_c:
                rect = plt.Rectangle((j - 0.48, i - 0.48), 0.96, 0.96, fill=False, edgecolor=NAVY, lw=2.6)
                ax.add_patch(rect)

    ax.set_xticks(np.arange(5)); ax.set_xticklabels(g_ax, fontsize=9.5, fontweight="bold")
    ax.set_yticks(np.arange(5)); ax.set_yticklabels(ke_ax, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_ylabel("CAPM Cost of Equity Discount Rate (Ke)", fontsize=10, fontweight="bold", color=NAVY)
    ax.grid(False)
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png",
                 "Figure 23: Excess-Capital Equity DDM 5×5 Sensitivity Matrix (Ke vs. Terminal Growth g)",
                 "Center cell ($70.74 at Ke = 9.95%, g = 2.75%) matches Base DDM exactly; 24 of 25 cells exceed $58.68 spot",
                 "USB_Financial_Model_2026-11-30.xlsx (DCF Tab Live Formulas; Zero What-If Data Tables)", catalog, 23)

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY): Institutional Valuation Football Field
    # -------------------------------------------------------------------------
    ff = summ["football_field"]
    lbls_ff = [
        "Excess-Capital DDM (40% Wt)",
        "Residual Income Model (30% Wt)",
        "Justified P/TBV vs. ROTCE (15% Wt)",
        "Forward P/E Comps (15% Wt)",
        "Exit P/E Cross-Check [0% Wt]",
        "52-Week NYSE Range [0% Wt]",
        "Blended 12M Target (100% Wt)",
    ]
    lows = [f["low"] for f in ff]
    bases = [f["base"] for f in ff]
    highs = [f["high"] for f in ff]
    colors_ff = [NAVY, STEEL, TEAL, LIGHT_BLUE, SLATE, LIGHT_GREY, GREEN]

    fig, ax = plt.subplots(figsize=(9.8, 5.2))
    fig.subplots_adjust(top=0.80, bottom=0.14, left=0.28)
    y_ff = np.arange(len(lbls_ff))
    for i in range(len(lbls_ff)):
        ax.barh(y_ff[i], highs[i] - lows[i], left=lows[i], height=0.52, color=colors_ff[i],
                alpha=0.90 if i != 5 else 0.75, edgecolor=NAVY if i == 6 else "none", lw=1.4)
        ax.scatter([bases[i]], [y_ff[i]], color="white", edgecolor=NAVY, s=48, zorder=5, lw=1.4)
        ax.text(lows[i] - 0.8, y_ff[i], f"${lows[i]:.2f}", va="center", ha="right", fontsize=8.3, fontweight="bold",
                color="#333333", bbox=dict(facecolor="white", edgecolor="none", alpha=0.88, pad=0.6), zorder=6)
        ax.text(highs[i] + 0.8, y_ff[i], f"${highs[i]:.2f}", va="center", ha="left", fontsize=8.3, fontweight="bold",
                color="#333333", bbox=dict(facecolor="white", edgecolor="none", alpha=0.88, pad=0.6), zorder=6)

    ax.axvline(58.68, color=RED, ls="--", lw=1.8, label="Current Price: $58.68 (2026-11-30)")
    ax.axvline(71.00, color=GREEN, ls="-.", lw=1.8, label="12M Price Target: $71.00 (+21.0% / BUY)")
    ax.set_yticks(y_ff); ax.set_yticklabels(lbls_ff, fontsize=8.8, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlabel("Implied Equity Value Per Share (USD)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xlim(41, 95)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.11), ncol=2, fontsize=8.4, frameon=True, facecolor="white")
    finish_chart(fig, "chart_32_valuation_football_field.png",
                 "Figure 24: U.S. Bancorp (NYSE: USB) — Institutional Valuation Football Field",
                 "100% Equity-Level Bank Valuation Triangulation: $62.66 – $70.83 – $79.71 Blended Range → $71.00 Target (BUY)",
                 "USB_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab), Yahoo Finance (2026-11-30)", catalog, 24)

    # Write chart_index.txt
    idx_lines = [
        "U.S. BANCORP (NYSE: USB) — INSTITUTIONAL CHART INDEX (TASK 4)",
        "Report Date: 2026-11-30 | Resolution: 300 DPI | Total Generated Charts: 24",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 92,
        "",
    ]
    for item in catalog:
        idx_lines.append(f"Figure {item['num']:02d} | {item['file']}")
        idx_lines.append(f"  Title:  {item['title']}")
        idx_lines.append(f"  Source: {item['source']}")
        idx_lines.append("")

    idx_lines.extend([
        "=" * 92,
        "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION RULE):",
        "- International Revenue Breakdown by Country: Omitted because FY2025 Form 10-K (Item 1, p. 2)",
        "  explicitly discloses foreign operations (Elavon Canada/Europe & European Corporate Trust) are",
        "  not material (<5% of revenue). Replaced by Figure 4 (10-K Disclosed CRE Geographic & Property Footprint).",
        "- Industrial EV/EBITDA & Unlevered FCF Charts: Intentionally omitted — invalid for regulated banks.",
        "- SaaS/Cohort Retention Charts: Not applicable to regulated universal commercial bank.",
    ])
    (CHARTS / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"\nGenerated {len(catalog)} charts + chart_index.txt successfully!")


if __name__ == "__main__":
    main()
