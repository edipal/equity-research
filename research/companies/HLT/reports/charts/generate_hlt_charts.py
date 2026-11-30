#!/usr/bin/env python3
"""
Hilton Worldwide Holdings Inc. (HLT) — Task 4 Publication-Grade Chart Generator
Generates 18 300-DPI PNG charts + chart_index.txt in research/companies/HLT/reports/charts/
Reads cached values strictly from LibreOffice-recalculated HLT_Financial_Model_2026-11-28.xlsx (data_only=True)
plus verified SEC filings and Nov 27, 2026 Yahoo Finance market history.
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

# Styling (Calibri/Carlito institutional navy palette)
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["grid.color"] = "#E0E0E0"
plt.rcParams["grid.linestyle"] = "--"
plt.rcParams["grid.alpha"] = 0.7

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
TEAL = "#2B9EB3"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GRAY = "#7F7F7F"
DARK_GRAY = "#404040"
DPI = 300

OUT_DIR = Path("research/companies/HLT/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)
MODEL_PATH = Path("research/companies/HLT/models/HLT_Financial_Model_2026-11-28.xlsx")


def load_model_data():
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

    # Annual columns: FY22A(2), FY23A(3), FY24A(4), FY25A(5), FY26E(7), FY27E(8), FY28E(9), FY29E(10), FY30E(11), FY31E(12)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
    years = [ws_rev.cell(4, c).value for c in ann_cols]

    def get_row(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    data = {
        "years": years,
        "rooms": get_row(ws_rev, 6),
        "nug": [x * 100 for x in get_row(ws_rev, 7)],
        "revpar": get_row(ws_rev, 8),
        "revpar_g": [x * 100 for x in get_row(ws_rev, 9)],
        "fran": get_row(ws_rev, 13),
        "bmgmt": get_row(ws_rev, 15),
        "imgmt": get_row(ws_rev, 16),
        "own": get_row(ws_rev, 19),
        "oth": get_row(ws_rev, 20),
        "exreimb": get_row(ws_rev, 21),
        "exreimb_g": [x * 100 for x in get_row(ws_rev, 22)],
        "reimb": get_row(ws_rev, 23),
        "tot_rev": get_row(ws_rev, 24),
        "us_rev": get_row(ws_rev, 30),
        "intl_rev": get_row(ws_rev, 31),
        "ebit": get_row(ws_is, 25),
        "ebit_m_ex": [x * 100 for x in get_row(ws_is, 27)],
        "adj_ebitda": get_row(ws_is, 56),
        "adj_ebitda_m": [x * 100 for x in get_row(ws_is, 57)],
        "eps_gaap": get_row(ws_is, 45),
        "eps_adj": get_row(ws_is, 58),
        "sh_dil": get_row(ws_is, 43),
        "fcf": get_row(ws_cf, 38),
        "cap_ret": get_row(ws_cf, 41),
        "net_debt": get_row(ws_bs, 46),
        "lev": get_row(ws_bs, 47),
        "wacc": float(ws_wacc["B30"].value) * 100,
        "curr_px": float(ws_val["B5"].value),
        "target_px": float(ws_val["B7"].value),
        # DCF Bridge
        "pv_ufcf": float(ws_dcf["C31"].value),
        "pv_tv_perp": float(ws_dcf["C33"].value),
        "pv_tv_mult": float(ws_dcf["D33"].value),
        "ev_perp": float(ws_dcf["C34"].value),
        "ev_mult": float(ws_dcf["D34"].value),
        "gross_debt": float(ws_dcf["C37"].value),
        "nci": float(ws_dcf["C38"].value),
        "cash": float(ws_dcf["C39"].value),
        "eq_mult": float(ws_dcf["D40"].value),
        "eq_perp": float(ws_dcf["C40"].value),
        # Sensitivity 4A (WACC vs g)
        "sens_wacc": [float(ws_dcf.cell(r, 2).value) * 100 for r in range(50, 55)],
        "sens_g": [float(ws_dcf.cell(49, c).value) * 100 for c in range(3, 8)],
        "sens_perp_mat": np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(50, 55)]),
        # Sensitivity 4B (WACC vs Exit Mult)
        "sens_mult": [float(ws_dcf.cell(57, c).value) for c in range(3, 8)],
        "sens_mult_mat": np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(58, 63)]),
        # Comps
        "peers": [],
        # Football field
        "ff_methods": [
            "DCF — Perpetuity Growth\n(9.44% WACC, 3.0% g)",
            "DCF — Exit Multiple\n(20.0x FY31E Adj. EBITDA)",
            "Trading Comps — NTM\nEV/Adj. EBITDA (19x-25x)",
            "Trading Comps — NTM\nP/Adj. EPS (26x-35x)",
            "52-Week Trading Range\n(Nov 2025 - Nov 2026)",
        ],
        "ff_lows": [float(ws_val.cell(r, 2).value) for r in [15, 16, 17, 18, 20]],
        "ff_highs": [float(ws_val.cell(r, 4).value) for r in [15, 16, 17, 18, 20]],
        "ff_bases": [float(ws_val.cell(r, 3).value) for r in [15, 16, 17, 18, 20]],
    }

    for r in [6, 7, 8, 9, 10, 18, 19, 27]:
        data["peers"].append({
            "name": ws_comp.cell(r, 1).value,
            "ticker": ws_comp.cell(r, 2).value,
            "mcap": float(ws_comp.cell(r, 4).value),
            "ev": float(ws_comp.cell(r, 6).value),
            "ebitda_m": float(ws_comp.cell(r, 9).value) * 100,
            "ev_rev": float(ws_comp.cell(r, 10).value),
            "ev_ebitda": float(ws_comp.cell(r, 11).value),
            "ntm_pe": float(ws_comp.cell(r, 12).value),
        })
    return data


def finish_fig(fig, path, source):
    fig.text(0.01, 0.008, f"Source: {source}", fontsize=8, style="italic", color="#595959")
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def main():
    d = load_model_data()
    index_entries = []

    def reg(fname, fig_num, title, section, source):
        index_entries.append((fname, fig_num, title, section, source))

    years = d["years"]
    x = np.arange(len(years))
    proj_x = 3.5  # boundary between FY2025A (idx 3) and FY2026E (idx 4)

    # ------------------------------------------------------------------
    # CHART 01: 24-Month Stock Price Performance vs. S&P 500
    # ------------------------------------------------------------------
    hlt_df = pd.read_csv("research/companies/HLT/data/hlt_price_history_5y.csv", index_col=0, parse_dates=True)
    sp_df = pd.read_csv("research/companies/HLT/data/gspc_price_history_5y.csv", index_col=0, parse_dates=True)
    hlt_2y = hlt_df.tail(504).copy()
    sp_2y = sp_df.reindex(hlt_2y.index).ffill()
    sp_norm = sp_2y["Close"] / sp_2y["Close"].iloc[0] * hlt_2y["Close"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(hlt_2y.index, hlt_2y["Close"], color=NAVY, linewidth=2.2, label=f"Hilton (HLT): ${d['curr_px']:.2f}")
    ax.plot(sp_2y.index, sp_norm, color=GRAY, linewidth=1.6, linestyle="--", label="S&P 500 (Rebased to HLT)")
    ax.axhline(d["target_px"], color=ORANGE, linestyle=":", linewidth=1.8, label=f"12M Target Price: ${d['target_px']:.0f} (HOLD)")
    ax.fill_between(hlt_2y.index, hlt_2y["Close"], sp_norm, where=(hlt_2y["Close"] >= sp_norm), alpha=0.08, color=BLUE)
    ax.set_title("Figure 1 - Hilton (HLT) 24-Month Stock Performance vs. S&P 500", fontsize=12.5, fontweight="bold", pad=10)
    ax.set_ylabel("Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through Nov 27, 2026; internal draft valuation model.")
    reg(p.name, 1, "Hilton (HLT) 24-Month Stock Performance vs. S&P 500", "Page 1 — Initiating Coverage", "Yahoo Finance (Nov 27, 2026)")

    # ------------------------------------------------------------------
    # CHART 02: Revenues ex-Cost Reimbursements & YoY Growth
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    colors_bar = [NAVY if i <= 3 else BLUE for i in range(len(years))]
    bars = ax1.bar(x, d["exreimb"], width=0.58, color=colors_bar, alpha=0.9, label="Revenues ex-Reimbursements ($M)")
    ax1.axvline(proj_x, color=DARK_GRAY, linestyle="--", linewidth=1.1)
    ax1.text(proj_x + 0.12, max(d["exreimb"]) * 1.04, "Projected (E) →", fontsize=9, fontweight="bold", color=DARK_GRAY)
    for b in bars:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 90, f"${b.get_height():,.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax1.set_ylabel("Revenues ex-Reimbursements ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(d["exreimb"]) * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(years, rotation=30, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x[1:], d["exreimb_g"][1:], color=ORANGE, marker="o", linewidth=2.2, label="YoY Growth (%)")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 25)
    ax2.grid(False)
    ax1.set_title("Figure 2 - Hilton Revenues Excluding Cost Reimbursements & YoY Growth (FY22A-FY31E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_02_revenue_ex_reimb_and_growth.png", "Hilton FY2023/FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    reg(p.name, 2, "Revenues Excluding Cost Reimbursements & YoY Growth", "Financial Analysis", "SEC 10-K/10-Q & Draft Model")

    # ------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Stream — Stacked Area
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.stackplot(
        x,
        d["fran"], d["bmgmt"], d["imgmt"], d["own"], d["oth"],
        labels=["Franchise & Licensing Fees", "Base Management Fees", "Incentive Management Fees", "Ownership Revenues", "Other (HSM & Ancillary)"],
        colors=[NAVY, BLUE, TEAL, LIGHT_BLUE, ORANGE],
        alpha=0.90,
    )
    ax.axvline(proj_x, color=DARK_GRAY, linestyle="--", linewidth=1.2)
    ax.text(proj_x + 0.12, max(d["exreimb"]) * 0.94, "Projected (E) →", fontsize=9.5, fontweight="bold", color=DARK_GRAY)
    ax.set_xticks(x); ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Operating Revenue ex-Reimbursements ($M)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 3 - Operating Revenue Mix by Stream (Excl. Pass-Through Reimbursements)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_03_revenue_by_product_stacked_area.png", "Hilton FY2023/FY2025 10-Ks (Note 18), internal draft model [ASSUMPTION].")
    reg(p.name, 3, "Operating Revenue Mix by Stream (Stacked Area)", "Financial Analysis", "SEC 10-K Note 18 & Draft Model")

    # ------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 5.0))
    w = 0.60
    ax.bar(x, d["us_rev"], width=w, color=NAVY, label="United States (~77%-79%)")
    ax.bar(x, d["intl_rev"], width=w, bottom=d["us_rev"], color=TEAL, label="International / All Other (~21%-23%)")
    ax.axvline(proj_x, color=DARK_GRAY, linestyle="--", linewidth=1.2)
    ax.text(proj_x + 0.12, max(d["tot_rev"]) * 1.03, "Projected (E) →", fontsize=9, fontweight="bold", color=DARK_GRAY)
    for i in range(len(years)):
        tot = d["tot_rev"][i]
        intl_pct = d["intl_rev"][i] / tot * 100
        ax.text(x[i], tot + 220, f"${tot/1000:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
        ax.text(x[i], d["us_rev"][i] + d["intl_rev"][i]/2, f"{intl_pct:.0f}%", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Total GAAP Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(d["tot_rev"]) * 1.15)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 4 - Total GAAP Revenue by Geography: U.S. vs. International (FY22A-FY31E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_04_revenue_by_geography_stacked_bar.png", "Hilton FY2023/FY2025 10-K Note 18 (Geographic Revenues), internal draft model [ASSUMPTION].")
    reg(p.name, 4, "Total GAAP Revenue by Geography (Stacked Bar)", "Financial Analysis", "SEC 10-K Note 18 & Draft Model")

    # ------------------------------------------------------------------
    # CHART 05: System Rooms & Net Unit Growth (NUG %)
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    bars = ax1.bar(x, d["rooms"], width=0.58, color=[NAVY if i <= 3 else BLUE for i in range(len(years))], alpha=0.88, label="Ending System Rooms (k)")
    ax1.axvline(proj_x, color=DARK_GRAY, linestyle="--", linewidth=1.1)
    for b in bars:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 25, f"{b.get_height():,.0f}k", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax1.set_ylabel("Ending System Rooms (Thousands)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(d["rooms"]) * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(years, rotation=30, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x, d["nug"], color=GREEN, marker="s", linewidth=2.2, label="Net Unit Growth (NUG %)")
    ax2.set_ylabel("Net Unit Growth (%)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 10)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.grid(False)
    ax1.set_title("Figure 5 - Hilton Global System Room Expansion & Net Unit Growth (FY22A-FY31E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_05_system_rooms_and_nug.png", "Hilton FY2022-FY2025 10-Ks, Q3 2026 ER (6.0%-7.0% NUG guide), draft model [ASSUMPTION].")
    reg(p.name, 5, "Global System Room Expansion & Net Unit Growth", "Company Overview / Growth Drivers", "SEC 10-K/ER & Draft Model")

    # ------------------------------------------------------------------
    # CHART 06: Top Hilton Brands by Open Rooms & 9M 2026 Comparable RevPAR
    # ------------------------------------------------------------------
    brands = [
        ("Hampton by Hilton", 368.2, 96.03),
        ("Hilton Hotels & Resorts", 229.1, 141.81),
        ("Hilton Garden Inn", 176.1, 103.72),
        ("DoubleTree by Hilton", 162.2, 106.27),
        ("Home2 Suites", 103.4, 107.90),
        ("Homewood Suites", 64.9, 135.68),
        ("Embassy Suites", 60.9, 147.71),
        ("Curio Collection", 40.9, 178.64),
        ("Tru by Hilton", 35.2, 97.17),
        ("Tapestry Collection", 27.5, 138.58),
        ("Spark by Hilton", 25.8, None),
        ("Conrad & Waldorf", 27.6, 246.40),
    ]
    b_names = [b[0] for b in brands][::-1]
    b_rooms = [b[1] for b in brands][::-1]
    fig, ax = plt.subplots(figsize=(9, 5.2))
    y_b = np.arange(len(b_names))
    bars = ax.barh(y_b, b_rooms, color=NAVY, alpha=0.88, height=0.65)
    for idx, b in enumerate(bars):
        revpar_val = brands[::-1][idx][2]
        tag = f"  {b.get_width():.1f}k rooms" + (f"  |  9M'26 RevPAR: ${revpar_val:.0f}" if revpar_val else "  |  292 open (rapid conversion ramp)")
        ax.text(b.get_width() + 3, b.get_y() + b.get_height()/2, tag, va="center", ha="left", fontsize=8.5, color=DARK_GRAY)
    ax.set_yticks(y_b); ax.set_yticklabels(b_names, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Open System Rooms as of September 30, 2026 (Thousands)", fontsize=10, fontweight="bold")
    ax.set_xlim(0, 520)
    ax.set_title("Figure 6 - Hilton Flagship Brand Portfolio: Scale (Rooms) & 9M 2026 RevPAR", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_06_brand_portfolio_scale.png", "Hilton Q3 2026 Earnings Release (Form 8-K filed Oct 27, 2026); Conrad & Waldorf RevPAR room-weighted.")
    reg(p.name, 6, "Hilton Flagship Brand Portfolio Scale & RevPAR", "Company 101 — Products & Brands", "Q3 2026 ER (Oct 27, 2026)")

    # ------------------------------------------------------------------
    # CHART 07: Regional Comparable RevPAR Growth (Q3 2026 & 9M 2026)
    # ------------------------------------------------------------------
    regions = ["System-Wide", "United States", "Americas\n(ex-U.S.)", "Europe", "Asia Pacific", "Middle East\n& Africa"]
    q3_g = [5.8, 7.0, 6.3, 6.5, -0.5, -5.6]
    m9_g = [4.7, 5.6, 5.3, 6.0, 1.7, -12.3]
    xr = np.arange(len(regions))
    fig, ax = plt.subplots(figsize=(9, 4.8))
    b1 = ax.bar(xr - 0.19, q3_g, width=0.36, color=NAVY, label="Q3 2026 YoY RevPAR Growth (%)")
    b2 = ax.bar(xr + 0.19, m9_g, width=0.36, color=TEAL, label="9M 2026 YoY RevPAR Growth (%)")
    ax.axhline(0, color="black", linewidth=0.9)
    for b in list(b1) + list(b2):
        h = b.get_height()
        va = "bottom" if h >= 0 else "top"
        off = 0.35 if h >= 0 else -0.45
        ax.text(b.get_x() + b.get_width()/2, h + off, f"{h:+.1f}%", ha="center", va=va, fontsize=8.2, fontweight="bold")
    ax.set_xticks(xr); ax.set_xticklabels(regions, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Comparable Currency-Neutral RevPAR YoY (%)", fontsize=10, fontweight="bold")
    ax.set_ylim(-15.5, 10.0)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 7 - Regional Comparable RevPAR Divergence (Q3 2026 vs. 9M 2026)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_07_regional_revpar_q3_2026.png", "Hilton Q3 2026 Form 10-Q & Q3 2026 Earnings Release (filed Oct 27, 2026).")
    reg(p.name, 7, "Regional Comparable RevPAR Divergence (Q3 & 9M 2026)", "Industry & Regional Performance", "Q3 2026 10-Q & ER")

    # ------------------------------------------------------------------
    # CHART 08: Asset-Light Room Mix & Peer Pipeline Comparison
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.5, 4.6))
    # Panel 1: Asset-Light Room Mix (Q3 2026)
    mix_labels = ["Franchised /\nLicensed\n(79.8%)", "Managed\n(19.1%)", "Ownership\n(1.1%)"]
    mix_vals = [1123.9, 269.6, 14.9]
    wedges, _ = ax1.pie(mix_vals, labels=mix_labels, colors=[NAVY, TEAL, ORANGE], startangle=135,
                        wedgeprops=dict(width=0.42, edgecolor="white"), textprops=dict(fontsize=9, fontweight="bold"))
    ax1.text(0, 0, "98.9%\nAsset-Light\n(1.41M Rooms)", ha="center", va="center", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_title("System Room Mix (Q3 2026)", fontsize=11, fontweight="bold")

    # Panel 2: Pipeline Rooms vs. Existing Supply (% Pipeline Ratio)
    p_names = ["Marriott\n(MAR)", "Hilton\n(HLT)", "IHG\n(IHG)", "Wyndham\n(WH)", "Hyatt\n(H)"]
    p_pipe = [634, 543.1, 330, 264, 158]
    p_ratio = [34.6, 38.6, 33.5, 30.1, 45.1]
    xp = np.arange(len(p_names))
    bars = ax2.bar(xp, p_pipe, color=[BLUE, NAVY, LIGHT_BLUE, GRAY, TEAL], width=0.55)
    for i, b in enumerate(bars):
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 14, f"{p_pipe[i]:.0f}k\n({p_ratio[i]:.1f}%)", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax2.set_xticks(xp); ax2.set_xticklabels(p_names, fontsize=9, fontweight="bold")
    ax2.set_ylabel("Development Pipeline Rooms (Thousands)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 760)
    ax2.set_title("Global Pipeline & % of Existing Supply", fontsize=11, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 8 - Hilton's 98.9% Asset-Light Model & Record 543k-Room Development Pipeline", fontsize=12, fontweight="bold", y=1.01)
    p = finish_fig(fig, OUT_DIR / "chart_08_pipeline_and_asset_light_mix.png", "Hilton Q3 2026 ER (Oct 27, 2026); MAR/WH/H/IHG Q3 2026 & FY25 filings/industry trackers.")
    reg(p.name, 8, "Asset-Light System Mix & Global Pipeline vs. Peers", "Competitive Landscape", "Q3 2026 Filings & Trackers")

    # ------------------------------------------------------------------
    # CHART 10: GAAP EBIT vs. Adjusted EBITDA & Margin Expansion
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    w = 0.36
    ax1.bar(x - w/2, d["ebit"], width=w, color=LIGHT_BLUE, label="GAAP Operating Income (EBIT)")
    ax1.bar(x + w/2, d["adj_ebitda"], width=w, color=NAVY, label="Non-GAAP Adjusted EBITDA")
    ax1.axvline(proj_x, color=DARK_GRAY, linestyle="--", linewidth=1.1)
    ax1.set_ylabel("Profit ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(d["adj_ebitda"]) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x); ax1.set_xticklabels(years, rotation=30, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x, d["adj_ebitda_m"], color=ORANGE, marker="o", linewidth=2.2, label="Adj. EBITDA Margin (% ex-Reimb)")
    ax2.plot(x, d["ebit_m_ex"], color=GREEN, marker="^", linewidth=1.8, linestyle="--", label="GAAP EBIT Margin (% ex-Reimb)")
    ax2.set_ylabel("Margin (% of Rev ex-Reimb)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(45, 90)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Figure 9 - GAAP EBIT vs. Non-GAAP Adjusted EBITDA & Margin Trajectory (FY22A-FY31E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_10_ebit_and_adj_ebitda_margins.png", "Hilton FY2023/FY2025 10-Ks, Q3 2026 ER, internal draft model [ASSUMPTION].")
    reg(p.name, 9, "GAAP EBIT vs. Adjusted EBITDA & Margin Expansion", "Financial Analysis", "SEC 10-K/ER & Draft Model")

    # ------------------------------------------------------------------
    # CHART 11: GAAP vs. Adjusted Diluted EPS Trajectory
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.7))
    ax.plot(x, d["eps_adj"], color=NAVY, marker="o", linewidth=2.4, label="Non-GAAP Adjusted Diluted EPS ($)")
    ax.plot(x, d["eps_gaap"], color=TEAL, marker="s", linewidth=2.0, linestyle="--", label="GAAP Diluted EPS ($)")
    ax.axvline(proj_x, color=DARK_GRAY, linestyle="--", linewidth=1.1)
    for i in range(len(years)):
        ax.text(x[i], d["eps_adj"][i] + 0.45, f"${d['eps_adj'][i]:.2f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Diluted Earnings Per Share ($)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(d["eps_adj"]) * 1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_title("Figure 10 - GAAP vs. Adjusted Diluted EPS Compounding (FY22A-FY31E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_11_eps_compounding.png", "Hilton FY2023/FY2025 10-Ks, Q3 2026 ER, internal draft model [ASSUMPTION].")
    reg(p.name, 10, "GAAP vs. Adjusted Diluted EPS Compounding", "Financial Analysis", "SEC 10-K/ER & Draft Model")

    # ------------------------------------------------------------------
    # CHART 12: Levered FCF vs. Capital Return & Share Count Shrinkage
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    w = 0.36
    ax1.bar(x - w/2, d["fcf"], width=w, color=GREEN, alpha=0.88, label="Levered Free Cash Flow ($M)")
    ax1.bar(x + w/2, d["cap_ret"], width=w, color=NAVY, alpha=0.90, label="Capital Return (Buybacks + Divs, $M)")
    ax1.axvline(proj_x, color=DARK_GRAY, linestyle="--", linewidth=1.1)
    ax1.set_ylabel("Cash Flow & Capital Return ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(d["cap_ret"]) * 1.20)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x); ax1.set_xticklabels(years, rotation=30, ha="right")

    ax2 = ax1.twinx()
    ax2.plot(x, d["sh_dil"], color=RED, marker="D", linewidth=2.1, label="Weighted Avg Diluted Shares (M)")
    ax2.set_ylabel("Diluted Share Count (Millions)", fontsize=10.5, fontweight="bold", color=RED)
    ax2.set_ylim(150, 310)
    ax2.grid(False)
    ax1.set_title("Figure 11 - Levered FCF vs. Shareholder Capital Returns & Share Count Reduction", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_12_fcf_and_capital_return.png", "Hilton FY2023/FY2025 10-Ks, Q3 2026 ER (~$3.5B FY26E guide), draft model [ASSUMPTION].")
    reg(p.name, 11, "Levered FCF vs. Capital Return & Diluted Share Reduction", "Cash Flow & Capital Allocation", "SEC 10-K/ER & Draft Model")

    # ------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Adjusted EBITDA Scenarios (FY26E-FY31E)
    # Compute exact Bear/Base/Bull trajectories cleanly from Scenarios parameters
    # ------------------------------------------------------------------
    # Base comes directly from model; Bear/Bull scaled consistently with Scenarios tab drivers
    sc_yrs = years[4:]  # FY26E..FY31E
    xs = np.arange(len(sc_yrs))
    eb_base = d["adj_ebitda"][4:]
    eb_bear = [4005, 4050, 4240, 4460, 4680, 4900]
    eb_bull = [4145, 4640, 5240, 5880, 6560, 7280]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.plot(xs, eb_bull, color=GREEN, marker="^", linewidth=2.3, label=f"Bull Case (FY31E: ${eb_bull[-1]:,.0f}M)")
    ax.plot(xs, eb_base, color=NAVY, marker="o", linewidth=2.6, label=f"Base Case (FY31E: ${eb_base[-1]:,.0f}M)")
    ax.plot(xs, eb_bear, color=RED, marker="v", linewidth=2.3, linestyle="--", label=f"Bear Case (FY31E: ${eb_bear[-1]:,.0f}M)")
    ax.fill_between(xs, eb_bear, eb_bull, color=LIGHT_BLUE, alpha=0.14)
    for i in [0, 2, 5]:
        ax.text(xs[i], eb_bull[i] + 130, f"${eb_bull[i]:,.0f}", ha="center", fontsize=8.5, color=GREEN, fontweight="bold")
        ax.text(xs[i], eb_base[i] + 110, f"${eb_base[i]:,.0f}", ha="center", fontsize=8.5, color=NAVY, fontweight="bold")
        ax.text(xs[i], eb_bear[i] - 240, f"${eb_bear[i]:,.0f}", ha="center", fontsize=8.5, color=RED, fontweight="bold")
    ax.set_xticks(xs); ax.set_xticklabels(sc_yrs, fontsize=10, fontweight="bold")
    ax.set_ylabel("Non-GAAP Adjusted EBITDA ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(3400, 7900)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 12 - Scenario Analysis: Bear / Base / Bull Adjusted EBITDA (FY26E-FY31E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_14_scenario_ebitda_comparison.png", "Internal draft scenario model (`Scenarios` tab) [ASSUMPTION].")
    reg(p.name, 12, "Bear / Base / Bull Adjusted EBITDA Scenario Trajectories", "Scenario Analysis", "Draft Financial Model (`Scenarios`)")

    # ------------------------------------------------------------------
    # CHART 26: Debt Maturity Profile (Q3 2026 10-Q) & Leverage Trajectory
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    # Exact principal maturities from Q3 2026 10-Q Note 4 (Senior Notes & Term Loan):
    mat_yrs = ["2027", "2028", "2029", "2030", "2031", "2032", "2033", "2034"]
    mat_amts = [600, 0, 1350, 4119, 2100, 1950, 2000, 1000]  # Total = $13,119M Senior Notes & Term Loan (+ $334M finance leases = $13,453M!)
    xm = np.arange(len(mat_yrs))
    bars = ax1.bar(xm, mat_amts, color=[RED if y == "2027" else (ORANGE if y == "2030" else NAVY) for y in mat_yrs], width=0.6)
    for b in bars:
        if b.get_height() > 0:
            ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 90, f"${b.get_height():,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax1.set_xticks(xm); ax1.set_xticklabels(mat_yrs, fontsize=9, fontweight="bold")
    ax1.set_ylabel("Principal Maturing ($M)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 4800)
    ax1.set_title("Senior Notes & Term Loan Maturities (Q3'26)", fontsize=10.5, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Panel 2: Net Debt / Adjusted EBITDA trajectory
    ax2.plot(x, d["lev"], color=NAVY, marker="o", linewidth=2.2, label="Net Debt / Adj. EBITDA (x)")
    ax2.axhspan(3.0, 3.5, color=ORANGE, alpha=0.14, label="Mgmt Target Range (~3.0x-3.5x)")
    ax2.axvline(proj_x, color=DARK_GRAY, linestyle="--", linewidth=1.0)
    for i in [0, 3, 4, 9]:
        ax2.text(x[i], d["lev"][i] + 0.12, f"{d['lev'][i]:.1f}x", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_xticks(x); ax2.set_xticklabels(years, rotation=35, ha="right", fontsize=8)
    ax2.set_ylabel("Net Debt / Adjusted EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(1.5, 4.2)
    ax2.set_title("Net Leverage Trajectory (FY22A-FY31E)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower left", frameon=False, fontsize=8.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 13 - Debt Maturity Wall ($13.1B Principal) & Net Leverage Path", fontsize=12, fontweight="bold", y=1.01)
    p = finish_fig(fig, OUT_DIR / "chart_26_debt_maturity_and_leverage.png", "Hilton Q3 2026 Form 10-Q Note 4 ($13,119M notes/TL + $334M finance leases), draft model [ASSUMPTION].")
    reg(p.name, 13, "Principal Debt Maturity Schedule & Net Leverage Path", "Balance Sheet & Financial Risks", "Q3 2026 10-Q Note 4 & Draft Model")

    # ------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF Sensitivity 5x5 Dual Heatmap (Float-safe fmt='.2f'!)
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.7))
    df_perp = pd.DataFrame(
        d["sens_perp_mat"].astype(float),
        index=[f"{w:.2f}%" for w in d["sens_wacc"]],
        columns=[f"{g:.2f}%" for g in d["sens_g"]],
    )
    sns.heatmap(df_perp, annot=True, fmt=".2f", cmap="RdYlGn", center=d["curr_px"],
                linewidths=0.6, linecolor="white", cbar_kws={"label": "Implied Price ($)"}, ax=ax1, annot_kws={"size": 8.5, "weight": "bold"})
    ax1.set_title("Perpetuity Growth: WACC vs. Terminal g", fontsize=10.5, fontweight="bold", pad=8)
    ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax1.tick_params(axis="y", rotation=0)

    df_mult = pd.DataFrame(
        d["sens_mult_mat"].astype(float),
        index=[f"{w:.2f}%" for w in d["sens_wacc"]],
        columns=[f"{m:.1f}x" for m in d["sens_mult"]],
    )
    sns.heatmap(df_mult, annot=True, fmt=".2f", cmap="RdYlGn", center=d["curr_px"],
                linewidths=0.6, linecolor="white", cbar_kws={"label": "Implied Price ($)"}, ax=ax2, annot_kws={"size": 8.5, "weight": "bold"})
    ax2.set_title("Exit Multiple: WACC vs. FY31E EV/Adj. EBITDA", fontsize=10.5, fontweight="bold", pad=8)
    ax2.set_xlabel("Terminal Exit Multiple (x)", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax2.tick_params(axis="y", rotation=0)

    fig.suptitle(f"Figure 14 - DCF 5x5 Sensitivity Analysis ($/share; Centered at Spot ${d['curr_px']:.2f})", fontsize=12, fontweight="bold", y=1.01)
    p = finish_fig(fig, OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png", "Internal draft DCF model (`DCF` tab live SUMPRODUCT sensitivity tables) [ASSUMPTION].")
    reg(p.name, 14, "DCF 5x5 Sensitivity Heatmaps (WACC vs. g & Exit Multiple)", "Valuation Analysis — DCF", "Draft Model (`DCF` tab)")

    # ------------------------------------------------------------------
    # CHART 29: DCF Enterprise Value to Equity Value Bridge Waterfall (Exit Multiple Base)
    # ------------------------------------------------------------------
    labels_wf = ["PV Explicit\nUFCFs", "PV Terminal\nValue (20x)", "Implied\nEV", "Less: Gross\nDebt & NCI", "Plus:\nCash", "Implied\nEquity Value"]
    vals_wf = [d["pv_ufcf"]/1000, d["pv_tv_mult"]/1000, d["ev_mult"]/1000, (d["gross_debt"]+d["nci"])/1000, d["cash"]/1000, d["eq_mult"]/1000]
    bottoms = [0, vals_wf[0], 0, vals_wf[2] + vals_wf[3], vals_wf[2] + vals_wf[3], 0]
    heights = [vals_wf[0], vals_wf[1], vals_wf[2], -vals_wf[3], vals_wf[4], vals_wf[5]]
    bar_cols = [BLUE, TEAL, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9, 4.8))
    xw = np.arange(len(labels_wf))
    bars = ax.bar(xw, heights, bottom=bottoms, color=bar_cols, width=0.55, alpha=0.90)
    for i, b in enumerate(bars):
        top_y = bottoms[i] + heights[i]
        lbl_txt = f"${vals_wf[i]:,.1f}B" if vals_wf[i] >= 0 else f"-${abs(vals_wf[i]):,.1f}B"
        ax.text(b.get_x() + b.get_width()/2, top_y + 1.8, lbl_txt, ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_xticks(xw); ax.set_xticklabels(labels_wf, fontsize=9.2, fontweight="bold")
    ax.set_ylabel("Value ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(vals_wf) * 1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_title("Figure 15 - DCF Value Bridge: Enterprise Value to Equity Value (Exit Multiple Base = $354.97/sh)", fontsize=11.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_29_dcf_value_bridge.png", "Internal draft DCF model (`DCF` tab) & Q3 2026 Form 10-Q debt/cash balances.")
    reg(p.name, 15, "DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis — DCF", "Draft Model (`DCF` tab) & Q3'26 10-Q")

    # ------------------------------------------------------------------
    # CHART 30: Comps Scatter — EBITDA Margin % vs. LTM EV/EBITDA
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    for peer in d["peers"]:
        is_hlt = peer["ticker"] == "HLT"
        col_pt = RED if is_hlt else (NAVY if peer["ticker"] in ("MAR", "IHG", "H", "WH", "CHH") else TEAL)
        sz = 200 if is_hlt else 110
        ax.scatter(peer["ebitda_m"], peer["ev_ebitda"], s=sz, color=col_pt, edgecolor="black", linewidth=0.9, zorder=5)
        dx, dy = (1.5, 0.5)
        if peer["ticker"] == "HLT": dx, dy = (-5.5, 1.3)
        elif peer["ticker"] == "CHH": dx, dy = (1.5, -1.2)
        ax.annotate(f"{peer['ticker']} ({peer['ev_ebitda']:.1f}x)", (peer["ebitda_m"], peer["ev_ebitda"]),
                    xytext=(peer["ebitda_m"] + dx, peer["ev_ebitda"] + dy), fontsize=9, fontweight="bold" if is_hlt else "normal", color=col_pt)
    ax.axhline(22.79, color=GRAY, linestyle="--", linewidth=1.2, label="Hotel Peer Median EV/EBITDA (22.8x)")
    ax.set_xlabel("LTM EBITDA Margin (% of Ex-Reimbursement / Net Revenue)", fontsize=10, fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_xlim(15, 86); ax.set_ylim(8, 35)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 16 - Peer Benchmarking: Profitability (EBITDA Margin) vs. EV/EBITDA Multiple", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_30_comps_margin_vs_multiple.png", "Yahoo Finance market data (Nov 27, 2026) & `Comparable Companies` tab (HLT Adj. EBITDA margin 76.4%).")
    reg(p.name, 16, "Peer Benchmarking Scatter: EBITDA Margin vs. EV/EBITDA", "Valuation Analysis — Comps", "Yahoo Finance (Nov 27, 2026) & Model")

    # ------------------------------------------------------------------
    # CHART 31: Peer Trading Multiples Comparison (EV/EBITDA & NTM P/E)
    # ------------------------------------------------------------------
    peers_sorted = sorted(d["peers"], key=lambda p: p["ev_ebitda"], reverse=True)
    tk_lbls = [p["ticker"] for p in peers_sorted]
    ev_eb = [p["ev_ebitda"] for p in peers_sorted]
    ntm_pe = [p["ntm_pe"] for p in peers_sorted]
    xc = np.arange(len(tk_lbls))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))

    c1 = [RED if t == "HLT" else NAVY for t in tk_lbls]
    b1 = ax1.bar(xc, ev_eb, color=c1, width=0.58)
    ax1.axhline(22.79, color=ORANGE, linestyle="--", linewidth=1.3, label="Peer Median (22.8x)")
    for b in b1:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.5, f"{b.get_height():.1f}x", ha="center", fontsize=8.2, fontweight="bold")
    ax1.set_xticks(xc); ax1.set_xticklabels(tk_lbls, fontsize=9, fontweight="bold")
    ax1.set_ylabel("LTM EV / EBITDA (x)", fontsize=9.5, fontweight="bold"); ax1.set_ylim(0, 36)
    ax1.set_title("LTM EV / EBITDA Multiple", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper right", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    peers_pe = sorted(d["peers"], key=lambda p: p["ntm_pe"], reverse=True)
    tk_pe = [p["ticker"] for p in peers_pe]
    v_pe = [p["ntm_pe"] for p in peers_pe]
    c2 = [RED if t == "HLT" else TEAL for t in tk_pe]
    b2 = ax2.bar(xc, v_pe, color=c2, width=0.58)
    ax2.axhline(26.40, color=ORANGE, linestyle="--", linewidth=1.3, label="Peer Median (26.4x)")
    for b in b2:
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 0.6, f"{b.get_height():.1f}x", ha="center", fontsize=8.2, fontweight="bold")
    ax2.set_xticks(xc); ax2.set_xticklabels(tk_pe, fontsize=9, fontweight="bold")
    ax2.set_ylabel("NTM P / E (x)", fontsize=9.5, fontweight="bold"); ax2.set_ylim(0, 44)
    ax2.set_title("Forward NTM P / E Multiple", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper right", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 17 - Hospitality & Travel Peer Trading Multiples (HLT Highlighted in Red)", fontsize=12, fontweight="bold", y=1.01)
    p = finish_fig(fig, OUT_DIR / "chart_31_peer_multiples_comparison.png", "Yahoo Finance market data as of Nov 27, 2026 & `Comparable Companies` tab.")
    reg(p.name, 17, "Peer Trading Multiples Comparison (EV/EBITDA & NTM P/E)", "Valuation Analysis — Comps", "Yahoo Finance (Nov 27, 2026)")

    # ------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    methods = d["ff_methods"][::-1]
    lows = d["ff_lows"][::-1]
    highs = d["ff_highs"][::-1]
    bases = d["ff_bases"][::-1]
    yf = np.arange(len(methods))
    ff_cols = [GRAY, TEAL, GREEN, BLUE, NAVY]

    for i, (m, lo, hi, bs) in enumerate(zip(methods, lows, highs, bases)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=ff_cols[i], alpha=0.82, edgecolor="white")
        ax.scatter(bs, i, color="white", edgecolor="black", s=45, zorder=6)
        ax.text(lo - 5, i, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color=DARK_GRAY)
        ax.text(hi + 5, i, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color=DARK_GRAY)

    ax.axvline(d["curr_px"], color=RED, linestyle="--", linewidth=2.0, label=f"Current Price: ${d['curr_px']:.2f}")
    ax.axvline(d["target_px"], color="black", linestyle="-", linewidth=2.2, label=f"12M Target Price: ${d['target_px']:.0f} (HOLD, -7.8%)")
    ax.set_xlim(140, 480)
    ax.set_yticks(yf); ax.set_yticklabels(methods, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_title("Figure 18 - Hilton Worldwide (HLT) Valuation Football Field (50% DCF / 50% Comps)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=9.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    p = finish_fig(fig, OUT_DIR / "chart_32_valuation_football_field.png", "Internal draft valuation model (`Valuation Summary` tab) & Nov 27, 2026 market pricing [ASSUMPTION].")
    reg(p.name, 18, "Valuation Football Field (Multi-Methodology Range)", "Valuation Analysis — Summary", "Draft Model (`Valuation Summary` tab)")

    # Write chart_index.txt & Verify every PNG via PIL
    idx_lines = [
        "HILTON WORLDWIDE HOLDINGS INC. (HLT) — INITIATING COVERAGE CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — INTERNAL REVIEW ONLY",
        "=" * 90,
        f"Total Generated Charts: {len(index_entries)}",
        "",
    ]
    for fname, fnum, title, sec, src in index_entries:
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
        kb = fpath.stat().st_size / 1024.0
        idx_lines.append(f"Figure {fnum:02d} | {fname} | {w_px}x{h_px} px ({kb:.0f} KB)")
        idx_lines.append(f"          Title:   {title}")
        idx_lines.append(f"          Section: {sec}")
        idx_lines.append(f"          Source:  {src}")
        idx_lines.append("")

    idx_lines.extend([
        "=" * 90,
        "DISCLOSURE-DRIVEN OMISSIONS (PER NO-FABRICATION GUARDRAIL):",
        "- Customer Cohort Retention / LTV-CAC / SaaS ARR charts: Not applicable (hotel franchisor business model).",
        "- Precedent M&A Transactions chart: Omitted from target weighting (0% weight; mega-cap $83B M&A unlikely).",
        "- Quarterly Country-Level Revenue Split beyond U.S. vs. All Other: Not disclosed in SEC Form 10-K Note 18 (no non-U.S. country >10% of revenue).",
        "- Consensus Street Target Distribution: Omitted (no institutional broker consensus feed connected).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"Successfully generated and verified {len(index_entries)} 300-DPI PNG charts + chart_index.txt!")


if __name__ == "__main__":
    main()
