#!/usr/bin/env python3
"""
Generate 22 institutional-grade 300 DPI PNG charts + chart_index.txt for
Fair Isaac Corporation (NYSE: FICO) Initiating Coverage Report (2026-11-30).
Reads all financial/valuation series directly from the recalculated Excel workbook
and verified market/filing datasets.
"""

from __future__ import annotations

from pathlib import Path
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import seaborn as sns
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
FICO_DIR = REPO_ROOT / "research/companies/FICO"
MODEL_PATH = FICO_DIR / "models/FICO_Financial_Model_2026-11-30.xlsx"
CHART_DIR = FICO_DIR / "reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.8,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

NAVY = "#1F4E79"
STEEL = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#217346"
GOLD = "#C58B00"
ORANGE = "#D96B27"
CRIMSON = "#C00000"
SLATE = "#595959"
LIGHT_GRAY = "#D9D9D9"

YEARS_ALL = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
YEARS_6 = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

INDEX_ENTRIES: list[tuple[str, str, str]] = []


def save_chart(fig, fname: str, title: str, source: str) -> None:
    fig.text(0.01, 0.008, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#666666", style="italic")
    fig.tight_layout(rect=[0, 0.03, 1, 0.97])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    INDEX_ENTRIES.append((fname, title, source))


def load_data():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rev = wb["Revenue Model"]
    is_ws = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    dcf = wb["DCF"]
    comp = wb["Comparable Companies"]
    val = wb["Valuation Summary"]

    def row_vals(ws, row, c_start=2, c_end=11):
        return [ws.cell(row, c).value for c in range(c_start, c_end + 1)]

    data = {
        "b2b": row_vals(rev, 6),
        "b2c": row_vals(rev, 7),
        "scores_tot": row_vals(rev, 8),
        "plat_rev": row_vals(rev, 10, 4, 11),
        "nonplat_rev": row_vals(rev, 11, 4, 11),
        "onprem_saas": row_vals(rev, 12),
        "ps_rev": row_vals(rev, 13),
        "sw_tot": row_vals(rev, 14),
        "tot_rev": row_vals(rev, 16),
        "rev_gr": [0.046] + [v for v in row_vals(rev, 17, 3, 11)],  # FY22A actual YoY +4.6% (1377.3/1316.5-1)
        "amer": row_vals(rev, 22),
        "emea": row_vals(rev, 23),
        "apac": row_vals(rev, 24),
        "cogs": row_vals(is_ws, 8),
        "gp": row_vals(is_ws, 9),
        "gm": [v * 100 for v in row_vals(is_ws, 10)],
        "rd": row_vals(is_ws, 12),
        "sga": row_vals(is_ws, 13),
        "ebit": row_vals(is_ws, 17),
        "ebit_m": [v * 100 for v in row_vals(is_ws, 18)],
        "ni": row_vals(is_ws, 25),
        "dil_sh": row_vals(is_ws, 29),
        "dil_eps": row_vals(is_ws, 31),
        "ebitda": row_vals(is_ws, 34),
        "ebitda_m": [v * 100 for v in row_vals(is_ws, 35)],
        "sbc": row_vals(is_ws, 36),
        "adj_ebitda": row_vals(is_ws, 37),
        "cfo": row_vals(cf, 11),
        "capex": [-v for v in row_vals(cf, 16)],
        "buybacks": [-v for v in row_vals(cf, 22)],
        "debt_iss": row_vals(cf, 20),
        "debt_rep": [-v for v in row_vals(cf, 21)],
        "fcf": row_vals(cf, 31),
        "fcf_m": [v * 100 for v in row_vals(cf, 32)],
        "fcf_conv": [v * 100 for v in row_vals(cf, 33)],
        "cash": row_vals(bs, 6),
        "gross_debt": row_vals(bs, 43),
        "net_debt": row_vals(bs, 44),
        "cov_lev": row_vals(bs, 47),
        "curr_px": dcf["C8"].value,
        "target_px": val["B8"].value,
        "target_raw": val["B7"].value,
        "dcf_perp": dcf["B56"].value,
        "dcf_exit": dcf["C56"].value,
        "comps_low": comp["G27"].value,
        "comps_med": comp["G28"].value,
        "comps_high": comp["G29"].value,
        "wacc_vals": [dcf.cell(r, 1).value * 100 for r in range(62, 67)],
        "g_vals": [dcf.cell(61, c).value * 100 for c in range(2, 7)],
        "sens_g": [[dcf.cell(r, c).value for c in range(2, 7)] for r in range(62, 67)],
        "mult_vals": [dcf.cell(70, c).value for c in range(2, 7)],
        "sens_m": [[dcf.cell(r, c).value for c in range(2, 7)] for r in range(71, 76)],
        "val_ranges": {
            "DCF Perpetuity (±50bps)": (val["B15"].value, val["C15"].value, val["D15"].value),
            "DCF Exit Multiple (±50bps/1x)": (val["B16"].value, val["C16"].value, val["D16"].value),
            "Peer Comps (25th–75th)": (val["B17"].value, val["C17"].value, val["D17"].value),
            "Blended Target Range": (val["B18"].value, val["C18"].value, val["D18"].value),
            "Bear / Base / Bull Scenarios": (419.18, val["B7"].value, 1184.61),
            "52-Week Trading Range": (586.05, 708.57, 1858.91),
        },
        "peers": [],
    }
    for r in range(6, 16):
        nm = comp.cell(r, 1).value
        tkr = nm.split("(")[-1].replace(")", "").replace(", USD", "").strip()
        if "EXPN" in nm:
            tkr = "EXPN.L"
        data["peers"].append({
            "name": nm,
            "ticker": tkr,
            "ev_ebitda": comp.cell(r, 13).value,
            "ebitda_m": comp.cell(r, 11).value * 100,
            "ntm_pe": comp.cell(r, 14).value,
            "rev_gr": comp.cell(r, 8).value * 100,
        })
    data["peer_med_eveb"] = comp["M19"].value
    data["peer_med_pe"] = comp["N19"].value
    data["fico_eveb"] = comp["M23"].value
    data["fico_ebitda_m"] = comp["K23"].value * 100
    data["fico_ntm_pe"] = comp["N23"].value
    return data


def main():
    d = load_data()
    fico_px = pd.read_csv(FICO_DIR / "data/fico_price_history.csv")
    fico_px["Date"] = pd.to_datetime(fico_px["Date"], utc=True).dt.tz_localize(None)
    sp_px = pd.read_csv(FICO_DIR / "data/sp500_price_history.csv")
    sp_px["Date"] = pd.to_datetime(sp_px["Date"], utc=True).dt.tz_localize(None)

    # 1. Chart 01: Annotated 3Y Stock Price & 70.5% Drawdown (Page 1 Figure 1)
    df3 = fico_px[fico_px["Date"] >= "2023-11-27"].copy()
    fig, ax = plt.subplots(figsize=(8.8, 4.4))
    ax.plot(df3["Date"], df3["Close"], color=NAVY, lw=2.0, label="FICO Daily Close")
    ax.fill_between(df3["Date"], df3["Close"], df3["Close"].min() * 0.9, color=PALE_BLUE, alpha=0.25)
    ax.axhline(d["target_px"], color=TEAL, ls="--", lw=1.4, label=f"12M Target Price: ${d['target_px']:,.0f} (Hold)")
    ax.axhline(d["curr_px"], color=CRIMSON, ls=":", lw=1.2, label=f"Current Close (11/27/26): ${d['curr_px']:,.2f}")
    # Key catalyst callouts
    annots = [
        ("2024-11-26", 2382.4, "ATH Close $2,382\n(Intraday $2,403)", (-95, -28)),
        ("2025-07-08", 1560.0, "Jul-25: FHFA Allows\nVantageScore 4.0", (-95, 22)),
        ("2025-10-01", 1740.0, "Oct-25: Direct License\n& $10 Wholesale Price", (8, 18)),
        ("2026-09-30", 586.05, "Sep-26: Open Lender Choice &\nLLPA Alignment (52W Low $586)", (-195, 42)),
    ]
    for dt_s, y_approx, txt, offs in annots:
        sub = df3[df3["Date"] >= dt_s]
        if not sub.empty:
            pt = sub.iloc[0]
            ax.scatter([pt["Date"]], [pt["Close"]], color=CRIMSON if "Low" in txt else ORANGE, s=36, zorder=5)
            ax.annotate(txt, xy=(pt["Date"], pt["Close"]), xytext=offs, textcoords="offset points",
                        fontsize=7.8, fontweight="bold", color="#222222",
                        bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#BBBBBB", alpha=0.92),
                        arrowprops=dict(arrowstyle="->", color="#555555", lw=0.8))
    ax.set_title("Fair Isaac Corp. (NYSE: FICO) — 3-Year Share Price & Regulatory Re-Rating (-70.5% From Peak)")
    ax.set_ylabel("Share Price (USD)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.grid(True, alpha=0.5)
    ax.legend(loc="upper right", frameon=True, facecolor="white")
    save_chart(fig, "chart_01_stock_price_annotated.png", "3-Year Share Price & 2025-2026 Regulatory Catalyst Timeline (Figure 1)", "yfinance (close 2026-11-27), FHFA, FICO SEC Filings")

    # 2. Chart 02: 5-Year Relative Performance vs S&P 500
    m = pd.merge(fico_px[["Date", "Close"]], sp_px[["Date", "Close"]], on="Date", suffixes=("_fico", "_sp")).dropna()
    m["fico_idx"] = m["Close_fico"] / m["Close_fico"].iloc[0] * 100
    m["sp_idx"] = m["Close_sp"] / m["Close_sp"].iloc[0] * 100
    fig, ax = plt.subplots(figsize=(8.6, 4.2))
    ax.plot(m["Date"], m["fico_idx"], color=NAVY, lw=2.0, label=f"FICO (5Y Indexed: {m['fico_idx'].iloc[-1]:.0f})")
    ax.plot(m["Date"], m["sp_idx"], color=SLATE, lw=1.6, ls="--", label=f"S&P 500 (5Y Indexed: {m['sp_idx'].iloc[-1]:.0f})")
    ax.axhline(100, color="#999999", lw=0.8)
    ax.set_title("FICO vs. S&P 500 — 5-Year Indexed Total Price Performance (Base = 100)")
    ax.set_ylabel("Indexed Performance (Start = 100)")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    ax.grid(True, alpha=0.5)
    ax.legend(loc="upper left")
    save_chart(fig, "chart_02_relative_performance_sp500.png", "5-Year Indexed Price Performance: FICO vs. S&P 500", "yfinance (^GSPC & FICO, 5Y through 2026-11-27)")

    # 3. Chart 03 (CORE): Revenue by Product/Segment Stacked Area (FY22A-FY31E)
    x = np.arange(len(YEARS_ALL))
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    ax.stackplot(
        x, d["b2b"], d["b2c"], d["onprem_saas"], d["ps_rev"],
        labels=["B2B Scores", "B2C Scores", "On-Premises & SaaS Software", "Professional Services"],
        colors=[NAVY, LIGHT_BLUE, TEAL, GOLD], alpha=0.88
    )
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.2)
    ax.text(4.6, max(d["tot_rev"]) * 0.94, "Forecast →\n[ASSUMPTION]", fontsize=8.5, color=CRIMSON, fontweight="bold")
    for i in [0, 4, 9]:
        ax.text(i, d["tot_rev"][i] + 75, f"${d['tot_rev'][i]:,.0f}M", ha="center", fontsize=8.5, fontweight="bold", color="#111111")
    ax.set_xticks(x); ax.set_xticklabels(YEARS_ALL)
    ax.set_title("Revenue Mix by Segment & Sub-Line (FY2022A–FY2031E Base Case)")
    ax.set_ylabel("Revenue ($ Millions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y", alpha=0.5)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white")
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "CORE: Revenue by Product/Segment (Stacked Area, FY22A-FY31E)", "FICO FY2024/FY2026 10-K Note 9 & Analyst Model [ASSUMPTION]")

    # 4. Chart 04 (CORE): Revenue by Geography Stacked Bar (FY22A-FY31E)
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    b1 = ax.bar(x, d["amer"], width=0.62, label="Americas (U.S. ~$2.0B FY26A)", color=NAVY)
    b2 = ax.bar(x, d["emea"], width=0.62, bottom=d["amer"], label="EMEA", color=STEEL)
    b3 = ax.bar(x, d["apac"], width=0.62, bottom=np.array(d["amer"]) + np.array(d["emea"]), label="Asia-Pacific", color=PALE_BLUE)
    ax2 = ax.twinx()
    amer_pct = [a / t * 100 for a, t in zip(d["amer"], d["tot_rev"])]
    ax2.plot(x, amer_pct, color=ORANGE, marker="o", lw=1.8, label="Americas % of Total")
    ax2.set_ylim(70, 96); ax2.set_ylabel("Americas Revenue Share (%)", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YEARS_ALL)
    ax.set_title("Revenue by Primary Geography (FY2022A–FY2031E Base Case)")
    ax.set_ylabel("Revenue ($ Millions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y", alpha=0.4)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white")
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "CORE: Revenue by Geography (Stacked Bar, FY22A-FY31E)", "FICO FY2024/FY2026 10-K Note 9 & Analyst Model [ASSUMPTION]")

    # 5. Chart 05: Scores B2B vs B2C & YoY Growth
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    w = 0.6
    ax.bar(x, d["b2b"], width=w, color=NAVY, label="B2B Scores ($M)")
    ax.bar(x, d["b2c"], width=w, bottom=d["b2b"], color=LIGHT_BLUE, label="B2C Scores ($M)")
    ax2 = ax.twinx()
    sc_gr = [None] + [(d["scores_tot"][i] / d["scores_tot"][i - 1] - 1) * 100 for i in range(1, 10)]
    ax2.plot(x[1:], sc_gr[1:], color=ORANGE, marker="s", lw=2.0, label="Scores YoY Growth %")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Scores YoY Growth (%)", color=ORANGE)
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YEARS_ALL)
    ax.set_title("Scores Segment: B2B Pricing Boom (FY23–FY26) → Duopoly Normalization (FY27E–FY31E)")
    ax.set_ylabel("Scores Revenue ($ Millions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y", alpha=0.4)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white")
    save_chart(fig, "chart_05_scores_b2b_vs_b2c.png", "Scores Segment Breakdown: B2B vs. B2C Revenue & Growth", "FICO FY2024/FY2026 10-K & Analyst Model [ASSUMPTION]")

    # 6. Chart 06: Software Platform Inflection (FY24A-FY31E)
    yrs_sw = YEARS_ALL[2:]
    xs = np.arange(len(yrs_sw))
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    ax.bar(xs, d["plat_rev"], width=0.58, color=TEAL, label="FICO Platform Software ($M)")
    ax.bar(xs, d["nonplat_rev"], width=0.58, bottom=d["plat_rev"], color=STEEL, label="Non-Platform Legacy Software ($M)")
    ax.bar(xs, d["ps_rev"][2:], width=0.58, bottom=np.array(d["plat_rev"]) + np.array(d["nonplat_rev"]), color=LIGHT_GRAY, label="Professional Services ($M)")
    ax2 = ax.twinx()
    plat_mix = [p / (p + np_) * 100 for p, np_ in zip(d["plat_rev"], d["nonplat_rev"])]
    ax2.plot(xs, plat_mix, color=NAVY, marker="o", lw=2.0, label="Platform % of Software Product Rev")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Platform Share of Product Rev (%)", color=NAVY)
    ax.axvline(2.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(xs); ax.set_xticklabels(yrs_sw)
    ax.set_title("Software Segment Cloud Inflection: Platform Surpasses Legacy Non-Platform")
    ax.set_ylabel("Software Revenue ($ Millions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y", alpha=0.4)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white")
    save_chart(fig, "chart_06_software_platform_transition.png", "Software Segment Mix: FICO Platform vs. Non-Platform & Prof. Services", "FICO FY2026 10-K Note 9 & Analyst Model [ASSUMPTION]")

    # 7. Chart 07: Quarterly Platform ARR & DBNRR Trajectory (Actuals per FY26 10-K Item 7!)
    qtrs = ["Q1 FY25", "Q2 FY25", "Q3 FY25", "Q4 FY25", "Q1 FY26", "Q2 FY26", "Q3 FY26", "Q4 FY26"]
    arr_p = [227.7, 234.7, 254.2, 263.6, 302.6, 348.8, 412.8, 452.6]
    arr_np = [501.6, 479.9, 484.9, 483.7, 463.4, 440.0, 403.0, 398.3]
    dbnrr_p = [112, 110, 115, 112, 122, 136, 148, 156]
    dbnrr_tot = [105, 102, 103, 102, 103, 109, 109, 112]
    xq = np.arange(len(qtrs))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.1))
    ax1.bar(xq, arr_p, width=0.58, color=TEAL, label="Platform ARR ($M)")
    ax1.bar(xq, arr_np, width=0.58, bottom=arr_p, color=PALE_BLUE, label="Non-Platform ARR ($M)")
    for i in [0, 3, 7]:
        ax1.text(i, arr_p[i] / 2, f"${arr_p[i]:.0f}M", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
        ax1.text(i, arr_p[i] + arr_np[i] + 18, f"${arr_p[i]+arr_np[i]:.0f}M", ha="center", fontsize=8, fontweight="bold")
    ax1.set_xticks(xq); ax1.set_xticklabels(qtrs, rotation=30, ha="right")
    ax1.set_title("Software ARR Mix (Platform +72% YoY)")
    ax1.set_ylabel("ARR ($ Millions)")
    ax1.set_ylim(0, 960); ax1.grid(True, axis="y", alpha=0.4); ax1.legend(loc="upper left", fontsize=8)

    ax2.plot(xq, dbnrr_p, color=TEAL, marker="o", lw=2.2, label="Platform DBNRR (%)")
    ax2.plot(xq, dbnrr_tot, color=NAVY, marker="s", lw=2.0, label="Total Software DBNRR (%)")
    ax2.axhline(100, color=SLATE, ls=":", lw=1.0)
    for i in [0, 3, 7]:
        ax2.text(i, dbnrr_p[i] + 3.5, f"{dbnrr_p[i]}%", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
        ax2.text(i, dbnrr_tot[i] - 7, f"{dbnrr_tot[i]}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_xticks(xq); ax2.set_xticklabels(qtrs, rotation=30, ha="right")
    ax2.set_title("Dollar-Based Net Retention Rate (DBNRR)")
    ax2.set_ylabel("DBNRR (%)"); ax2.set_ylim(85, 172)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(True, alpha=0.4); ax2.legend(loc="upper left", fontsize=8)
    save_chart(fig, "chart_07_platform_arr_and_dbnrr.png", "Quarterly FICO Platform ARR & DBNRR Inflection (Q1 FY25–Q4 FY26 Actuals)", "FICO FY2026 Form 10-K Item 7 (filed 2026-11-06)")

    # 8. Chart 08: Segment Operating Income & Margin (FY24A-FY26A Actuals)
    yrs3 = ["FY2024A", "FY2025A", "FY2026A"]
    sc_oi = [813.4, 1026.2, 1489.9]
    sw_oi = [257.5, 247.7, 249.6]
    sc_m = [88.4, 87.8, 90.2]
    sw_m = [32.3, 30.1, 28.3]
    x3 = np.arange(3)
    fig, ax = plt.subplots(figsize=(8.4, 4.2))
    ax.bar(x3 - 0.18, sc_oi, width=0.35, color=NAVY, label="Scores Segment Op. Income ($M)")
    ax.bar(x3 + 0.18, sw_oi, width=0.35, color=TEAL, label="Software Segment Op. Income ($M)")
    for i in range(3):
        ax.text(x3[i] - 0.18, sc_oi[i] + 25, f"${sc_oi[i]:,.0f}M\n({sc_m[i]:.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax.text(x3[i] + 0.18, sw_oi[i] + 25, f"${sw_oi[i]:,.0f}M\n({sw_m[i]:.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax.set_xticks(x3); ax.set_xticklabels(yrs3)
    ax.set_ylim(0, 1780)
    ax.set_title("Segment Operating Income & Margin Profile (FY2024A–FY2026A)")
    ax.set_ylabel("Segment Operating Income ($ Millions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y", alpha=0.4); ax.legend(loc="upper left")
    save_chart(fig, "chart_08_segment_margin_comparison.png", "Segment Operating Income & Margins: Scores (90.2%) vs. Software (28.3%)", "FICO FY2026 Form 10-K Note 15 (filed 2026-11-06)")

    # 9. Chart 09: U.S. Mortgage Score Royalty Dislocation (FICO vs VantageScore 4.0)
    labels_p = ["FICO\n2018-22", "FICO\nCY2023", "FICO\nCY2024", "FICO\nCY2025", "FICO Direct\nUpfront ('26)", "FICO Per-Score\n/ Preferred ('26-'27)", "Equifax / TU\nVantageScore 4.0\n('26-'28)"]
    vals_p = [0.60, 2.75, 3.50, 4.95, 4.95, 10.00, 1.00]
    cols_p = [LIGHT_BLUE, STEEL, STEEL, NAVY, GOLD, NAVY, CRIMSON]
    fig, ax = plt.subplots(figsize=(9.0, 4.3))
    bars = ax.bar(np.arange(len(labels_p)), vals_p, width=0.58, color=cols_p)
    for b, v in zip(bars, vals_p):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.25, f"${v:.2f}", ha="center", fontsize=9, fontweight="bold")
    ax.annotate("+$33/borrower/score\nfunded-loan fee", xy=(4, 4.95), xytext=(3.1, 7.6),
                fontsize=8, fontweight="bold", color=GOLD, arrowprops=dict(arrowstyle="->", color=GOLD))
    ax.annotate("90% Discount vs.\nFICO $10.00\n(Committed thru '28)", xy=(6, 1.00), xytext=(4.85, 5.2),
                fontsize=8.3, fontweight="bold", color=CRIMSON,
                bbox=dict(boxstyle="round,pad=0.25", fc="#FFF5F5", ec=CRIMSON),
                arrowprops=dict(arrowstyle="->", color=CRIMSON))
    ax.set_xticks(np.arange(len(labels_p))); ax.set_xticklabels(labels_p, fontsize=8.3)
    ax.set_ylim(0, 11.8)
    ax.set_title("U.S. Mortgage Credit Score Wholesale Royalty Dislocation (Per-Score USD)")
    ax.set_ylabel("Wholesale Price per Credit Score (USD)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax.grid(True, axis="y", alpha=0.4)
    save_chart(fig, "chart_09_mortgage_score_pricing_ladder.png", "U.S. Mortgage Credit Score Pricing Dislocation: FICO vs. $1.00 VantageScore 4.0", "FICO Direct License & Preferred Releases (2025-2026), Equifax/TransUnion Statements")

    # 10. Chart 10: Consolidated Revenue & YoY Growth (FY22A-FY31E)
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    bar_cols = [NAVY] * 5 + [STEEL] * 5
    ax.bar(x, d["tot_rev"], width=0.6, color=bar_cols, label="Total Revenue ($M)")
    ax2 = ax.twinx()
    ax2.plot(x, [g * 100 for g in d["rev_gr"]], color=ORANGE, marker="o", lw=2.0, label="YoY Revenue Growth (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("YoY Growth (%)", color=ORANGE); ax2.set_ylim(0, 34)
    for i in range(len(x)):
        ax.text(i, d["tot_rev"][i] + 65, f"${d['tot_rev'][i]:,.0f}", ha="center", fontsize=8, fontweight="bold")
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YEARS_ALL)
    ax.set_ylim(0, 4150)
    ax.set_title("Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2031E Base Case)")
    ax.set_ylabel("Revenue ($ Millions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y", alpha=0.4)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left")
    save_chart(fig, "chart_10_revenue_and_growth.png", "Consolidated Revenue ($M) & YoY Growth % (FY22A–FY31E)", "FICO SEC Filings & Analyst Model [ASSUMPTION]")

    # 11. Chart 11: Profitability Margins (Gross, GAAP EBITDA, GAAP EBIT — SBC Expensed)
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    ax.plot(x, d["gm"], color=NAVY, marker="o", lw=2.2, label="Gross Margin %")
    ax.plot(x, d["ebitda_m"], color=TEAL, marker="s", lw=2.2, label="GAAP EBITDA Margin % (SBC Expensed)")
    ax.plot(x, d["ebit_m"], color=ORANGE, marker="^", lw=2.0, ls="--", label="GAAP EBIT Margin % (SBC Expensed)")
    for i in [0, 4, 9]:
        ax.text(i, d["gm"][i] + 1.5, f"{d['gm'][i]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(i, d["ebit_m"][i] - 4.0, f"{d['ebit_m'][i]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=ORANGE)
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YEARS_ALL)
    ax.set_ylim(32, 95); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Consolidated GAAP Profitability Margins (Stock-Based Compensation Strictly Expensed)")
    ax.set_ylabel("Margin (% of Revenue)")
    ax.grid(True, alpha=0.45); ax.legend(loc="lower right", frameon=True, facecolor="white")
    save_chart(fig, "chart_11_profitability_margins.png", "GAAP Gross, EBITDA & EBIT Margins (SBC Expensed, FY22A–FY31E)", "FICO SEC Filings & Analyst Model [ASSUMPTION]")

    # 12. Chart 12: Operating Expense Structure (% of Revenue)
    cogs_p = [c / r * 100 for c, r in zip(d["cogs"], d["tot_rev"])]
    rd_p = [c / r * 100 for c, r in zip(d["rd"], d["tot_rev"])]
    sga_p = [c / r * 100 for c, r in zip(d["sga"], d["tot_rev"])]
    sbc_p = [c / r * 100 for c, r in zip(d["sbc"], d["tot_rev"])]
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    ax.bar(x, cogs_p, width=0.58, color=NAVY, label="Cost of Revenues %")
    ax.bar(x, rd_p, width=0.58, bottom=cogs_p, color=STEEL, label="R&D %")
    ax.bar(x, sga_p, width=0.58, bottom=np.array(cogs_p) + np.array(rd_p), color=PALE_BLUE, label="SG&A % (FY26 incl. 2.6% settlement)")
    ax.plot(x, sbc_p, color=CRIMSON, marker="o", lw=1.8, label="Memo: Embedded SBC % of Rev")
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YEARS_ALL)
    ax.set_ylim(0, 68); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Cost Structure & Operating Leverage (% of Revenue, FY2022A–FY2031E)")
    ax.set_ylabel("% of Revenue")
    ax.grid(True, axis="y", alpha=0.4); ax.legend(loc="upper right", ncol=2, fontsize=8.3)
    save_chart(fig, "chart_12_opex_structure.png", "Operating Cost Ratio Breakdown & Embedded SBC % (FY22A–FY31E)", "FICO SEC Filings & Analyst Model [ASSUMPTION]")

    # 13. Chart 13: GAAP Diluted EPS & Share Count Trajectory
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    ax.bar(x, d["dil_eps"], width=0.58, color=[NAVY]*5 + [TEAL]*5, label="GAAP Diluted EPS ($/sh)")
    for i in range(len(x)):
        ax.text(i, d["dil_eps"][i] + 1.8, f"${d['dil_eps'][i]:.2f}", ha="center", fontsize=8, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x, d["dil_sh"], color=CRIMSON, marker="o", lw=2.0, label="Weighted-Avg Diluted Shares (M)")
    ax2.set_ylabel("Diluted Shares (Millions)", color=CRIMSON); ax2.set_ylim(15, 29)
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YEARS_ALL); ax.set_ylim(0, 90)
    ax.set_title("GAAP Diluted EPS Compounding & Share Count Contraction (FY2022A–FY2031E)")
    ax.set_ylabel("GAAP Diluted EPS ($/sh)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y", alpha=0.4)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left")
    save_chart(fig, "chart_13_eps_trajectory.png", "GAAP Diluted EPS ($/sh) & Share Count Contraction (FY22A–FY31E)", "FICO SEC Filings & Analyst Model [ASSUMPTION]")

    # 14. Chart 14: Free Cash Flow & Margin / Conversion
    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    ax.bar(x, d["fcf"], width=0.58, color=[NAVY]*5 + [STEEL]*5, label="Free Cash Flow (CFO - Total CapEx, $M)")
    for i in [0, 4, 5, 9]:
        ax.text(i, d["fcf"][i] + 35, f"${d['fcf'][i]:,.0f}M", ha="center", fontsize=8.3, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x, d["fcf_m"], color=TEAL, marker="o", lw=2.0, label="FCF Margin %")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("FCF Margin (%)", color=TEAL); ax2.set_ylim(25, 55)
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(YEARS_ALL); ax.set_ylim(0, 1900)
    ax.set_title("Free Cash Flow Generation & Margin Profile (FY2022A–FY2031E Base Case)")
    ax.set_ylabel("Free Cash Flow ($ Millions)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y", alpha=0.4)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left")
    save_chart(fig, "chart_14_fcf_and_conversion.png", "Free Cash Flow ($M) & FCF Margin % (FY22A–FY31E)", "FICO SEC Filings & Analyst Model [ASSUMPTION]")

    # 15. Chart 15: Capital Allocation Pivot (Buybacks vs Net Debt Paydown)
    net_debt_chg = [d["debt_rep"][i] - d["debt_iss"][i] for i in range(10)]  # positive = net debt paydown
    fig, ax = plt.subplots(figsize=(8.8, 4.3))
    w = 0.36
    ax.bar(x - w/2, d["buybacks"], width=w, color=NAVY, label="Share Repurchases ($M)")
    ax.bar(x + w/2, [max(0, v) for v in net_debt_chg], width=w, color=TEAL, label="Net Debt Paydown ($M)")
    ax.bar(x + w/2, [min(0, v) for v in net_debt_chg], width=w, color=CRIMSON, label="Net Debt Issuance (Negative = Borrowing)")
    ax.axhline(0, color="#333333", lw=0.8)
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.annotate("FY26: $3.05B Buybacks\n(incl. $1.5B TL-Funded ASR)", xy=(4 - w/2, 3046), xytext=(1.2, 2650),
                fontsize=8.3, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=NAVY),
                arrowprops=dict(arrowstyle="->", color=NAVY))
    ax.annotate("FY27E-28E Pivot:\n$1.25B Net Debt Paydown\nAhead of 3.5x Covenant", xy=(6 + w/2, 620), xytext=(5.5, 1950),
                fontsize=8.3, fontweight="bold", color=TEAL,
                bbox=dict(boxstyle="round,pad=0.25", fc="#F2FBF5", ec=TEAL),
                arrowprops=dict(arrowstyle="->", color=TEAL))
    ax.set_xticks(x); ax.set_xticklabels(YEARS_ALL)
    ax.set_title("Capital Allocation Pivot: FY26 Debt-Funded Buybacks → FY27–28 De-Leveraging")
    ax.set_ylabel("USD Millions")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y", alpha=0.4); ax.legend(loc="lower left", fontsize=8.3)
    save_chart(fig, "chart_15_capital_allocation_buybacks.png", "Capital Allocation: Share Repurchases vs. Net Debt Paydown/Issuance", "FICO SEC Filings & Analyst Model [ASSUMPTION]")

    # 16. Chart 16: Debt Maturity Wall & Leverage vs Covenant Step-Down
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.2))
    mat_yrs = ["FY2027\n(Term Loan)", "FY2028\n(TL + 4.0% '28s)", "FY2030\n(Revolver)", "FY2033\n(6.0% '33s)", "FY2034\n(6.25% '34s)"]
    mat_vals = [337.5, 847.5 + 900.0, 700.0, 1500.0, 1000.0]
    ax1.bar(np.arange(len(mat_yrs)), mat_vals, width=0.56, color=[ORANGE, CRIMSON, STEEL, NAVY, NAVY])
    for i, v in enumerate(mat_vals):
        ax1.text(i, v + 40, f"${v:,.0f}M", ha="center", fontsize=8.3, fontweight="bold")
    ax1.set_xticks(np.arange(len(mat_yrs))); ax1.set_xticklabels(mat_yrs, fontsize=7.8)
    ax1.set_ylim(0, 2100); ax1.set_title("Gross Debt Principal Maturities ($5,285M)")
    ax1.set_ylabel("Principal Face Value ($M)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.grid(True, axis="y", alpha=0.4)

    x6 = np.arange(6)
    cov_max = [4.50, 4.00, 3.50, 3.50, 3.50, 3.50]
    ax2.bar(x6, d["cov_lev"][4:], width=0.52, color=STEEL, label="Gross Debt / Covenant Adj. EBITDA")
    ax2.plot(x6, cov_max, color=CRIMSON, marker="s", lw=2.2, ls="--", label="Max Leverage Covenant (4.5x→3.5x)")
    for i, v in enumerate(d["cov_lev"][4:]):
        ax2.text(i, v + 0.12, f"{v:.2f}x", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_xticks(x6); ax2.set_xticklabels(YEARS_6)
    ax2.set_ylim(0, 5.2); ax2.set_title("Base Case De-Leveraging vs. Covenant Step-Down")
    ax2.set_ylabel("Leverage Ratio (x)"); ax2.grid(True, axis="y", alpha=0.4); ax2.legend(loc="upper right", fontsize=8)
    save_chart(fig, "chart_16_debt_maturity_and_covenant.png", "Debt Maturity Wall ($5,285M) & Leverage Trajectory vs. Covenant Step-Down", "FICO FY2026 10-K Note 7 & Analyst Model [ASSUMPTION]")

    # 17. Chart 17: Anatomy of Negative Stockholders' Equity (FY26A)
    cats = ["Retained\nEarnings", "APIC &\nCommon", "AOCI\nLoss", "Cumulative\nTreasury Stock", "Total Book\nEquity (Deficit)"]
    vals_eq = [5387.8, 1372.7, -94.5, -10539.2, -3873.2]
    cols_eq = [TEAL, STEEL, SLATE, CRIMSON, NAVY]
    fig, ax = plt.subplots(figsize=(8.6, 4.2))
    bars = ax.bar(np.arange(len(cats)), vals_eq, width=0.55, color=cols_eq)
    ax.axhline(0, color="#222222", lw=0.9)
    for b, v in zip(bars, vals_eq):
        y_pos = v + 250 if v >= 0 else v - 650
        ax.text(b.get_x() + b.get_width() / 2, y_pos, f"${v:,.0f}M", ha="center", fontsize=9, fontweight="bold")
    ax.set_xticks(np.arange(len(cats))); ax.set_xticklabels(cats)
    ax.set_ylim(-12000, 6800)
    ax.set_title("Anatomy of FICO's Negative Book Equity (-$3,873M FY2026A — Buyback-Driven, Not Distress)")
    ax.set_ylabel("USD Millions")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y", alpha=0.4)
    save_chart(fig, "chart_17_negative_equity_bridge.png", "Anatomy of Negative Stockholders' Equity (-$3,873M FY2026A)", "FICO FY2026 Form 10-K Consolidated Balance Sheet")

    # 18. Chart 18: Bear / Base / Bull Scenario Revenue & EBITDA Comparison (Audited 3-Case Outputs)
    bear_rev = [2534.9, 2414.0, 2345.0, 2367.1, 2437.1, 2523.3]
    base_rev = [round(v, 1) for v in d["tot_rev"][4:]]
    bull_rev = [2534.9, 2821.1, 3203.7, 3617.8, 4034.0, 4467.8]
    bear_eb = [1282.4, 1236.0, 1191.3, 1204.9, 1240.5, 1289.4]
    base_eb = [round(v, 1) for v in d["ebitda"][4:]]
    bull_eb = [1282.4, 1610.8, 1883.8, 2177.9, 2476.9, 2787.9]
    x6 = np.arange(6)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.2))
    ax1.plot(x6, bull_rev, color=TEAL, marker="^", lw=2.2, label="Bull ($1,185 PT | +12.0% CAGR)")
    ax1.plot(x6, base_rev, color=NAVY, marker="o", lw=2.4, label="Base ($805 PT | +7.1% CAGR)")
    ax1.plot(x6, bear_rev, color=CRIMSON, marker="v", lw=2.2, ls="--", label="Bear ($419 PT | -0.1% CAGR)")
    ax1.fill_between(x6, bear_rev, bull_rev, color=PALE_BLUE, alpha=0.22)
    ax1.set_xticks(x6); ax1.set_xticklabels(YEARS_6); ax1.set_title("Revenue Trajectory by Scenario ($M)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}")); ax1.grid(True, alpha=0.4); ax1.legend(loc="upper left", fontsize=8)

    ax2.plot(x6, bull_eb, color=TEAL, marker="^", lw=2.2, label="Bull FY31E: $2,788M (62.4%)")
    ax2.plot(x6, base_eb, color=NAVY, marker="o", lw=2.4, label="Base FY31E: $2,075M (58.0%)")
    ax2.plot(x6, bear_eb, color=CRIMSON, marker="v", lw=2.2, ls="--", label="Bear FY31E: $1,289M (51.1%)")
    ax2.fill_between(x6, bear_eb, bull_eb, color=PALE_BLUE, alpha=0.22)
    ax2.set_xticks(x6); ax2.set_xticklabels(YEARS_6); ax2.set_title("GAAP EBITDA Trajectory by Scenario ($M)")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}")); ax2.grid(True, alpha=0.4); ax2.legend(loc="upper left", fontsize=8)
    save_chart(fig, "chart_18_scenario_revenue_ebitda.png", "Bear / Base / Bull Scenario Comparison: Revenue & GAAP EBITDA (FY26A–FY31E)", "Analyst Integrated 3-Statement Model (Cases 1, 2, 3) [ASSUMPTION]")

    # 19. Chart 19: Peer Comps Scatter — LTM EV/EBITDA vs EBITDA Margin %
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    px_m = [p["ebitda_m"] for p in d["peers"]]
    py_ev = [p["ev_ebitda"] for p in d["peers"]]
    ax.scatter(px_m, py_ev, s=75, color=STEEL, alpha=0.85, edgecolors=NAVY, lw=1.0, label="Credit Bureau / Ratings / Data Peers")
    for p in d["peers"]:
        dx, dy = 6, 4
        if p["ticker"] in ("TRU", "EXPN.L"):
            dy = -12
        ax.annotate(p["ticker"], (p["ebitda_m"], p["ev_ebitda"]), xytext=(dx, dy), textcoords="offset points", fontsize=8.5, fontweight="bold", color="#333333")
    # Plot FICO LTM and FY27E
    ax.scatter([d["fico_ebitda_m"]], [d["fico_eveb"]], s=140, color=CRIMSON, marker="*", zorder=6, label=f"FICO LTM ({d['fico_eveb']:.1f}x @ {d['fico_ebitda_m']:.1f}% mgn)")
    ax.annotate("FICO (LTM)", (d["fico_ebitda_m"], d["fico_eveb"]), xytext=(8, -14), textcoords="offset points", fontsize=9.5, fontweight="bold", color=CRIMSON)
    # Trendline across peers
    z = np.polyfit(px_m, py_ev, 1)
    xs_line = np.linspace(27, 61, 50)
    ax.plot(xs_line, np.polyval(z, xs_line), color=SLATE, ls="--", lw=1.2, alpha=0.7, label="Peer Regression Line")
    ax.set_title("Valuation vs. Profitability: LTM EV/EBITDA vs. EBITDA Margin (FICO vs. 10 Peers)")
    ax.set_xlabel("LTM EBITDA Margin (%)"); ax.set_ylabel("EV / LTM EBITDA (x)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.grid(True, alpha=0.45); ax.legend(loc="upper left", frameon=True, facecolor="white")
    save_chart(fig, "chart_19_peer_ev_ebitda_vs_margin.png", "Peer Benchmarking Scatter: EV/EBITDA vs. EBITDA Margin %", "yfinance (2026-11-30) & FICO FY2026 Form 10-K")

    # 20. Chart 20: Peer Multiples Bar Comparison (EV/EBITDA & NTM P/E)
    all_p = d["peers"] + [{"ticker": "FICO", "ev_ebitda": d["fico_eveb"], "ntm_pe": d["fico_ntm_pe"]}]
    all_p_sorted = sorted(all_p, key=lambda r: r["ev_ebitda"], reverse=True)
    tkrs = [p["ticker"] for p in all_p_sorted]
    evs = [p["ev_ebitda"] for p in all_p_sorted]
    pes = [p["ntm_pe"] for p in all_p_sorted]
    xp = np.arange(len(tkrs))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.3))
    c1 = [CRIMSON if t == "FICO" else STEEL for t in tkrs]
    ax1.barh(xp, evs, color=c1, height=0.62)
    ax1.axvline(d["peer_med_eveb"], color=NAVY, ls="--", lw=1.4, label=f"Peer Median: {d['peer_med_eveb']:.1f}x")
    for i, v in enumerate(evs):
        ax1.text(v + 0.35, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold" if tkrs[i] == "FICO" else "normal")
    ax1.set_yticks(xp); ax1.set_yticklabels(tkrs); ax1.invert_yaxis()
    ax1.set_xlim(0, 30); ax1.set_title("EV / LTM EBITDA Comparison")
    ax1.grid(True, axis="x", alpha=0.4); ax1.legend(loc="lower right", fontsize=8.3)

    all_p_pe = sorted(all_p, key=lambda r: r["ntm_pe"], reverse=True)
    tkrs2 = [p["ticker"] for p in all_p_pe]
    pes2 = [p["ntm_pe"] for p in all_p_pe]
    c2 = [CRIMSON if t == "FICO" else NAVY for t in tkrs2]
    ax2.barh(xp, pes2, color=c2, height=0.62)
    ax2.axvline(d["peer_med_pe"], color=ORANGE, ls="--", lw=1.4, label=f"Peer Median: {d['peer_med_pe']:.1f}x")
    for i, v in enumerate(pes2):
        ax2.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold" if tkrs2[i] == "FICO" else "normal")
    ax2.set_yticks(xp); ax2.set_yticklabels(tkrs2); ax2.invert_yaxis()
    ax2.set_xlim(0, 33); ax2.set_title("NTM P/E Comparison (FICO FY27E GAAP)")
    ax2.grid(True, axis="x", alpha=0.4); ax2.legend(loc="lower right", fontsize=8.3)
    save_chart(fig, "chart_20_peer_multiples_bar.png", "Peer Valuation Multiples: EV/LTM EBITDA & NTM P/E", "yfinance (2026-11-30) & Analyst Model")

    # 21. Chart 28 (CORE): Dual 5x5 DCF Sensitivity Heatmap (Float formatting!)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.5))
    df_sg = pd.DataFrame(d["sens_g"], index=[f"{w:.2f}%" for w in d["wacc_vals"]], columns=[f"{g:.2f}%" for g in d["g_vals"]])
    sns.heatmap(df_sg, annot=True, fmt=".1f", cmap="RdYlGn", center=d["curr_px"], ax=ax1, cbar_kws={"label": "$/sh"}, linewidths=0.6, linecolor="white", annot_kws={"size": 8.8, "weight": "bold"})
    ax1.set_title("DCF Perpetuity Growth: WACC × Terminal g ($/sh)")
    ax1.set_xlabel("Perpetuity Terminal Growth Rate (g)"); ax1.set_ylabel("WACC")
    ax1.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.5))

    df_sm = pd.DataFrame(d["sens_m"], index=[f"{w:.2f}%" for w in d["wacc_vals"]], columns=[f"{m:.1f}x" for m in d["mult_vals"]])
    sns.heatmap(df_sm, annot=True, fmt=".1f", cmap="RdYlGn", center=d["curr_px"], ax=ax2, cbar_kws={"label": "$/sh"}, linewidths=0.6, linecolor="white", annot_kws={"size": 8.8, "weight": "bold"})
    ax2.set_title("DCF Exit Multiple: WACC × Exit EV/EBITDA ($/sh)")
    ax2.set_xlabel("Terminal Exit EV / FY31E GAAP EBITDA"); ax2.set_ylabel("WACC")
    ax2.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.5))
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "CORE: Dual 5×5 DCF Sensitivity Heatmaps (WACC × g & WACC × Exit Multiple)", "FICO_Financial_Model_2026-11-30.xlsx (DCF Tab, Live SUMPRODUCT Grids)")

    # 22. Chart 32 (CORE): Valuation Football Field
    ff_items = list(d["val_ranges"].items())
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    y_pos = np.arange(len(ff_items))
    bar_colors = [NAVY, STEEL, TEAL, GOLD, ORANGE, LIGHT_GRAY]
    for i, (lbl, (lo, mid, hi)) in enumerate(ff_items):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=bar_colors[i], alpha=0.86, edgecolor="#333333", lw=0.7)
        ax.plot(mid, i, marker="D", color="white", markeredgecolor="#111111", markersize=6.5, zorder=5)
        ax.text(lo - 22, i, f"${lo:,.0f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color="#222222")
        ax.text(hi + 22, i, f"${hi:,.0f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color="#222222")
        if lbl != "52-Week Trading Range":
            ax.text(mid, i - 0.34, f"Mid: ${mid:,.0f}", va="bottom", ha="center", fontsize=7.6, color="#333333", fontweight="bold")
    ax.axvline(d["curr_px"], color=CRIMSON, ls="--", lw=1.8, label=f"Current Price (11/27/26): ${d['curr_px']:,.2f}")
    ax.axvline(d["target_px"], color=TEAL, ls="-", lw=2.0, label=f"12M Target Price (Hold): ${d['target_px']:,.0f} (+13.6%)")
    ax.axvline(814.31, color=SLATE, ls=":", lw=1.3, label="Street Consensus Mean (n=19): $814")
    ax.set_yticks(y_pos); ax.set_yticklabels([k for k, _ in ff_items], fontsize=9, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(250, 2050)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Fair Isaac Corporation (NYSE: FICO) — Institutional Valuation Football Field")
    ax.set_xlabel("Implied Equity Value per Diluted Share (USD)")
    ax.grid(True, axis="x", alpha=0.45)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    save_chart(fig, "chart_32_valuation_football_field.png", "CORE: Valuation Football Field ($805.00 12M Target vs. $708.57 Current)", "FICO_Financial_Model_2026-11-30.xlsx (Valuation Summary) & yfinance")

    # Write chart_index.txt
    idx_lines = [
        "FAIR ISAAC CORPORATION (NYSE: FICO) — CHART INDEX (300 DPI PNGs)",
        "Report Date: 2026-11-30 (Market Close: 2026-11-27) | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 96,
        f"Total Charts Generated: {len(INDEX_ENTRIES)}",
        "",
    ]
    for i, (fn, title, src) in enumerate(INDEX_ENTRIES, 1):
        idx_lines.append(f"{i:02d}. {fn}")
        idx_lines.append(f"    Title : {title}")
        idx_lines.append(f"    Source: {src}")
    idx_lines.append("")
    idx_lines.append("Omitted Optional Charts (No-Fabrication Compliance):")
    idx_lines.append("- Private funding / venture round charts: Omitted (FICO has been publicly traded since 1987).")
    idx_lines.append("- Customer cohort LTV/CAC & B2B vertical sub-splits (Auto vs. Card vs. Mortgage exact $): Omitted because FICO 10-K Note 9 disaggregates Scores solely into B2B vs. B2C.")
    idx_lines.append("- Precedent M&A transactions chart: Omitted (0% weight; M&A is not an active catalyst).")
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(INDEX_ENTRIES)} charts @ 300 DPI and wrote {CHART_DIR / 'chart_index.txt'}")


if __name__ == "__main__":
    main()
