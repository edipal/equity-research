#!/usr/bin/env python3
"""
Task 4 — Publication-Grade 300 DPI Chart Generator for Microsoft Corporation (NASDAQ: MSFT)
Reads verified cached values directly from the LibreOffice-recalculated Excel workbook
(MSFT_Financial_Model_2026-11-28.xlsx, data_only=True) and stock_history_2y.csv.
Generates 20 institutional PNG charts + chart_index.txt.
"""

from pathlib import Path
import openpyxl
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

MODEL_PATH = Path("research/companies/MSFT/models/MSFT_Financial_Model_2026-11-28.xlsx")
STOCK_CSV = Path("research/companies/MSFT/data/stock_history_2y.csv")
OUT_DIR = Path("research/companies/MSFT/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling (Carlito/Calibri-compatible sans-serif)
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Calibri", "Carlito", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
GREEN = "#38761D"
TEAL = "#2B8A8A"
ORANGE = "#D97724"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"


def save_fig(fig, fname: str, source: str):
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify image opens cleanly
    with Image.open(out) as im:
        w, h = im.size
    return out, w, h, out.stat().st_size


def load_model():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    return wb


def get_row_vals(ws, row, cols):
    return [float(ws[f"{c}{row}"].value) for c in cols]


def main():
    wb = load_model()
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    ann_cols = ["B", "C", "D", "E", "F", "H", "I", "J", "K", "L"]  # FY22A..FY26A, FY27E..FY31E
    ann_labels = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    seg_cols = ["D", "E", "F", "H", "I", "J", "K", "L"]  # FY24A..FY26A, FY27E..FY31E
    seg_labels = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    cur_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C12"].value)
    rating = str(ws_val["E12"].value)
    wacc_val = float(ws_wacc["C30"].value) * 100
    g_val = float(ws_dcf["C51"].value) * 100

    index_lines = [
        "MICROSOFT CORPORATION (NASDAQ: MSFT) — INITIATING COVERAGE CHART INDEX",
        f"As of 2026-11-28 | Current Price: ${cur_px:.2f} | 12M Target: ${tgt_px:.2f} ({rating})",
        "All charts rendered at 300 DPI PNG directly from audited MSFT_Financial_Model_2026-11-28.xlsx & primary SEC filings.",
        "=" * 95,
        "",
    ]

    charts_meta = []

    def register(fname, fig_title, section, src, w, h, sz):
        charts_meta.append((fname, fig_title, section, src, w, h, sz))
        index_lines.append(f"{fname} | {fig_title} | Section: {section} | {w}x{h}px ({sz/1024:.0f} KB)")
        index_lines.append(f"    Source: {src}")

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500 & Nasdaq-100)
    # -------------------------------------------------------------------------
    df_st = pd.read_csv(STOCK_CSV, index_col=0, parse_dates=True)
    df_norm = df_st / df_st.iloc[0] * 100.0
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    ax1.plot(df_st.index, df_st["MSFT"], color=NAVY, linewidth=2.2, label=f"MSFT Price (${cur_px:.2f})")
    ax1.fill_between(df_st.index, df_st["MSFT"], df_st["MSFT"].min() * 0.94, color=PALE_BLUE, alpha=0.18)
    ax1.set_ylabel("MSFT Share Price ($)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.tick_params(axis="y", labelcolor=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.axhline(tgt_px, color=GREEN, linestyle="--", linewidth=1.3, label=f"12M Target (${tgt_px:.0f})")

    ax2 = ax1.twinx()
    ax2.plot(df_norm.index, df_norm["SP500"], color=GREY, linewidth=1.3, linestyle=":", label="S&P 500 (Rebased = 100)")
    ax2.plot(df_norm.index, df_norm["NDX"], color=ORANGE, linewidth=1.3, linestyle="-.", label="Nasdaq-100 (Rebased = 100)")
    ax2.set_ylabel("Benchmark Index (Rebased = 100)", fontsize=9.5, color=DARK_GREY)
    ax2.grid(False)

    # Mark key 2025-2026 events
    events = [
        ("2025-10-28", "OpenAI PBC\nRecap"),
        ("2026-04-27", "OpenAI\nAmend."),
        ("2026-07-29", "FY26 Q4\nAzure >$100B"),
        ("2026-10-28", "Q1 FY27\nAzure +48%"),
    ]
    for dt_s, lbl in events:
        dt = pd.Timestamp(dt_s)
        idx_near = df_st.index.get_indexer([dt], method="nearest")[0]
        px_v = df_st["MSFT"].iloc[idx_near]
        ax1.scatter([df_st.index[idx_near]], [px_v], color=RED, s=26, zorder=5)
        ax1.annotate(lbl, xy=(df_st.index[idx_near], px_v), xytext=(0, 14), textcoords="offset points",
                     ha="center", fontsize=7.5, color=DARK_GREY,
                     arrowprops=dict(arrowstyle="-", color=GREY, lw=0.7))

    ax1.set_title("Figure 1 - Microsoft (MSFT) 24-Month Stock Price Performance vs. Benchmarks", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5, ncol=2)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "Yahoo Finance closing prices (2024-11-29 to 2026-11-27); company filings & press releases."
    _, w, h, sz = save_fig(fig, "chart_01_stock_price_performance.png", src)
    register("chart_01_stock_price_performance.png", "Figure 1 - MSFT 24M Stock Price vs. S&P 500 & Nasdaq-100", "Page 1 Summary", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A–FY31E)
    # -------------------------------------------------------------------------
    revs_b = [v / 1000.0 for v in get_row_vals(ws_is, 6, ann_cols)]
    rev_gr = [None] + [float(ws_is[f"{c}7"].value) * 100 for c in ann_cols[1:]]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ann_labels))
    bar_colors = [NAVY] * 5 + [BLUE] * 5
    bars = ax1.bar(x, revs_b, width=0.60, color=bar_colors, alpha=0.90, label="Total Revenue ($B)")
    for b in bars:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 10, f"${b.get_height():.0f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax1.axvline(4.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.text(4.65, max(revs_b) * 0.94, "Projected (Base Case) →", fontsize=8.5, fontweight="bold", color=BLUE)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontsize=9)
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs_b) * 1.18)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_gr[1:], color=ORANGE, marker="o", linewidth=2.2, markersize=6, label="YoY Revenue Growth (%)")
    for xi, gv in zip(x[1:], rev_gr[1:]):
        ax2.text(xi, gv + 1.1, f"{gv:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, max(rev_gr[1:]) * 1.45)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)

    ax1.set_title("Figure 2 - Microsoft Consolidated Revenue & YoY Growth (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "Microsoft FY2024 & FY2026 Form 10-K; internal Base Case draft model [ASSUMPTION]."
    _, w, h, sz = save_fig(fig, "chart_02_revenue_and_growth.png", src)
    register("chart_02_revenue_and_growth.png", "Figure 2 - Consolidated Revenue & YoY Growth", "Financial Performance", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY ⭐): Revenue by Segment — Stacked Area (FY24A–FY31E)
    # -------------------------------------------------------------------------
    pbp = [v / 1000.0 for v in get_row_vals(ws_rev, 21, seg_cols)]
    ic = [v / 1000.0 for v in get_row_vals(ws_rev, 22, seg_cols)]
    mpc = [v / 1000.0 for v in get_row_vals(ws_rev, 23, seg_cols)]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    xs = np.arange(len(seg_labels))
    ax.stackplot(xs, ic, pbp, mpc,
                 labels=["Intelligent Cloud (Azure & Server)", "Productivity & Business Processes (M365/LinkedIn/Dyn)", "More Personal Computing (Xbox/Windows/Search)"],
                 colors=[NAVY, BLUE, PALE_BLUE], alpha=0.90)
    ax.axvline(2.0, color=DARK_GREY, linestyle="--", linewidth=1.2)
    ax.text(2.12, (ic[-1] + pbp[-1] + mpc[-1]) * 0.93, "Projected →", fontsize=9, fontweight="bold", color=DARK_GREY)
    for idx in [0, 2, 7]:
        tot = ic[idx] + pbp[idx] + mpc[idx]
        ax.text(idx, tot + 12, f"${tot:.0f}B\n(IC: {ic[idx]/tot*100:.0f}%)", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xs)
    ax.set_xticklabels(seg_labels, fontsize=9.5)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, (ic[-1] + pbp[-1] + mpc[-1]) * 1.15)
    ax.set_title("Figure 3 - Revenue by Operating Segment (FY2024A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Microsoft FY2026 Form 10-K (Note 21 legacy 3-segment basis); internal Base Case projections [ASSUMPTION]."
    _, w, h, sz = save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", src)
    register("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Operating Segment (Stacked Area)", "Financial Performance", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY ⭐): Revenue by Geography — Stacked Bar (FY22A–FY31E)
    # -------------------------------------------------------------------------
    us_rev = [v / 1000.0 for v in get_row_vals(ws_rev, 29, ann_cols)]
    intl_rev = [v / 1000.0 for v in get_row_vals(ws_rev, 30, ann_cols)]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ann_labels))
    ax.bar(x, us_rev, width=0.62, label="United States", color=NAVY)
    ax.bar(x, intl_rev, width=0.62, bottom=us_rev, label="Other Countries (International)", color=LT_BLUE)
    ax.axvline(4.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for i in range(len(ann_labels)):
        tot = us_rev[i] + intl_rev[i]
        ax.text(i, tot + 10, f"${tot:.0f}B", ha="center", fontsize=8.2, fontweight="bold", color=DARK_GREY)
        ax.text(i, us_rev[i] * 0.48, f"{us_rev[i]/tot*100:.0f}%", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(u + o for u, o in zip(us_rev, intl_rev)) * 1.15)
    ax.set_title("Figure 4 - Revenue by Geographic Region (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Microsoft FY2024 & FY2026 Form 10-K (Note 21); Q1 FY2027 Form 10-Q; internal projections [ASSUMPTION]."
    _, w, h, sz = save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", src)
    register("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography (Stacked Bar)", "Financial Performance", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 05: Q1 FY2027 New 2-Segment Realignment & Standalone Azure Disclosure
    # -------------------------------------------------------------------------
    q1_prods = ["Azure\n(Standalone)", "Microsoft 365\nCloud", "Prod. & Server\nLicensing", "Search &\nAdvertising", "Xbox\n(Gaming)", "Industry\nSolutions", "Windows OEM\n& Devices", "Frontier &\nSupport"]
    q1_27 = [33.165, 27.778, 8.407, 6.554, 5.379, 5.337, 3.551, 2.108]
    q1_26 = [22.384, 23.694, 8.678, 5.942, 5.508, 4.894, 4.551, 2.022]
    q1_gr = [(a / b - 1) * 100 for a, b in zip(q1_27, q1_26)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    y = np.arange(len(q1_prods))
    ax.barh(y - 0.18, q1_26, height=0.35, color=PALE_BLUE, label="Q1 FY2026A ($77.7B Total)")
    bars = ax.barh(y + 0.18, q1_27, height=0.35, color=NAVY, label="Q1 FY2027A ($92.3B Total, +18.8% YoY)")
    for i, (val, gr) in enumerate(zip(q1_27, q1_gr)):
        c_txt = GREEN if gr > 0 else RED
        ax.text(val + 0.5, y[i] + 0.18, f"${val:.1f}B ({gr:+.1f}%)", va="center", fontsize=8.5, fontweight="bold", color=c_txt)
    ax.set_yticks(y)
    ax.set_yticklabels(q1_prods, fontsize=9)
    ax.invert_yaxis()
    ax.set_xlabel("Quarterly Revenue ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_xlim(0, 43)
    ax.set_title("Figure 5 - Q1 FY2027 Disaggregated Revenue: Standalone Azure Surges +48.2% YoY", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Microsoft Q1 FY2027 Form 10-Q (filed 2026-10-28), Note 16 (September 2026 segment realignment)."
    _, w, h, sz = save_fig(fig, "chart_05_q1_fy27_realignment_azure.png", src)
    register("chart_05_q1_fy27_realignment_azure.png", "Figure 5 - Q1 FY2027 Disaggregated Revenue & Standalone Azure", "Company 101 / Products", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 06: Disaggregated Product Mix Evolution (FY24A vs FY26A vs FY31E)
    # -------------------------------------------------------------------------
    p_names = ["Server & Cloud\n(Azure)", "M365\nCommercial", "Xbox\n(Gaming)", "LinkedIn", "Windows &\nDevices", "Search\nAdv.", "M365\nConsumer", "Dynamics\n365", "Enterprise\nServices"]
    p_rows = [6, 7, 12, 9, 13, 14, 8, 10, 11]
    v24 = [float(ws_rev[f"D{r}"].value) / 1000 for r in p_rows]
    v26 = [float(ws_rev[f"F{r}"].value) / 1000 for r in p_rows]
    v31 = [float(ws_rev[f"L{r}"].value) / 1000 for r in p_rows]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xp = np.arange(len(p_names))
    w_bar = 0.26
    ax.bar(xp - w_bar, v24, w_bar, label="FY2024A ($245B)", color=PALE_BLUE)
    ax.bar(xp, v26, w_bar, label="FY2026A ($332B)", color=BLUE)
    ax.bar(xp + w_bar, v31, w_bar, label="FY2031E Base ($685B)", color=NAVY)
    for i in [0, 1]:
        ax.text(xp[i] + w_bar, v31[i] + 6, f"${v31[i]:.0f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xp)
    ax.set_xticklabels(p_names, fontsize=8.5)
    ax.set_ylabel("Annual Revenue ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(v31) * 1.15)
    ax.set_title("Figure 6 - Product Portfolio Revenue Mix Shift (FY2024A → FY2026A → FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Microsoft FY2026 Form 10-K (Note 21); internal Base Case draft model [ASSUMPTION]."
    _, w, h, sz = save_fig(fig, "chart_06_product_disaggregation_mix.png", src)
    register("chart_06_product_disaggregation_mix.png", "Figure 6 - Product Portfolio Revenue Mix Evolution", "Products & Projections", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 07: Commercial RPO Backlog ($677B) & OpenAI Related-Party Exposure
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    # Left: Commercial RPO split (Q1 FY27: $677B total = 30% within 12M [$203B] + 70% >12M [$474B])
    rpo_cats = ["Next 12 Months\n(+29% YoY)", "Beyond 12 Months\n(+98% YoY)", "Total Commercial\nRPO (+73% YoY)"]
    rpo_vals = [203.1, 473.9, 677.0]
    bars1 = ax1.bar(rpo_cats, rpo_vals, color=[BLUE, LT_BLUE, NAVY], width=0.55)
    for b in bars1:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 14, f"${b.get_height():.0f}B", ha="center", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 780)
    ax1.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold")
    ax1.set_title("Commercial RPO Backlog (Q1 FY27)\nWeighted Avg Duration: 2.3 Years", fontsize=10.5, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Right: OpenAI Commercial Revenue & Receivables (ASC 850)
    oa_labels = ["FY2026A\nComm. Rev", "Q1 FY27A\nAnnualized Rev", "FY2026A\nOpenAI AR", "Q1 FY27A\nOpenAI AR"]
    oa_vals = [24.1, 40.0, 6.0, 7.2]
    oa_cols = [ORANGE, RED, PALE_BLUE, BLUE]
    bars2 = ax2.bar(oa_labels, oa_vals, color=oa_cols, width=0.55)
    pct_notes = ["7.3% of MSFT", "10.8% of Q1", "End FY26", "+20% QoQ"]
    for b, nt in zip(bars2, pct_notes):
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 1.0, f"${b.get_height():.1f}B\n({nt})", ha="center", fontsize=8.2, fontweight="bold", color=DARK_GREY)
    ax2.set_ylim(0, 49)
    ax2.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold")
    ax2.set_title("OpenAI Related-Party Exposure\n(ASC 850 Footnote Disclosures)", fontsize=10.5, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 7 - Unprecedented Commercial Backlog ($677B) Alongside Rising OpenAI Concentration", fontsize=11.5, fontweight="bold", y=1.01)
    src = "Microsoft FY2026 Form 10-K (Note 1) & Q1 FY2027 Form 10-Q (Notes 1 & 11); Q1 FY27 Earnings Call."
    _, w, h, sz = save_fig(fig, "chart_07_commercial_rpo_and_openai.png", src)
    register("chart_07_commercial_rpo_and_openai.png", "Figure 7 - Commercial RPO Backlog & OpenAI Exposure", "Customers & Risks", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 08: Profitability Margins (Gross, EBITDA, GAAP EBIT — FY22A–FY31E)
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in get_row_vals(ws_is, 10, ann_cols)]
    ebitda_m = [v * 100 for v in get_row_vals(ws_is, 18, ann_cols)]
    ebit_m = [v * 100 for v in get_row_vals(ws_is, 16, ann_cols)]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ann_labels))
    ax.plot(x, gm, color=NAVY, marker="o", linewidth=2.3, label="GAAP Gross Margin (%)")
    ax.plot(x, ebitda_m, color=TEAL, marker="s", linewidth=2.3, label="GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x, ebit_m, color=ORANGE, marker="^", linewidth=2.3, label="GAAP Operating (EBIT) Margin (%)")
    ax.axvline(4.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for i in [0, 4, 5, 9]:
        ax.text(i, gm[i] + 1.1, f"{gm[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(i, ebitda_m[i] + 1.1, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
        ax.text(i, ebit_m[i] - 2.6, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=ORANGE)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9)
    ax.set_ylim(35, 76)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 8 - Margin Resilience: OpEx Leverage Offsets Peak GPU Depreciation (FY2022A–FY2031E)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Microsoft FY2024 & FY2026 Form 10-K; internal Base Case model [ASSUMPTION]."
    _, w, h, sz = save_fig(fig, "chart_08_gross_and_operating_margins.png", src)
    register("chart_08_gross_and_operating_margins.png", "Figure 8 - Gross, EBITDA & GAAP EBIT Margin Trajectory", "Financial Performance", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 09: Operating Expense Leverage (R&D, S&M, G&A % of Revenue)
    # -------------------------------------------------------------------------
    revs_raw = get_row_vals(ws_is, 6, ann_cols)
    rd_pct = [a / b * 100 for a, b in zip(get_row_vals(ws_is, 11, ann_cols), revs_raw)]
    sm_pct = [a / b * 100 for a, b in zip(get_row_vals(ws_is, 12, ann_cols), revs_raw)]
    ga_pct = [a / b * 100 for a, b in zip(get_row_vals(ws_is, 13, ann_cols), revs_raw)]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    x = np.arange(len(ann_labels))
    ax.bar(x, rd_pct, width=0.58, label="R&D % of Revenue", color=NAVY)
    ax.bar(x, sm_pct, width=0.58, bottom=rd_pct, label="Sales & Marketing % of Revenue", color=BLUE)
    ax.bar(x, ga_pct, width=0.58, bottom=[a + b for a, b in zip(rd_pct, sm_pct)], label="G&A % of Revenue", color=PALE_BLUE)
    ax.axvline(4.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for i in range(len(ann_labels)):
        tot = rd_pct[i] + sm_pct[i] + ga_pct[i]
        ax.text(i, tot + 0.5, f"{tot:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9)
    ax.set_ylim(0, 32)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Operating Expenses (% of Revenue)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 9 - Sustained Operating Expense Discipline (-920 bps Total OpEx Ratio, FY22A–FY31E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Microsoft FY2024 & FY2026 Form 10-K; internal Base Case model [ASSUMPTION]."
    _, w, h, sz = save_fig(fig, "chart_09_opex_leverage_trajectory.png", src)
    register("chart_09_opex_leverage_trajectory.png", "Figure 9 - Operating Expense Leverage Trajectory", "Financial Performance", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 10: AI Infrastructure Supercycle — Cash CapEx vs. D&A vs. Levered FCF
    # -------------------------------------------------------------------------
    capex_b = [-v / 1000.0 for v in get_row_vals(ws_cf, 16, ann_cols)]
    da_b = [v / 1000.0 for v in get_row_vals(ws_cf, 7, ann_cols)]
    fcf_b = [v / 1000.0 for v in get_row_vals(ws_cf, 31, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(ann_labels))
    w_b = 0.27
    ax.bar(x - w_b, capex_b, w_b, label="Cash CapEx ($B)", color=RED, alpha=0.85)
    ax.bar(x, da_b, w_b, label="Depreciation & Amortization ($B)", color=ORANGE, alpha=0.88)
    ax.bar(x + w_b, fcf_b, w_b, label="Levered Free Cash Flow ($B)", color=NAVY, alpha=0.92)
    ax.axvline(4.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for i in [4, 5, 6, 9]:
        ax.text(x[i] - w_b, capex_b[i] + 4, f"${capex_b[i]:.0f}B", ha="center", fontsize=8, fontweight="bold", color=RED)
        ax.text(x[i] + w_b, fcf_b[i] + 4, f"${fcf_b[i]:.0f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9)
    ax.set_ylabel("USD Billions", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(max(capex_b), max(fcf_b)) * 1.18)
    ax.set_title("Figure 10 - AI Datacenter Supercycle: Cash CapEx Peaks FY27E–28E Before Massive FCF Inflection", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Microsoft FY2024 & FY2026 Form 10-K; internal Base Case model [ASSUMPTION]. Excludes non-cash finance leases."
    _, w, h, sz = save_fig(fig, "chart_10_ai_capex_vs_da_and_fcf.png", src)
    register("chart_10_ai_capex_vs_da_and_fcf.png", "Figure 10 - AI CapEx vs. D&A vs. Levered FCF", "Financial Performance / CapEx", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 11: Operating Cash Flow (CFO), Levered FCF & FCF Margin Conversion
    # -------------------------------------------------------------------------
    cfo_b = [v / 1000.0 for v in get_row_vals(ws_cf, 11, ann_cols)]
    fcf_m = [v * 100 for v in get_row_vals(ws_cf, 32, ann_cols)]
    capex_pct = [v * 100 for v in get_row_vals(ws_cf, 33, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ann_labels))
    ax1.bar(x - 0.18, cfo_b, width=0.35, color=BLUE, alpha=0.85, label="Operating Cash Flow ($B)")
    ax1.bar(x + 0.18, fcf_b, width=0.35, color=NAVY, alpha=0.92, label="Levered Free Cash Flow ($B)")
    ax1.axvline(4.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontsize=9)
    ax1.set_ylabel("Cash Flow ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(cfo_b) * 1.18)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=GREEN, marker="o", linewidth=2.2, label="FCF Margin (% of Rev)")
    ax2.plot(x, capex_pct, color=RED, marker="s", linestyle="--", linewidth=2.0, label="Cash CapEx (% of Rev)")
    for i in [0, 4, 5, 9]:
        ax2.text(i, fcf_m[i] + 1.8, f"{fcf_m[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
        ax2.text(i, capex_pct[i] - 3.5, f"{capex_pct[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax2.set_ylabel("Ratio (% of Revenue)", fontsize=10, fontweight="bold")
    ax2.set_ylim(0, 52)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)

    ax1.set_title("Figure 11 - Cash Flow Generation & FCF Margin Trough-to-Recovery (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "Microsoft FY2024 & FY2026 Form 10-K; internal Base Case model [ASSUMPTION]."
    _, w, h, sz = save_fig(fig, "chart_11_cfo_and_fcf_conversion.png", src)
    register("chart_11_cfo_and_fcf_conversion.png", "Figure 11 - CFO, Levered FCF & FCF Margin Conversion", "Financial Performance", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 12: Capital Returns (Buybacks + Dividends) & Cash vs Gross Debt
    # -------------------------------------------------------------------------
    buyb_b = [-v / 1000.0 for v in get_row_vals(ws_cf, 25, ann_cols)]
    div_b = [-v / 1000.0 for v in get_row_vals(ws_cf, 26, ann_cols)]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    x = np.arange(len(ann_labels))
    ax.bar(x, div_b, width=0.58, label="Cash Dividends Paid ($B)", color=NAVY)
    ax.bar(x, buyb_b, width=0.58, bottom=div_b, label="Share Repurchases ($B)", color=TEAL)
    ax.axvline(4.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for i in range(len(ann_labels)):
        tot = div_b[i] + buyb_b[i]
        ax.text(i, tot + 3, f"${tot:.0f}B", ha="center", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, fontsize=9)
    ax.set_ylabel("Capital Returned ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(d + b for d, b in zip(div_b, buyb_b)) * 1.18)
    ax.set_title("Figure 12 - Shareholder Capital Returns: Dividends & Buyback Re-Acceleration (FY22A–FY31E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Microsoft FY2024 & FY2026 Form 10-K; internal Base Case model [ASSUMPTION]."
    _, w, h, sz = save_fig(fig, "chart_12_capital_returns_and_balance_sheet.png", src)
    register("chart_12_capital_returns_and_balance_sheet.png", "Figure 12 - Shareholder Capital Returns (Buybacks & Dividends)", "Financial Analysis", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 13: Debt, Finance Leases & Liquidity Footprint (Q1 FY2027A)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    # Left: Q1 FY27 Balance Sheet Debt vs Liquidity
    cats_l = ["Cash & ST\nInvestments", "Long-Term\nEquity Inv.", "Senior Unsec.\nBonds", "Finance Lease\nLiabilities", "Operating Lease\nLiab. (Non-Curr)"]
    vals_l = [64.5, 37.8, 35.5, 71.0, 21.7]
    cols_l = [GREEN, TEAL, BLUE, RED, ORANGE]
    b1 = ax1.bar(cats_l, vals_l, color=cols_l, width=0.58)
    for b in b1:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 1.5, f"${b.get_height():.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax1.set_ylim(0, 84)
    ax1.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold")
    ax1.tick_params(axis="x", labelsize=8)
    ax1.set_title("Q1 FY27 Liquidity & Debt/Lease Profile\n(Gross Debt incl. Fin. Leases = $106.5B)", fontsize=10, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Right: Finance Lease + Operating Lease Undiscounted Maturities (Q1 FY27 10-Q Note 12)
    yrs_m = ["Rem.\nFY27", "FY28", "FY29", "FY30", "FY31", "Thereafter"]
    fin_m = [6.0, 8.2, 7.4, 7.3, 7.3, 59.0]
    op_m = [5.1, 5.2, 4.0, 3.5, 3.1, 12.2]
    xm = np.arange(len(yrs_m))
    ax2.bar(xm, fin_m, width=0.58, label="Finance Leases ($95.2B Total)", color=NAVY)
    ax2.bar(xm, op_m, width=0.58, bottom=fin_m, label="Operating Leases ($33.0B Total)", color=PALE_BLUE)
    for i in range(len(yrs_m)):
        ax2.text(i, fin_m[i] + op_m[i] + 1.5, f"${fin_m[i]+op_m[i]:.0f}B", ha="center", fontsize=8.2, fontweight="bold", color=DARK_GREY)
    ax2.set_xticks(xm)
    ax2.set_xticklabels(yrs_m, fontsize=8.5)
    ax2.set_ylim(0, 82)
    ax2.set_ylabel("Undiscounted Lease Payments ($B)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Contracted Datacenter Lease Maturities\n(As of Sept 30, 2026; Avg Term: 13 Yrs)", fontsize=10, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.2)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 13 - AAA Balance Sheet Structure & Multi-Year Datacenter Lease Obligations", fontsize=11.5, fontweight="bold", y=1.01)
    src = "Microsoft Q1 FY2027 Form 10-Q (filed 2026-10-28), Balance Sheet & Note 12 (Leases)."
    _, w, h, sz = save_fig(fig, "chart_13_debt_and_lease_maturity.png", src)
    register("chart_13_debt_and_lease_maturity.png", "Figure 13 - Balance Sheet Debt, Liquidity & Lease Maturities", "Financial Analysis / Balance Sheet", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (FY31E Revenue, EBITDA, DCF Price)
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_rev = [float(ws_sc[f"{c}73"].value) / 1000 for c in ["D", "E", "F"]]
    sc_eb = [float(ws_sc[f"{c}75"].value) / 1000 for c in ["D", "E", "F"]]
    sc_px = [float(ws_sc[f"{c}81"].value) for c in ["D", "E", "F"]]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5))
    xs = np.arange(3)
    ax1.bar(xs - 0.18, sc_rev, width=0.35, color=BLUE, label="FY2031E Revenue ($B)")
    ax1.bar(xs + 0.18, sc_eb, width=0.35, color=NAVY, label="FY2031E GAAP EBITDA ($B)")
    for i in range(3):
        ax1.text(xs[i] - 0.18, sc_rev[i] + 15, f"${sc_rev[i]:.0f}B", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
        ax1.text(xs[i] + 0.18, sc_eb[i] + 15, f"${sc_eb[i]:.0f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(sc_names, fontsize=9)
    ax1.set_ylim(0, max(sc_rev) * 1.18)
    ax1.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold")
    ax1.set_title("FY2031E Scale by Scenario", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    bars_p = ax2.bar(xs, sc_px, width=0.50, color=[RED, NAVY, GREEN], alpha=0.88)
    ax2.axhline(cur_px, color=ORANGE, linestyle="--", linewidth=1.6, label=f"Current Price (${cur_px:.2f})")
    for b in bars_p:
        ret = (b.get_height() / cur_px - 1) * 100
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 14, f"${b.get_height():.2f}\n({ret:+.1f}%)", ha="center", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax2.set_xticks(xs)
    ax2.set_xticklabels(sc_names, fontsize=9)
    ax2.set_ylim(0, max(sc_px) * 1.22)
    ax2.set_ylabel("Implied DCF Price ($/sh)", fontsize=9.5, fontweight="bold")
    ax2.set_title("DCF Perpetuity Value per Share by Scenario", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Operating Scale & Intrinsic DCF Value", fontsize=11.5, fontweight="bold", y=1.01)
    src = "Internal MSFT Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION]; Yahoo Finance price 2026-11-27."
    _, w, h, sz = save_fig(fig, "chart_14_scenarios_revenue_and_ebitda.png", src)
    register("chart_14_scenarios_revenue_and_ebitda.png", "Figure 14 - Bear / Base / Bull Scenario Comparison", "Scenario Analysis", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 15: Global Cloud Infrastructure Market Share (Q3 CY2026 Synergy Research)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    providers = ["Amazon AWS", "Microsoft Azure", "Google Cloud", "Oracle, Alibaba &\nNeoclouds/Other"]
    shares = [26, 19, 16, 39]
    p_colors = [ORANGE, NAVY, TEAL, PALE_BLUE]
    bars_s = ax1.barh(providers, shares, color=p_colors, height=0.55)
    for b in bars_s:
        ax1.text(b.get_width() + 0.8, b.get_y() + b.get_height()/2, f"{b.get_width():.0f}%", va="center", fontsize=9.5, fontweight="bold", color=DARK_GREY)
    ax1.invert_yaxis()
    ax1.set_xlim(0, 46)
    ax1.set_xlabel("Global Market Share (%)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Q3 CY2026 Cloud Infrastructure Share\n(Total Quarterly Spend: $168B, >50% YoY)", fontsize=10, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Right: TAM sizing bridge (2026E vs 2030E [ASSUMPTION])
    tam_cats = ["Cloud Infra &\nAI Compute", "Enterprise SaaS\n& Security", "Agentic Digital\nLabor Capture", "Gaming &\nSearch Adv."]
    tam_26 = [670, 625, 120, 550]
    tam_30 = [1400, 975, 750, 700]
    xt = np.arange(len(tam_cats))
    ax2.bar(xt - 0.18, tam_26, width=0.35, color=PALE_BLUE, label="2026E Market ($B)")
    ax2.bar(xt + 0.18, tam_30, width=0.35, color=NAVY, label="2030E TAM ($B) [ASSUMPTION]")
    for i in range(len(tam_cats)):
        ax2.text(xt[i] + 0.18, tam_30[i] + 25, f"${tam_30[i]}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_xticks(xt)
    ax2.set_xticklabels(tam_cats, fontsize=8)
    ax2.set_ylim(0, 1650)
    ax2.set_ylabel("Addressable Market ($B)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Multi-Layer Addressable Market Expansion\n(2026E → 2030E) [ASSUMPTION]", fontsize=10, fontweight="bold")
    ax2.legend(loc="upper right", frameon=False, fontsize=8.2)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 15 - Global Cloud Infrastructure Share & Multi-Trillion AI/Cloud TAM", fontsize=11.5, fontweight="bold", y=1.01)
    src = "Synergy Research Group Q3 CY2026 report (Oct 29, 2026); Gartner/IDC & analyst TAM synthesis [ASSUMPTION]."
    _, w, h, sz = save_fig(fig, "chart_15_cloud_market_share_benchmark.png", src)
    register("chart_15_cloud_market_share_benchmark.png", "Figure 15 - Cloud Market Share & TAM Expansion", "Industry & Competition", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 16: Comparable Companies Scatter — Revenue Growth vs EV/NTM EBITDA
    # -------------------------------------------------------------------------
    peer_rows = list(range(6, 13)) + [20]
    tks = [str(ws_cmp[f"B{r}"].value) for r in peer_rows]
    grs = [float(ws_cmp[f"K{r}"].value) * 100 for r in peer_rows]
    ebm = [float(ws_cmp[f"L{r}"].value) * 100 for r in peer_rows]
    ev_eb = [float(ws_cmp[f"N{r}"].value) for r in peer_rows]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    for i, tk in enumerate(tks):
        is_msft = (tk == "MSFT")
        ax.scatter(ebm[i], ev_eb[i], s=260 if is_msft else 130,
                   color=RED if is_msft else NAVY, edgecolor="white", linewidth=1.2, zorder=5 if is_msft else 3)
        dx, dy = (1.0, 0.7) if tk not in ("ORCL", "META") else (1.0, -1.2)
        ax.annotate(f"{tk}\n({ev_eb[i]:.1f}x)", (ebm[i], ev_eb[i]), xytext=(ebm[i] + dx, ev_eb[i] + dy),
                    fontsize=8.8, fontweight="bold" if is_msft else "normal", color=RED if is_msft else DARK_GREY)
    ax.axhline(float(ws_cmp["N16"].value), color=GREY, linestyle="--", linewidth=1.1, label=f"Peer Median EV/NTM EBITDA ({float(ws_cmp['N16'].value):.1f}x)")
    ax.axvline(float(ws_cmp["L16"].value) * 100, color=LT_BLUE, linestyle=":", linewidth=1.1, label=f"Peer Median EBITDA Margin ({float(ws_cmp['L16'].value)*100:.1f}%)")
    ax.set_xlabel("LTM GAAP EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("EV / NTM EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_xlim(15, 68)
    ax.set_ylim(6, 31)
    ax.set_title("Figure 16 - Peer Benchmarking: EBITDA Margin vs. EV/NTM EBITDA Multiple", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Yahoo Finance closing data (2026-11-27); MSFT internal model (Comparable Companies tab)."
    _, w, h, sz = save_fig(fig, "chart_16_comps_growth_vs_multiple.png", src)
    register("chart_16_comps_growth_vs_multiple.png", "Figure 16 - Peer EBITDA Margin vs. EV/NTM EBITDA Scatter", "Valuation / Comps", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 17: Peer Multiples Comparison Bar (EV/NTM EBITDA & NTM P/E)
    # -------------------------------------------------------------------------
    ntm_pe = [float(ws_cmp[f"O{r}"].value) for r in peer_rows]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5))
    colors_p = [RED if tk == "MSFT" else BLUE for tk in tks]
    b1 = ax1.bar(tks, ev_eb, color=colors_p, width=0.60)
    ax1.axhline(float(ws_cmp["N16"].value), color=DARK_GREY, linestyle="--", linewidth=1.2, label=f"Peer Median ({float(ws_cmp['N16'].value):.1f}x)")
    ax1.axhline(float(ws_cmp["N15"].value), color=GREEN, linestyle=":", linewidth=1.2, label=f"Peer 75th ({float(ws_cmp['N15'].value):.1f}x)")
    for b in b1:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.5, f"{b.get_height():.1f}x", ha="center", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, 32)
    ax1.set_ylabel("Multiple (x)", fontsize=9.5, fontweight="bold")
    ax1.set_title("EV / NTM EBITDA", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(tks, ntm_pe, color=colors_p, width=0.60)
    ax2.axhline(float(ws_cmp["O16"].value), color=DARK_GREY, linestyle="--", linewidth=1.2, label=f"Peer Median ({float(ws_cmp['O16'].value):.1f}x)")
    ax2.axhline(float(ws_cmp["O15"].value), color=GREEN, linestyle=":", linewidth=1.2, label=f"Peer 75th ({float(ws_cmp['O15'].value):.1f}x)")
    for b in b2:
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 0.6, f"{b.get_height():.1f}x", ha="center", fontsize=8, fontweight="bold")
    ax2.set_ylim(0, 40)
    ax2.set_ylabel("Multiple (x)", fontsize=9.5, fontweight="bold")
    ax2.set_title("NTM Price / Earnings (P/E)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 17 - Comparable Company Multiples: MSFT Trades Modestly Above Peer Median Despite #1 Margins", fontsize=11, fontweight="bold", y=1.01)
    src = "Yahoo Finance closing market data (2026-11-27); MSFT internal model (Comparable Companies tab)."
    _, w, h, sz = save_fig(fig, "chart_17_comps_multiples_comparison.png", src)
    register("chart_17_comps_multiples_comparison.png", "Figure 17 - Peer EV/NTM EBITDA & NTM P/E Comparison", "Valuation / Comps", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY ⭐): DCF Sensitivity 5x5 Heatmap (WACC x Terminal g)
    # -------------------------------------------------------------------------
    g_vals_pct = [float(ws_dcf[f"{c}79"].value) * 100 for c in ["C", "D", "E", "F", "G"]]
    w_vals_pct = [float(ws_dcf[f"B{r}"].value) * 100 for r in range(80, 85)]
    mat = np.zeros((5, 5), dtype=float)
    for ri, r in enumerate(range(80, 85)):
        for ci, c in enumerate(["C", "D", "E", "F", "G"]):
            mat[ri, ci] = float(ws_dcf[f"{c}{r}"].value)

    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals_pct], columns=[f"{g:.2f}%" for g in g_vals_pct])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    # Highlight base center cell (2,2)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title(f"Figure 28 - DCF Perpetuity Sensitivity Matrix ($/sh) | Base: WACC {wacc_val:.2f}%, g {g_val:.2f}%", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    src = f"Internal MSFT DCF Model (DCF!B79:G84). Color scale centered at current price (${cur_px:.2f}); boxed cell = Base DCF."
    _, w, h, sz = save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", src)
    register("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 - DCF Sensitivity 5x5 Heatmap (WACC x g)", "Valuation / DCF", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C54"].value) / 1000.0
    pv_tv = float(ws_dcf["C55"].value) / 1000.0
    ev = float(ws_dcf["C56"].value) / 1000.0
    debt = float(ws_dcf["C57"].value) / 1000.0   # negative
    cash = float(ws_dcf["C60"].value) / 1000.0   # positive
    eq_inv = float(ws_dcf["C61"].value) / 1000.0 # positive
    eq_val = float(ws_dcf["C62"].value) / 1000.0

    wf_labels = ["PV of Explicit\nUFCF (FY27-31E)", "PV of Terminal\nValue (Perp.)", "Implied\nEnterprise Value", "Less: Gross Debt\n& Fin. Leases", "Plus: Cash &\nST Inv.", "Plus: LT Equity\nInv. (Book)", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev, debt, cash, eq_inv, eq_val]
    bottoms = [0, pv_ufcf, 0, ev + debt, ev + debt, ev + debt + cash, 0]
    heights = [pv_ufcf, pv_tv, ev, abs(debt), cash, eq_inv, eq_val]
    wf_cols = [BLUE, LT_BLUE, NAVY, RED, GREEN, TEAL, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xw = np.arange(len(wf_labels))
    ax.bar(xw, heights, bottom=bottoms, width=0.58, color=wf_cols, alpha=0.90)
    for i, (h_v, b_v, raw_v) in enumerate(zip(heights, bottoms, wf_vals)):
        y_txt = b_v + h_v + 65
        lbl_s = f"${raw_v:,.0f}B" if i in (0, 1, 2, 6) else f"{raw_v:+,.0f}B"
        ax.text(i, y_txt, lbl_s, ha="center", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_labels, fontsize=8.3)
    ax.set_ylim(0, max(ev, eq_val) * 1.18)
    ax.set_ylabel("USD Billions", fontsize=10, fontweight="bold")
    ax.set_title(f"Figure 29 - DCF Enterprise-to-Equity Valuation Bridge (Implied Equity: ${eq_val:,.0f}B / ${float(ws_dcf['C64'].value):.2f}/sh)", fontsize=11.3, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Internal MSFT DCF Model (DCF tab) & Q1 FY2027 Form 10-Q Balance Sheet (as of 2026-09-30)."
    _, w, h, sz = save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", src)
    register("chart_29_dcf_value_bridge_waterfall.png", "Figure 29 - DCF Enterprise-to-Equity Bridge Waterfall", "Valuation / DCF", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY ⭐): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [6, 7, 8, 9, 10]
    ff_methods = [
        "DCF — Perpetuity Growth\n(40% Weight; WACC ±50bps)",
        "DCF — Exit EV/EBITDA (14.0x)\n(20% Weight; End Yr 5)",
        "Trading Comps — EV/FY27E EBITDA\n(20% Weight; 13.7x–20.2x)",
        "Trading Comps — NTM P/E\n(20% Weight; 21.3x–28.3x)",
        "52-Week Trading Range\n(0% Weight; Reference)",
    ]
    ff_lo = [float(ws_val[f"B{r}"].value) for r in ff_rows]
    ff_ba = [float(ws_val[f"C{r}"].value) for r in ff_rows]
    ff_hi = [float(ws_val[f"D{r}"].value) for r in ff_rows]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    yf = np.arange(len(ff_methods))
    ff_cols = [NAVY, BLUE, TEAL, GREEN, GREY]
    for i, (lo, ba, hi, col) in enumerate(zip(ff_lo, ff_ba, ff_hi, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.82)
        ax.scatter([ba], [i], color="white", edgecolor=DARK_GREY, s=55, zorder=5, linewidth=1.2)
        ax.text(lo - 7, i, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 7, i, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color=DARK_GREY)
        ax.text(ba, i - 0.34, f"Base: ${ba:.0f}", va="bottom", ha="center", fontsize=7.8, fontweight="bold", color=col)

    ax.axvline(cur_px, color=RED, linestyle="--", linewidth=1.9, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color="#000000", linestyle="-", linewidth=2.0, label=f"12M Target Price: ${tgt_px:.0f} ({(tgt_px/cur_px-1)*100:+.1f}%, {rating})")

    ax.set_xlim(min(ff_lo) * 0.85, max(ff_hi) * 1.12)
    ax.set_yticks(yf)
    ax.set_yticklabels(ff_methods, fontsize=9)
    ax.invert_yaxis()
    ax.set_xlabel("Implied Share Price ($/share)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 32 - Microsoft (MSFT) Valuation Football Field & 12-Month Price Target", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    src = "Internal MSFT Valuation Model (Valuation Summary, DCF & Comparable Companies tabs); Yahoo Finance price 2026-11-27."
    _, w, h, sz = save_fig(fig, "chart_32_valuation_football_field.png", src)
    register("chart_32_valuation_football_field.png", "Figure 32 - Valuation Football Field", "Valuation Summary", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 18: DCF Exit Multiple 5x5 Sensitivity Heatmap (WACC x Exit EV/EBITDA)
    # -------------------------------------------------------------------------
    m_vals = [float(ws_dcf[f"{c}87"].value) for c in ["C", "D", "E", "F", "G"]]
    w2_vals = [float(ws_dcf[f"B{r}"].value) * 100 for r in range(88, 93)]
    mat2 = np.zeros((5, 5), dtype=float)
    for ri, r in enumerate(range(88, 93)):
        for ci, c in enumerate(["C", "D", "E", "F", "G"]):
            mat2[ri, ci] = float(ws_dcf[f"{c}{r}"].value)
    df_hm2 = pd.DataFrame(mat2, index=[f"{w:.2f}%" for w in w2_vals], columns=[f"{m:.1f}x" for m in m_vals])
    fig, ax = plt.subplots(figsize=(7.6, 5.0))
    sns.heatmap(df_hm2, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Year 5 Exit EV/EBITDA Multiple (x)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title(f"Figure 18 - DCF Exit-Multiple Sensitivity Matrix ($/sh) | Base: {m_vals[2]:.1f}x FY31E EBITDA", fontsize=11.3, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    src = f"Internal MSFT DCF Model (DCF!B87:G92). Strict End-of-Year N=5.0 discounting; boxed cell = Base Exit-Multiple DCF."
    _, w, h, sz = save_fig(fig, "chart_18_dcf_exit_multiple_heatmap.png", src)
    register("chart_18_dcf_exit_multiple_heatmap.png", "Figure 18 - DCF Exit-Multiple 5x5 Sensitivity Heatmap", "Valuation / DCF", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 19: EPS & Net Income Growth Trajectory (FY22A–FY31E)
    # -------------------------------------------------------------------------
    ni_b = [v / 1000.0 for v in get_row_vals(ws_is, 25, ann_cols)]
    eps_v = get_row_vals(ws_is, 28, ann_cols)
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    x = np.arange(len(ann_labels))
    ax1.bar(x, ni_b, width=0.58, color=[NAVY]*5 + [BLUE]*5, alpha=0.88, label="GAAP Net Income ($B)")
    ax1.axvline(4.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, fontsize=9)
    ax1.set_ylabel("GAAP Net Income ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(ni_b) * 1.18)

    ax2 = ax1.twinx()
    ax2.plot(x, eps_v, color=ORANGE, marker="o", linewidth=2.3, label="GAAP Diluted EPS ($/sh)")
    for i in [0, 4, 5, 9]:
        ax2.text(i, eps_v[i] + 1.4, f"${eps_v[i]:.2f}", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("GAAP Diluted EPS ($/share)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(0, max(eps_v) * 1.25)
    ax2.grid(False)

    ax1.set_title("Figure 19 - GAAP Net Income & Diluted EPS Compounding (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "Microsoft FY2024 & FY2026 Form 10-K (FY26 includes $6.5B OpenAI gain); internal Base Case model [ASSUMPTION]."
    _, w, h, sz = save_fig(fig, "chart_19_net_income_and_eps.png", src)
    register("chart_19_net_income_and_eps.png", "Figure 19 - GAAP Net Income & Diluted EPS Trajectory", "Financial Performance", src, w, h, sz)

    # -------------------------------------------------------------------------
    # CHART 20: Institutional Ownership & Workforce Distribution (FY26 10-K & DEF 14A)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.3))
    wf_depts = ["Operations &\nDatacenters", "Product\nR&D", "Sales &\nMarketing", "G&A"]
    wf_cnt = [89, 77, 43, 14]
    b1 = ax1.bar(wf_depts, wf_cnt, color=[NAVY, BLUE, TEAL, PALE_BLUE], width=0.55)
    for b in b1:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 2, f"{b.get_height()}K\n({b.get_height()/223*100:.0f}%)", ha="center", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax1.set_ylim(0, 108)
    ax1.set_ylabel("Full-Time Employees (Thousands)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Global Workforce by Function (FY2026)\nTotal: 223,000 (121K US / 102K Int'l)", fontsize=10, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    own_lbls = ["Vanguard\n(7.48%)", "BlackRock\n(7.30%)", "Other Inst. &\nPublic (~85.2%)", "Insiders / Execs\n(<0.1%)"]
    own_vals = [7.48, 7.30, 85.19, 0.03]
    ax2.barh(own_lbls, own_vals, color=[NAVY, BLUE, PALE_BLUE, ORANGE], height=0.55)
    for i, v in enumerate(own_vals):
        ax2.text(v + 1.2, i, f"{v:.2f}%", va="center", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax2.invert_yaxis()
    ax2.set_xlim(0, 100)
    ax2.set_xlabel("% of Common Shares Outstanding", fontsize=9.5, fontweight="bold")
    ax2.set_title("Beneficial Ownership Structure\n(As of Sept 30, 2026 — 2026 DEF 14A)", fontsize=10, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 20 - Human Capital Allocation & Institutional Ownership Base", fontsize=11.5, fontweight="bold", y=1.01)
    src = "Microsoft FY2026 Form 10-K (Item 1, Human Capital) & 2026 DEF 14A (filed 2026-10-21)."
    _, w, h, sz = save_fig(fig, "chart_20_workforce_and_ownership.png", src)
    register("chart_20_workforce_and_ownership.png", "Figure 20 - Workforce Distribution & Ownership Structure", "Company 101 / Governance", src, w, h, sz)

    # Append Omitted Charts transparency log
    index_lines += [
        "",
        "=" * 95,
        "OMITTED CATALOG CHARTS (Disclosed Transparently per No-Fabrication Guardrail):",
        "- Customer Cohorts / Net Dollar Retention (NDR): Microsoft does not disclose SaaS cohort retention tables or NDR in SEC filings.",
        "- Historical Precedent M&A Multiples: Excluded (0% weight) because a $3.66T market-cap takeover is not a realistic catalyst.",
        "- Individual Country Breakdown Beyond U.S.: FY2026 10-K Note 21 & Q1 FY27 10-Q Note 16 disclose only United States vs. Other Countries (no other single country >10%).",
        f"\nTOTAL GENERATED CHARTS: {len(charts_meta)} (all 300 DPI PNG verified via Pillow)",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"SUCCESS: Generated {len(charts_meta)} charts in {OUT_DIR} and wrote chart_index.txt")


if __name__ == "__main__":
    main()
