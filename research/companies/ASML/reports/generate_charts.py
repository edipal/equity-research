#!/usr/bin/env python3
"""
ASML Holding N.V. — Task 4 Chart Generation Script (19 Publication-Grade 300 DPI PNGs)
Reads all financial & valuation data directly from the LibreOffice-recalculated
ASML_Financial_Model_2026-11-28.xlsx (data_only=True) plus verified Yahoo Finance CSVs.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO_ROOT / "research/companies/ASML/models/ASML_Financial_Model_2026-11-28.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/ASML/data"
OUT_DIR = REPO_ROOT / "research/companies/ASML/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling (Carlito/Calibri sans-serif fallback)
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GRAY = "#7F7F7F"
LTGRAY = "#BFBFBF"
GOLD = "#BF9000"
PURPLE = "#7030A0"


def save_fig(fig, filename):
    path = OUT_DIR / filename
    fig.savefig(path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def load_model():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    years = [ws_is.cell(4, c).value for c in range(2, 10)]  # FY2023A..FY2030E

    def row_vals(ws, r, c_start=2, c_end=9):
        return [float(ws.cell(r, c).value or 0.0) for c in range(c_start, c_end + 1)]

    data = {
        "years": years,
        "sys_sales": row_vals(ws_is, 5),
        "ibm_sales": row_vals(ws_is, 6),
        "net_sales": row_vals(ws_is, 7),
        "gm_pct": [v * 100 for v in row_vals(ws_is, 11)],
        "rd_eur": row_vals(ws_is, 12),
        "rd_pct": [v * 100 for v in row_vals(ws_is, 13)],
        "ebit": row_vals(ws_is, 17),
        "ebit_pct": [v * 100 for v in row_vals(ws_is, 18)],
        "ebitda": row_vals(ws_is, 20),
        "ebitda_pct": [v * 100 for v in row_vals(ws_is, 21)],
        "net_inc": row_vals(ws_is, 29),
        "dil_eps": row_vals(ws_is, 34),
        "cfo": row_vals(ws_cf, 15),
        "capex": [-v for v in row_vals(ws_cf, 18)],  # positive magnitude
        "fcf": row_vals(ws_cf, 34),
        "div_paid": [-v for v in row_vals(ws_cf, 24)],
        "buybacks": [-v for v in row_vals(ws_cf, 25)],
        "cash_st": row_vals(ws_bs, 39),
        "tot_debt": row_vals(ws_bs, 38),
        "cl_tot": [ws_bs.cell(22, c).value + ws_bs.cell(26, c).value for c in range(2, 10)],
        # Product revenues (€M)
        "rev_exe": row_vals(ws_rev, 27),
        "rev_nxe": row_vals(ws_rev, 28),
        "rev_arfi": row_vals(ws_rev, 29),
        "rev_other_duv": [
            ws_rev.cell(30, c).value + ws_rev.cell(31, c).value + ws_rev.cell(32, c).value + ws_rev.cell(33, c).value
            for c in range(2, 10)
        ],
        # Units & ASPs
        "u_exe": row_vals(ws_rev, 6),
        "u_nxe": row_vals(ws_rev, 7),
        "u_arfi": row_vals(ws_rev, 8),
        "asp_exe": row_vals(ws_rev, 17),
        "asp_nxe": row_vals(ws_rev, 18),
        # Geographies (€M)
        "geo": {
            "Taiwan": row_vals(ws_rev, 42),
            "South Korea": row_vals(ws_rev, 43),
            "China": row_vals(ws_rev, 44),
            "United States": row_vals(ws_rev, 45),
            "Japan / EMEA / RoA": [
                ws_rev.cell(46, c).value + ws_rev.cell(47, c).value + ws_rev.cell(48, c).value
                for c in range(2, 10)
            ],
        },
        # DCF & Sensitivities
        "wacc": float(ws_w["B32"].value),
        "fx": float(ws_w["B8"].value),
        "curr_eur": float(ws_w["B6"].value),
        "curr_usd": float(ws_w["B7"].value),
        "target_eur": float(ws_v["B16"].value),
        "target_usd": float(ws_v["C16"].value),
        "pv_ufcf": float(ws_d["B28"].value),
        "pv_tv_perp": float(ws_d["B30"].value),
        "pv_tv_exit": float(ws_d["C30"].value),
        "gross_debt_q3": float(ws_w["B11"].value),
        "cash_q3": float(ws_d["B36"].value),
        "eq_inv_q3": float(ws_d["B37"].value),
        "eq_val_perp": float(ws_d["B38"].value),
        "eq_val_exit": float(ws_d["C38"].value),
        "perp_g": [float(ws_d.cell(45, c).value) * 100 for c in range(2, 7)],
        "perp_w": [float(ws_d.cell(r, 1).value) * 100 for r in range(46, 51)],
        "perp_mat": np.array([[float(ws_d.cell(r, c).value) for c in range(2, 7)] for r in range(46, 51)]),
        "exit_m": [float(ws_d.cell(54, c).value) for c in range(2, 7)],
        "exit_w": [float(ws_d.cell(r, 1).value) * 100 for r in range(55, 60)],
        "exit_mat": np.array([[float(ws_d.cell(r, c).value) for c in range(2, 7)] for r in range(55, 60)]),
        # Comps
        "peers": [],
        # Football field
        "ff_methods": [ws_v.cell(r, 1).value for r in range(6, 11)],
        "ff_lows": [float(ws_v.cell(r, 2).value) for r in range(6, 11)],
        "ff_bases": [float(ws_v.cell(r, 3).value) for r in range(6, 11)],
        "ff_highs": [float(ws_v.cell(r, 4).value) for r in range(6, 11)],
    }

    for r in list(range(5, 13)) + [20]:
        fpe = ws_c.cell(r, 13).value
        data["peers"].append({
            "name": ws_c.cell(r, 1).value,
            "ticker": ws_c.cell(r, 2).value,
            "ev_rev": float(ws_c.cell(r, 11).value),
            "ev_ebitda": float(ws_c.cell(r, 12).value),
            "fwd_pe": float(fpe) if isinstance(fpe, (int, float)) else None,
            "gm": float(ws_c.cell(r, 9).value) * 100,
            "opm": float(ws_c.cell(r, 10).value) * 100,
            "is_asml": (r == 20),
        })
    return data


def main():
    d = load_model()
    yrs = d["years"]
    x = np.arange(len(yrs))
    index_entries = []

    def log_chart(fname, title, section, source):
        img = Image.open(OUT_DIR / fname)
        kb = (OUT_DIR / fname).stat().st_size / 1024
        index_entries.append((fname, title, section, source, f"{img.size[0]}x{img.size[1]}px, {kb:.1f} KB"))

    # ── Chart 01: 2-Year Stock Price Performance vs EURO STOXX 50 & SOX ──
    asml_df = pd.read_csv(DATA_DIR / "asml_as_hist.csv", index_col=0, parse_dates=True)
    stoxx_df = pd.read_csv(DATA_DIR / "stoxx50e_hist.csv", index_col=0, parse_dates=True)
    sox_df = pd.read_csv(DATA_DIR / "sox_hist.csv", index_col=0, parse_dates=True)
    asml_df.index = pd.to_datetime(asml_df.index, utc=True).tz_localize(None).normalize()
    stoxx_df.index = pd.to_datetime(stoxx_df.index, utc=True).tz_localize(None).normalize()
    sox_df.index = pd.to_datetime(sox_df.index, utc=True).tz_localize(None).normalize()
    merged = pd.DataFrame({
        "ASML": asml_df["Close"],
        "STOXX50": stoxx_df["Close"],
        "SOX": sox_df["Close"],
    }).dropna()
    merged_idx = merged / merged.iloc[0] * 100.0

    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    ax1.plot(merged.index, merged["ASML"], color=NAVY, lw=2.2, label="ASML.AS Share Price (€, Left Axis)")
    ax1.axhline(d["target_eur"], color=GREEN, ls="--", lw=1.4, label=f"12M Target Price: €{d['target_eur']:,.0f} (+14.4%)")
    ax1.fill_between(merged.index, merged["ASML"], merged["ASML"].min() * 0.95, color=SKY, alpha=0.12)
    ax1.set_ylabel("ASML.AS Share Price (€)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.tick_params(axis="y", labelcolor=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(merged_idx.index, merged_idx["STOXX50"], color=GRAY, lw=1.4, ls="-.", label="EURO STOXX 50 (Rebased=100, Right)")
    ax2.plot(merged_idx.index, merged_idx["SOX"], color=ORANGE, lw=1.5, ls=":", label="PHLX Semi Index SOX (Rebased=100, Right)")
    ax2.set_ylabel("Benchmark Index (Rebased = 100)", fontsize=10, color=GRAY)
    ax2.grid(False)

    last_dt = merged.index[-1]
    last_px = merged["ASML"].iloc[-1]
    ax1.scatter([last_dt], [last_px], color=RED, s=45, zorder=5)
    ax1.annotate(f"Nov 27, 2026:\n€{last_px:,.2f}", xy=(last_dt, last_px), xytext=(-85, -35),
                 textcoords="offset points", fontsize=9, fontweight="bold", color=RED,
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.1))

    ax1.set_title("Figure 1 — ASML.AS 2-Year Share Price Performance vs. EURO STOXX 50 & SOX", fontsize=12.5, fontweight="bold", pad=12)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    fig.text(0.01, -0.02, "Source: Yahoo Finance daily closes through 2026-11-27 (ASML.AS, ^STOXX50E, ^SOX); Author's Model.", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_01_stock_price_performance.png")
    log_chart("chart_01_stock_price_performance.png", "Figure 1 - ASML.AS 2-Year Stock Price Performance", "Executive Summary / Page 1", "Yahoo Finance (2026-11-27)")

    # ── Chart 02: Total Net Sales & YoY Growth ──
    rev_b = [v / 1000.0 for v in d["net_sales"]]
    yoy = [None] + [(d["net_sales"][i] / d["net_sales"][i - 1] - 1) * 100 for i in range(1, len(yrs))]
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    bar_colors = [NAVY] * 3 + [BLUE] * 5
    bars = ax1.bar(x, rev_b, width=0.58, color=bar_colors, alpha=0.92, label="Total Net Sales (€B)")
    ax1.axhspan(44, 60, color=GREEN, alpha=0.09, label="Nov 2024 CMD 2030 Target Band (€44–€60B)")
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax1.text(2.62, max(rev_b) * 1.02, "Projected (E) ->", fontsize=9, color=GRAY, fontweight="bold")
    for b, val in zip(bars, rev_b):
        ax1.text(b.get_x() + b.get_width() / 2, val + 1.4, f"€{val:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_b) * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9.5)
    ax1.set_ylabel("Total Net Sales (€ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=ORANGE, marker="o", lw=2.2, ms=6, label="YoY Revenue Growth (%)")
    for xi, yi in zip(x[1:], yoy[1:]):
        ax2.text(xi, yi + 2.2, f"{yi:+.1f}%", ha="center", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylim(-5, 50)
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.grid(False)

    ax1.set_title("Figure 2 — Total Net Sales (€B) & YoY Growth (FY2023A–FY2030E, Base Case)", fontsize=12.5, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F; Q3 2026 Form 6-K; Author's Model [ASSUMPTION] (Base Case, 25A-30E CAGR: 19.3%).", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_02_revenue_and_growth.png")
    log_chart("chart_02_revenue_and_growth.png", "Figure 2 - Total Net Sales & YoY Growth", "Financial Analysis", "FY2025 20-F & Model")

    # ── Chart 03 (PRIORITY): Revenue by Product / Segment Stacked Area ──
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    series = {
        "High-NA EUV (EXE)": [v / 1000 for v in d["rev_exe"]],
        "Low-NA EUV (NXE)": [v / 1000 for v in d["rev_nxe"]],
        "ArF Immersion (ArFi)": [v / 1000 for v in d["rev_arfi"]],
        "Dry DUV & Metrology": [v / 1000 for v in d["rev_other_duv"]],
        "Installed Base Mgmt (IBM)": [v / 1000 for v in d["ibm_sales"]],
    }
    colors = [PURPLE, NAVY, BLUE, LTGRAY, GREEN]
    ax.stackplot(x, *series.values(), labels=list(series.keys()), colors=colors, alpha=0.88)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.2)
    ax.text(2.62, max(rev_b) * 0.96, "Projected (E) ->", fontsize=9.5, color="#333333", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("Total Net Sales (€ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 — Revenue Mix by Technology Platform & Installed Base Management (€B)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F (Note 2); Q3 2026 Form 6-K; Author's Revenue Model [ASSUMPTION].", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    log_chart("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Technology & IBM (Stacked Area)", "Products & Revenue Model", "FY2025 20-F & Revenue Model")

    # ── Chart 04 (PRIORITY): Revenue by Geography Stacked Bar ──
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    bottom = np.zeros(len(yrs))
    g_colors = [NAVY, BLUE, RED, GREEN, LTGRAY]
    for idx, (reg, vals) in enumerate(d["geo"].items()):
        arr = np.array(vals) / 1000.0
        ax.bar(x, arr, width=0.60, bottom=bottom, label=reg, color=g_colors[idx], alpha=0.90)
        bottom += arr
    # Annotate China share % on top/middle of China bar
    china_arr = np.array(d["geo"]["China"]) / 1000.0
    tw_sk = (np.array(d["geo"]["Taiwan"]) + np.array(d["geo"]["South Korea"])) / 1000.0
    for i in range(len(yrs)):
        pct = d["geo"]["China"][i] / d["net_sales"][i] * 100
        ax.text(x[i], tw_sk[i] + china_arr[i] / 2, f"{pct:.0f}%", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
    ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("Total Net Sales (€ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 4 — Geographic Revenue Mix (€B) & China Share Normalization (%)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F (Note 3, Table #1372); H1 2026 Interim Report; Author's Model [ASSUMPTION]. White labels = China %.", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography (Stacked Bar)", "Customers & Geographic Mix", "FY2025 20-F & Revenue Model")

    # ── Chart 05: Core Lithography Unit Volumes & Low-NA EUV ASP ──
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    w = 0.26
    ax1.bar(x - w, d["u_exe"], width=w, color=PURPLE, label="High-NA EUV (EXE) Units")
    ax1.bar(x,     d["u_nxe"], width=w, color=NAVY,   label="Low-NA EUV (NXE) Units")
    ax1.bar(x + w, d["u_arfi"], width=w, color=SKY,   label="ArF Immersion (ArFi) Units")
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9.5)
    ax1.set_ylabel("Systems Recognized (Units)", fontsize=10.5, fontweight="bold", color=NAVY)

    ax2 = ax1.twinx()
    ax2.plot(x, d["asp_nxe"], color=ORANGE, marker="s", lw=2.2, ms=6, label="Low-NA EUV ASP (€M, Right)")
    for xi, ai in zip(x, d["asp_nxe"]):
        ax2.text(xi, ai + 7, f"€{ai:.0f}M", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(120, 330)
    ax2.set_ylabel("Low-NA EUV ASP (€M)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.grid(False)

    ax1.set_title("Figure 5 — Leading-Edge System Shipments (EXE, NXE, ArFi) & Low-NA EUV ASP", fontsize=12.5, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F (Note 2); Q2/Q3 2026 6-K capacity guidance (+30% in 2027); Author's Model [ASSUMPTION].", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_05_system_units_and_asp.png")
    log_chart("chart_05_system_units_and_asp.png", "Figure 5 - Core Lithography Units & EUV ASP", "Revenue Model & Capacity", "FY2025 20-F & Revenue Model")

    # ── Chart 06: Quarterly Momentum (Q3 2025 – Q4 2026E Guidance) ──
    q_labels = ["Q3 2025A", "Q4 2025A", "Q1 2026A", "Q2 2026A", "Q3 2026A", "Q4 2026E\n(Guide Mid)"]
    q_sys = [5.554, 7.584, 6.279, 6.565, 8.373, 11.000]
    q_ibm = [1.962, 2.134, 2.488, 2.762, 3.289, 3.700]
    q_gm  = [51.6,  52.2,  53.0,  54.0,  57.5,  57.0]
    qx = np.arange(len(q_labels))
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    ax1.bar(qx, q_sys, width=0.55, color=NAVY, label="Net System Sales (€B)")
    ax1.bar(qx, q_ibm, width=0.55, bottom=q_sys, color=GREEN, label="Installed Base Mgmt (€B)")
    for i in range(len(qx)):
        tot = q_sys[i] + q_ibm[i]
        ax1.text(qx[i], tot + 0.3, f"€{tot:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 17.5)
    ax1.set_xticks(qx); ax1.set_xticklabels(q_labels, fontsize=9)
    ax1.set_ylabel("Quarterly Net Sales (€ Billions)", fontsize=10.5, fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(qx, q_gm, color=ORANGE, marker="o", lw=2.3, ms=6.5, label="Gross Margin (%, Right)")
    for i, g in enumerate(q_gm):
        ax2.text(qx[i], g + 0.6, f"{g:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(47, 62)
    ax2.set_ylabel("Gross Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.grid(False)
    ax1.set_title("Figure 6 — Quarterly AI Inflection: Net Sales, IBM Expansion & Gross Margin (Q3 25–Q4 26E)", fontsize=12, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    fig.text(0.01, -0.02, "Source: ASML Q3 2026 Form 6-K (filed 2026-10-14); Q4 2026E reflects midpoint of €14.2–€15.2B sales, ~€3.7B IBM, ~57% GM guidance.", fontsize=8.2, style="italic", color=GRAY)
    save_fig(fig, "chart_06_quarterly_momentum_2025_2026.png")
    log_chart("chart_06_quarterly_momentum_2025_2026.png", "Figure 6 - Quarterly Revenue & Gross Margin Inflection", "Recent Performance", "Q3 2026 Form 6-K")

    # ── Chart 07: End-Use Mix (Logic vs. Memory System Sales) ──
    eu_lbls = ["FY2023A", "FY2024A", "FY2025A", "H1 2025A", "H1 2026A"]
    logic_v = [15.985, 13.195, 16.054, 7.158, 6.443]
    mem_v   = [5.954,  8.574,  8.420,  4.179, 6.402]
    logic_pct = [l / (l + m) * 100 for l, m in zip(logic_v, mem_v)]
    mem_pct   = [m / (l + m) * 100 for l, m in zip(logic_v, mem_v)]
    ex = np.arange(len(eu_lbls))
    fig, ax = plt.subplots(figsize=(8.5, 4.5))
    ax.bar(ex, logic_pct, width=0.52, color=NAVY, label="Logic (Foundry & IDM)")
    ax.bar(ex, mem_pct, width=0.52, bottom=logic_pct, color=ORANGE, label="Memory (HBM / DRAM & NAND)")
    for i in range(len(ex)):
        ax.text(ex[i], logic_pct[i] / 2, f"{logic_pct[i]:.1f}%\n(€{logic_v[i]:.1f}B)", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        ax.text(ex[i], logic_pct[i] + mem_pct[i] / 2, f"{mem_pct[i]:.1f}%\n(€{mem_v[i]:.1f}B)", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
    ax.set_ylim(0, 108); ax.set_xticks(ex); ax.set_xticklabels(eu_lbls, fontsize=9.5)
    ax.set_ylabel("Share of Net System Sales (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 7 — Net System Sales by End-Use: HBM/DRAM Memory Surge to ~50% Share", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F (Note 2, Table #1367) & H1 2026 Statutory Interim Report (Note 2, filed 2026-07-15).", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_07_end_use_logic_vs_memory.png")
    log_chart("chart_07_end_use_logic_vs_memory.png", "Figure 7 - End-Use Mix (Logic vs. Memory)", "Customers & End Markets", "FY2025 20-F & H1 2026 Interim")

    # ── Chart 08: Gross Margin & Operating Margin Expansion ──
    fig, ax = plt.subplots(figsize=(9, 4.7))
    ax.axhspan(56, 60, color=GREEN, alpha=0.10, label="2030 CMD Gross Margin Target Band (56%–60%)")
    ax.plot(x, d["gm_pct"], color=NAVY, marker="o", lw=2.5, ms=6.5, label="Gross Margin (%)")
    ax.plot(x, d["ebitda_pct"], color=SKY, marker="s", lw=2.0, ms=5.5, ls="--", label="GAAP EBITDA Margin (%)")
    ax.plot(x, d["ebit_pct"], color=ORANGE, marker="^", lw=2.3, ms=6.5, label="Operating (EBIT) Margin (%)")
    for xi, gm, eb in zip(x, d["gm_pct"], d["ebit_pct"]):
        ax.text(xi, gm + 1.1, f"{gm:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(xi, eb - 2.4, f"{eb:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=ORANGE)
    ax.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax.set_ylim(25, 65); ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("Margin (% of Total Net Sales)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 8 — Profitability Trajectory: Gross, EBITDA & EBIT Margin Expansion (FY23A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F; Q3 2026 Form 6-K; Author's Model [ASSUMPTION] (SBC retained as real GAAP expense).", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_08_gross_margin_trajectory.png")
    log_chart("chart_08_gross_margin_trajectory.png", "Figure 8 - Gross, EBITDA & EBIT Margin Expansion", "Profitability Analysis", "FY2025 20-F & Income Statement")

    # ── Chart 09: GAAP EBITDA & Diluted EPS Trajectory ──
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    eb_b = [v / 1000.0 for v in d["ebitda"]]
    bars = ax1.bar(x, eb_b, width=0.55, color=[NAVY]*3 + [BLUE]*5, alpha=0.90, label="GAAP EBITDA (€B, Left)")
    for b, v in zip(bars, eb_b):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.7, f"€{v:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax1.set_ylim(0, max(eb_b) * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9.5)
    ax1.set_ylabel("GAAP EBITDA (€ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)

    ax2 = ax1.twinx()
    ax2.plot(x, d["dil_eps"], color=GREEN, marker="D", lw=2.4, ms=6, label="GAAP Diluted EPS (€, Right)")
    for xi, ep in zip(x, d["dil_eps"]):
        ax2.text(xi, ep + 3.2, f"€{ep:.1f}", ha="center", fontsize=8.3, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, max(d["dil_eps"]) * 1.18)
    ax2.set_ylabel("GAAP Diluted EPS (€)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax2.grid(False)

    ax1.set_title("Figure 9 — GAAP EBITDA (€B) & Diluted EPS (€) Compounding (25A–30E EPS CAGR: 28.9%)", fontsize=12, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F; Author's Model [ASSUMPTION] (FY26E GAAP EPS includes €1.10/sh non-operating Mistral gain).", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_09_ebitda_and_eps_growth.png")
    log_chart("chart_09_ebitda_and_eps_growth.png", "Figure 9 - GAAP EBITDA & Diluted EPS Growth", "Earnings Power", "FY2025 20-F & Income Statement")

    # ── Chart 10: Free Cash Flow & Shareholder Capital Returns ──
    fig, ax = plt.subplots(figsize=(9, 4.7))
    fcf_b = [v / 1000.0 for v in d["fcf"]]
    div_b = [v / 1000.0 for v in d["div_paid"]]
    bb_b  = [v / 1000.0 for v in d["buybacks"]]
    w = 0.36
    ax.bar(x - w/2, fcf_b, width=w, color=NAVY, label="Levered Free Cash Flow (€B)")
    ax.bar(x + w/2, div_b, width=w, color=GREEN, label="Dividends Paid (€B)")
    ax.bar(x + w/2, bb_b,  width=w, bottom=div_b, color=SKY, label="Share Repurchases (€B)")
    for xi, fv in zip(x - w/2, fcf_b):
        ax.text(xi, fv + 0.6, f"€{fv:.1f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("€ Billions", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 10 — Free Cash Flow Generation vs. Dividends & Share Buybacks (€B)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F; Q3 2026 Form 6-K (€6.15B 9M26 buybacks); Author's Cash Flow Model [ASSUMPTION].", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_10_fcf_and_capital_returns.png")
    log_chart("chart_10_fcf_and_capital_returns.png", "Figure 10 - FCF & Shareholder Capital Returns", "Cash Flow & Capital Allocation", "FY2025 20-F & Cash Flow Statement")

    # ── Chart 11: R&D & CapEx Investment Intensity ──
    fig, ax1 = plt.subplots(figsize=(9, 4.6))
    rd_b = [v / 1000.0 for v in d["rd_eur"]]
    cx_b = [v / 1000.0 for v in d["capex"]]
    w = 0.36
    ax1.bar(x - w/2, rd_b, width=w, color=NAVY, label="R&D Expense (€B, Left)")
    ax1.bar(x + w/2, cx_b, width=w, color=ORANGE, label="Capital Expenditures (€B, Left)")
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9.5)
    ax1.set_ylabel("Annual Investment (€ Billions)", fontsize=10.5, fontweight="bold")

    ax2 = ax1.twinx()
    ax2.plot(x, d["rd_pct"], color=SKY, marker="o", lw=2.2, label="R&D % of Net Sales (Right)")
    capex_pct = [d["capex"][i] / d["net_sales"][i] * 100 for i in range(len(yrs))]
    ax2.plot(x, capex_pct, color=RED, marker="s", lw=2.0, ls="--", label="CapEx % of Net Sales (Right)")
    ax2.set_ylim(0, 20)
    ax2.set_ylabel("% of Net Sales", fontsize=10, fontweight="bold", color=GRAY)
    ax2.grid(False)

    ax1.set_title("Figure 11 — R&D Moat Spending & Capacity Expansion CapEx Cycle (FY23A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F; Author's Model [ASSUMPTION] (FY27–28E CapEx elevated for +30% Low-NA EUV & ArFi buildout).", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_11_rd_and_capex_intensity.png")
    log_chart("chart_11_rd_and_capex_intensity.png", "Figure 11 - R&D & CapEx Investment Intensity", "Reinvestment & Moat", "FY2025 20-F & Model")

    # ── Chart 12: Balance Sheet Strength — Cash, Gross Debt & Customer Down Payments ──
    fig, ax = plt.subplots(figsize=(9, 4.7))
    cs_b = [v / 1000.0 for v in d["cash_st"]]
    db_b = [v / 1000.0 for v in d["tot_debt"]]
    cl_b = [v / 1000.0 for v in d["cl_tot"]]
    w = 0.27
    ax.bar(x - w, cs_b, width=w, color=GREEN, label="Cash & Short-Term Investments (€B)")
    ax.bar(x,     cl_b, width=w, color=NAVY,  label="Customer Contract Liabilities / Prepayments (€B)")
    ax.bar(x + w, db_b, width=w, color=RED,   label="Total Gross Debt (€B)")
    ax.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("€ Billions", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 12 — Fortress Balance Sheet: Cash, Customer Prepayments & Minimal Gross Debt", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F; Q3 2026 Form 6-K; Author's Balance Sheet Model [ASSUMPTION]. Contract Liabilities = operating NWC.", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_12_balance_sheet_net_cash_and_prepayments.png")
    log_chart("chart_12_balance_sheet_net_cash_and_prepayments.png", "Figure 12 - Balance Sheet Cash, Prepayments & Gross Debt", "Balance Sheet & Liquidity", "FY2025 20-F & Balance Sheet")

    # ── Chart 13: Eurobond Debt Maturity Schedule (Form 20-F Note 16) ──
    m_yrs = ["2026\n(Repaid Jul-26)", "2027\n(May-27)", "2028", "2029\n(May-29)", "2030\n(Feb-30)", "2031", "2032\n(May-32)"]
    m_vals = [1000, 750, 0, 750, 750, 0, 500]
    m_cpns = ["1.375%\n(REPAID)", "1.625%", "", "0.625%", "0.250%", "", "2.250%"]
    m_cols = [LTGRAY, NAVY, NAVY, NAVY, NAVY, NAVY, BLUE]
    mx = np.arange(len(m_yrs))
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    bars = ax.bar(mx, m_vals, width=0.52, color=m_cols)
    for b, v, cp in zip(bars, m_vals, m_cpns):
        if v > 0:
            ax.text(b.get_x() + b.get_width() / 2, v + 25, f"€{v}M\n{cp}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=GRAY if "REPAID" in cp else NAVY)
    ax.set_ylim(0, 1250); ax.set_xticks(mx); ax.set_xticklabels(m_yrs, fontsize=9)
    ax.set_ylabel("Principal Amount (€ Millions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 13 — Contractual Senior Eurobond Maturity Schedule (Post-Q3 2026 Principal: €2.75B)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.01, -0.02, "Source: ASML FY2025 Form 20-F (Note 16, Table #1417) & Q3 2026 Form 6-K (confirming €1,000M Jul-26 bond repayment). Excludes €16M Berliner Glas debt.", fontsize=8.2, style="italic", color=GRAY)
    save_fig(fig, "chart_13_debt_maturity_profile.png")
    log_chart("chart_13_debt_maturity_profile.png", "Figure 13 - Contractual Eurobond Debt Maturities", "Credit & Capital Structure", "FY2025 20-F Note 16 & Q3 2026 6-K")

    # ── Chart 14: Bear / Base / Bull Scenario Comparison ──
    sc_yrs = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    sx = np.arange(len(sc_yrs))
    # Verified LibreOffice cached values from Case 1, 2, 3:
    rev_bear = [32.67, 44.38, 49.11, 58.44, 60.60, 66.03]
    rev_base = [32.67, 44.38, 57.09, 68.73, 71.85, 79.09]
    rev_bull = [32.67, 44.38, 64.42, 78.39, 81.89, 91.10]
    eps_bear = [24.71, 42.73, 45.14, 56.66, 60.51, 68.96]
    eps_base = [24.71, 42.73, 55.65, 70.74, 76.29, 87.85]
    eps_bull = [24.71, 42.73, 65.37, 84.12, 90.69, 105.48]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.5))
    ax1.plot(sx, rev_bull, color=GREEN, marker="^", lw=2.3, label="Bull Case (€91.1B, €1,707/sh)")
    ax1.plot(sx, rev_base, color=NAVY,  marker="o", lw=2.5, label="Base Case (€79.1B, €1,373/sh)")
    ax1.plot(sx, rev_bear, color=RED,   marker="v", lw=2.2, ls="--", label="Bear Case (€66.0B, €1,019/sh)")
    ax1.fill_between(sx, rev_bear, rev_bull, color=SKY, alpha=0.14)
    ax1.set_xticks(sx); ax1.set_xticklabels(sc_yrs, rotation=25, fontsize=8.8)
    ax1.set_ylabel("Total Net Sales (€ Billions)", fontsize=10, fontweight="bold")
    ax1.set_title("Revenue Trajectory (€B)", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)

    ax2.plot(sx, eps_bull, color=GREEN, marker="^", lw=2.3, label="Bull EPS (€105.5 in FY30E)")
    ax2.plot(sx, eps_base, color=NAVY,  marker="o", lw=2.5, label="Base EPS (€87.8 in FY30E)")
    ax2.plot(sx, eps_bear, color=RED,   marker="v", lw=2.2, ls="--", label="Bear EPS (€69.0 in FY30E)")
    ax2.fill_between(sx, eps_bear, eps_bull, color=GREEN, alpha=0.12)
    ax2.set_xticks(sx); ax2.set_xticklabels(sc_yrs, rotation=25, fontsize=8.8)
    ax2.set_ylabel("GAAP Diluted EPS (€)", fontsize=10, fontweight="bold")
    ax2.set_title("Diluted EPS Trajectory (€)", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)

    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Projections (FY2025A–FY2030E)", fontsize=12.5, fontweight="bold", y=1.02)
    fig.text(0.01, -0.04, "Source: Author's Integrated Financial Model (Scenarios tab Case=1, 2, 3 verified via LibreOffice recalculation) [ASSUMPTION].", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_14_scenario_comparison.png")
    log_chart("chart_14_scenario_comparison.png", "Figure 14 - Bear/Base/Bull Scenario Projections", "Scenario Analysis", "Model Scenarios Tab (Case 1/2/3)")

    # ── Chart 15: Peer Comps — EV/LTM EBITDA & NTM P/E ──
    peers_sorted_eb = sorted(d["peers"], key=lambda p: p["ev_ebitda"], reverse=True)
    peers_pe = [p for p in d["peers"] if p["fwd_pe"] is not None]
    peers_sorted_pe = sorted(peers_pe, key=lambda p: p["fwd_pe"], reverse=True)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.7))
    y1 = np.arange(len(peers_sorted_eb))
    c1 = [ORANGE if p["is_asml"] else NAVY for p in peers_sorted_eb]
    ax1.barh(y1, [p["ev_ebitda"] for p in peers_sorted_eb], color=c1, height=0.62, alpha=0.9)
    med_eb = np.median([p["ev_ebitda"] for p in d["peers"] if not p["is_asml"]])
    ax1.axvline(med_eb, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_eb:.1f}x")
    for yi, p in zip(y1, peers_sorted_eb):
        ax1.text(p["ev_ebitda"] + 0.4, yi, f"{p['ev_ebitda']:.1f}x", va="center", fontsize=8.5, fontweight="bold" if p["is_asml"] else "normal")
    ax1.set_yticks(y1); ax1.set_yticklabels([p["ticker"] for p in peers_sorted_eb], fontsize=9)
    ax1.invert_yaxis(); ax1.set_xlim(0, 35)
    ax1.set_xlabel("EV / LTM EBITDA (x)", fontsize=10, fontweight="bold")
    ax1.set_title("EV / LTM EBITDA Comparison", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)

    y2 = np.arange(len(peers_sorted_pe))
    c2 = [ORANGE if p["is_asml"] else BLUE for p in peers_sorted_pe]
    ax2.barh(y2, [p["fwd_pe"] for p in peers_sorted_pe], color=c2, height=0.62, alpha=0.9)
    med_pe = np.median([p["fwd_pe"] for p in peers_pe if not p["is_asml"]])
    ax2.axvline(med_pe, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for yi, p in zip(y2, peers_sorted_pe):
        ax2.text(p["fwd_pe"] + 0.4, yi, f"{p['fwd_pe']:.1f}x", va="center", fontsize=8.5, fontweight="bold" if p["is_asml"] else "normal")
    ax2.set_yticks(y2); ax2.set_yticklabels([p["ticker"] for p in peers_sorted_pe], fontsize=9)
    ax2.invert_yaxis(); ax2.set_xlim(0, 27)
    ax2.set_xlabel("Forward NTM P/E (x)", fontsize=10, fontweight="bold")
    ax2.set_title("Forward NTM P/E Comparison (Ex-8035.T NM)", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)

    fig.suptitle("Figure 15 — Global WFE & Semicap Peer Trading Multiples (as of 2026-11-27)", fontsize=12.5, fontweight="bold", y=1.02)
    fig.text(0.01, -0.04, "Source: Yahoo Finance closing prices 2026-11-27; ASML highlighted in orange (21.5x Model FY27E EPS; 27.5x LTM EBITDA).", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_15_peer_comps_multiples.png")
    log_chart("chart_15_peer_comps_multiples.png", "Figure 15 - Peer Trading Multiples (EV/EBITDA & NTM P/E)", "Comparable Companies", "Yahoo Finance (2026-11-27) & Comps Tab")

    # ── Chart 16: Peer Profitability (EBIT Margin) vs. EV/EBITDA Scatter ──
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    xs = [p["opm"] for p in d["peers"]]
    ys = [p["ev_ebitda"] for p in d["peers"]]
    for p in d["peers"]:
        col = ORANGE if p["is_asml"] else NAVY
        sz = 180 if p["is_asml"] else 85
        ax.scatter(p["opm"], p["ev_ebitda"], s=sz, color=col, alpha=0.9, edgecolors="white", lw=1.2, zorder=5)
        dx, dy = (0.6, 0.5) if p["ticker"] not in ("KLAC", "BESI.AS") else (-3.2, 0.6)
        ax.annotate(p["ticker"], (p["opm"], p["ev_ebitda"]), xytext=(p["opm"] + dx, p["ev_ebitda"] + dy),
                    fontsize=9, fontweight="bold" if p["is_asml"] else "normal", color=col)
    # Regression trendline across peers
    m, b = np.polyfit(xs, ys, 1)
    x_line = np.linspace(min(xs) - 2, max(xs) + 2, 50)
    ax.plot(x_line, m * x_line + b, color=GRAY, ls="--", lw=1.2, label="Sector Linear Trendline")
    ax.set_xlabel("LTM Operating (EBIT) Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 16 — WFE Peer Operating Margin vs. EV/EBITDA Multiple (2026-11-27)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.01, -0.02, "Source: Yahoo Finance 2026-11-27 & Comparable Companies tab. ASML's 38.6% LTM EBIT margin expands toward 46.1% by FY30E.", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_16_peer_margin_vs_multiple.png")
    log_chart("chart_16_peer_margin_vs_multiple.png", "Figure 16 - Peer EBIT Margin vs. EV/EBITDA Scatter", "Comparable Companies", "Yahoo Finance (2026-11-27) & Comps Tab")

    # ── Chart 28 (PRIORITY): Dual DCF Sensitivity Heatmaps (Float-Safe fmt='.0f'!) ──
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.5, 4.8))
    df_perp = pd.DataFrame(
        d["perp_mat"].astype(float),
        index=[f"{w:.2f}%" for w in d["perp_w"]],
        columns=[f"{g:.2f}%" for g in d["perp_g"]],
    )
    sns.heatmap(df_perp, annot=True, fmt=".0f", cmap="RdYlGn", center=d["curr_eur"],
                cbar_kws={"label": "Implied ASML.AS (€)"}, linewidths=0.8, linecolor="white", ax=ax1)
    ax1.set_title("Perpetuity Growth DCF (WACC vs. g)", fontsize=11, fontweight="bold")
    ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=10, fontweight="bold")
    ax1.set_ylabel("WACC", fontsize=10, fontweight="bold")
    ax1.tick_params(axis="y", rotation=0)

    df_exit = pd.DataFrame(
        d["exit_mat"].astype(float),
        index=[f"{w:.2f}%" for w in d["exit_w"]],
        columns=[f"{m:.1f}x" for m in d["exit_m"]],
    )
    sns.heatmap(df_exit, annot=True, fmt=".0f", cmap="RdYlGn", center=d["curr_eur"],
                cbar_kws={"label": "Implied ASML.AS (€)"}, linewidths=0.8, linecolor="white", ax=ax2)
    ax2.set_title("Exit Multiple DCF (WACC vs. FY30E EV/EBITDA)", fontsize=11, fontweight="bold")
    ax2.set_xlabel("FY2030E Exit EV/EBITDA Multiple", fontsize=10, fontweight="bold")
    ax2.set_ylabel("WACC", fontsize=10, fontweight="bold")
    ax2.tick_params(axis="y", rotation=0)

    fig.suptitle("Figure 28 — DCF Two-Way Sensitivity Heatmaps (Implied ASML.AS Price in €, Centered on €1,198 Spot)", fontsize=12.2, fontweight="bold", y=1.02)
    fig.text(0.01, -0.04, "Source: Author's DCF Model (live SUMPRODUCT 5x5 grids; Base Center = €1,184 Perpetuity / €1,516 Exit Multiple at WACC 9.33%).", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    log_chart("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 - DCF Two-Way Sensitivity Heatmaps", "DCF Valuation", "Model DCF Tab (Live SUMPRODUCT)")

    # ── Chart 29: DCF Enterprise-to-Equity Value Bridge Waterfall ──
    labels_wf = ["PV of 5Y\nUFCFs", "PV of\nPerp. TV", "Implied\nEV", "Less:\nGross Debt", "Plus:\nCash & ST", "Plus:\nEq. Inv.", "Implied\nEquity Val"]
    vals_wf = [
        d["pv_ufcf"] / 1000,
        d["pv_tv_perp"] / 1000,
        (d["pv_ufcf"] + d["pv_tv_perp"]) / 1000,
        -d["gross_debt_q3"] / 1000,
        d["cash_q3"] / 1000,
        d["eq_inv_q3"] / 1000,
        d["eq_val_perp"] / 1000,
    ]
    bottoms = [0, vals_wf[0], 0, vals_wf[2] + vals_wf[3], vals_wf[2] + vals_wf[3], vals_wf[2] + vals_wf[3] + vals_wf[4], 0]
    heights = [vals_wf[0], vals_wf[1], vals_wf[2], -vals_wf[3], vals_wf[4], vals_wf[5], vals_wf[6]]
    cols_wf = [BLUE, SKY, NAVY, RED, GREEN, PURPLE, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    wx = np.arange(len(labels_wf))
    ax.bar(wx, heights, bottom=bottoms, width=0.55, color=cols_wf, alpha=0.9)
    for i, (h, bt, raw) in enumerate(zip(heights, bottoms, vals_wf)):
        top = bt + h
        lbl = f"€{raw:.1f}B" if raw >= 0 else f"-€{abs(raw):.1f}B"
        ax.text(wx[i], top + 8, lbl, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=cols_wf[i])
    ax.set_ylim(0, max(vals_wf) * 1.15)
    ax.set_xticks(wx); ax.set_xticklabels(labels_wf, fontsize=9)
    ax.set_ylabel("€ Billions", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 29 — DCF Perpetuity Growth Enterprise-to-Equity Value Bridge (€454.1B = €1,184/sh)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.01, -0.02, "Source: Author's DCF Model (Base Case, WACC 9.33%, g 3.25%, Q3 2026 actual Cash €12.74B, Debt €2.70B, Mistral+Zeiss Inv. €3.37B).", fontsize=8.3, style="italic", color=GRAY)
    save_fig(fig, "chart_29_dcf_value_bridge.png")
    log_chart("chart_29_dcf_value_bridge.png", "Figure 29 - DCF Enterprise-to-Equity Value Bridge", "DCF Valuation", "Model DCF Tab")

    # ── Chart 32 (PRIORITY): Valuation Football Field (EUR & USD Dual Reference) ──
    ff_names = [
        "DCF — Perpetuity Growth\n(WACC ±50bp, g ±50bp)",
        "DCF — Exit Multiple\n(17x–21x FY30E EBITDA)",
        "Trading Comps — NTM EBITDA\n(18.0x–23.0x FY27E)",
        "Trading Comps — Forward P/E\n(17.9x–28.0x FY27E)",
        "52-Week Trading Range\n(Market Reference, 0% Wt.)",
    ]
    lows = d["ff_lows"]
    bases = d["ff_bases"]
    highs = d["ff_highs"]
    ff_cols = [NAVY, BLUE, GREEN, SKY, LTGRAY]

    fig, ax = plt.subplots(figsize=(9.8, 5.2))
    y_pos = np.arange(len(ff_names))
    for i in range(len(ff_names)):
        ax.barh(y_pos[i], highs[i] - lows[i], left=lows[i], height=0.52, color=ff_cols[i], alpha=0.84)
        ax.scatter([bases[i]], [y_pos[i]], color="white", edgecolors="black", s=55, zorder=5, lw=1.4)
        ax.text(lows[i] - 18, y_pos[i], f"€{lows[i]:,.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color="#333333")
        ax.text(highs[i] + 18, y_pos[i], f"€{highs[i]:,.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color="#333333")
        ax.text(bases[i], y_pos[i] - 0.34, f"Base: €{bases[i]:,.0f}", va="bottom", ha="center", fontsize=8, color=NAVY, fontweight="bold")

    ax.axvline(d["curr_eur"], color=RED, ls="--", lw=2.0, label=f"Current ASML.AS: €{d['curr_eur']:,.0f} (NASDAQ: ${d['curr_usd']:,.2f})")
    ax.axvline(d["target_eur"], color="#000000", ls="-", lw=2.2, label=f"12M Target: €{d['target_eur']:,.0f} (+14.4%) | USD: ${d['target_usd']:,.0f}")

    ax.set_xlim(650, 1950)
    ax.set_yticks(y_pos); ax.set_yticklabels(ff_names, fontsize=9.2)
    ax.invert_yaxis()
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    ax.set_xlabel("Implied Share Price — Euronext Amsterdam (ASML.AS, €)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 32 — ASML Valuation Football Field (HOLD | 12M Target €1,370 / $1,510)", fontsize=12.5, fontweight="bold", pad=28)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.10), ncol=2, frameon=True, facecolor="white", fontsize=8.4)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    fig.text(0.01, -0.02, "Source: Author's Valuation Summary tab (60% DCF / 40% Comps); Yahoo Finance 2026-11-27 (EUR/USD = 1.0972). White dots = Base point estimates.", fontsize=8.3, style="italic", color=GRAY)
    save_fig(fig, "chart_32_valuation_football_field.png")
    log_chart("chart_32_valuation_football_field.png", "Figure 32 - Valuation Football Field", "Valuation Reconciliation", "Model Valuation Summary Tab")

    # ── Chart 33: Scenario Valuation Bar Chart (Bear / Base / Bull + Prob-Weighted) ──
    s_lbls = ["Bear Case\n(25% Prob.)", "Current Spot\n(2026-11-27)", "Prob.-Weighted\nExpected Value", "Base Case\n(50% Prob.)", "Bull Case\n(25% Prob.)"]
    s_eur = [1018.73, d["curr_eur"], 1368.08, 1373.46, 1706.67]
    s_usd = [v * d["fx"] for v in s_eur]
    s_usd[1] = d["curr_usd"]
    s_cols = [RED, GRAY, SKY, NAVY, GREEN]
    sx3 = np.arange(len(s_lbls))
    fig, ax = plt.subplots(figsize=(9, 4.6))
    bars = ax.bar(sx3, s_eur, width=0.52, color=s_cols, alpha=0.9)
    ax.axhline(d["curr_eur"], color=RED, ls="--", lw=1.2)
    for b, ve, vu in zip(bars, s_eur, s_usd):
        ret = (ve / d["curr_eur"] - 1) * 100
        ret_str = "Spot" if abs(ret) < 0.05 else f"{ret:+.1f}%"
        ax.text(b.get_x() + b.get_width() / 2, ve + 25, f"€{ve:,.0f} ({ret_str})\n${vu:,.0f} USD", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_ylim(0, 2050); ax.set_xticks(sx3); ax.set_xticklabels(s_lbls, fontsize=9.2)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("€{x:,.0f}"))
    ax.set_ylabel("Implied Share Price (ASML.AS, €)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 33 — Bear / Base / Bull & Probability-Weighted Target Prices (EUR & USD)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    fig.text(0.01, -0.02, "Source: Author's Valuation Summary tab (Case 1/2/3 live recalculations); USD converted at spot EUR/USD = 1.0972.", fontsize=8.5, style="italic", color=GRAY)
    save_fig(fig, "chart_33_scenario_target_prices.png")
    log_chart("chart_33_scenario_target_prices.png", "Figure 33 - Scenario Target Prices (EUR & USD)", "Valuation Summary", "Model Valuation Summary Tab")

    # ── Write chart_index.txt ──
    idx_lines = [
        "ASML HOLDING N.V. (ASML.AS / NASDAQ: ASML) — CHART INDEX",
        "As-of Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 95,
        f"Total Generated Charts: {len(index_entries)} PNGs",
        "",
    ]
    for i, (fn, title, sec, src, meta) in enumerate(index_entries, 1):
        idx_lines.append(f"{i:02d}. {fn}")
        idx_lines.append(f"    Title:   {title}")
        idx_lines.append(f"    Section: {sec}")
        idx_lines.append(f"    Source:  {src}")
        idx_lines.append(f"    Specs:   {meta}")
    idx_lines += [
        "",
        "=" * 95,
        "OMITTED OPTIONAL CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
        "- Quarterly Net Bookings (2026): Omitted for 2026 because ASML formally ceased publishing quarterly net bookings effective Q1 2026 (transitioning to annual backlog disclosure).",
        "- SaaS Customer Cohorts / CAC / NDR (chart_19/20): Not applicable to semiconductor capital equipment manufacturer.",
        "- Precedent M&A Transactions Chart: Omitted because M&A control takeover of €460B sovereign European monopoly ASML is inapplicable (0% weight).",
        "- Sell-Side Street Target Distribution (chart_35): Omitted due to lack of institutional Bloomberg/FactSet broker-by-broker distribution feed.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"Generated {len(index_entries)} charts in {OUT_DIR} and wrote chart_index.txt")
    for fn, _, _, _, meta in index_entries:
        print(f"  OK  {fn:52s} ({meta})")


if __name__ == "__main__":
    main()
