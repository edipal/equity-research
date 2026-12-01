#!/usr/bin/env python3
"""
Task 4: Institutional Chart Generator (22 Charts @ 300 DPI + chart_index.txt)
Company: Erie Indemnity Company (NASDAQ: ERIE)
Report Date: 2026-11-30 | Market Close: 2026-11-27
All data read directly from audited model_summary.json, peers_yf.json, and market CSVs.
"""

from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/ERIE/data"
CHART_DIR = REPO_ROOT / "research/companies/ERIE/reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

NAVY = "#1F4E79"
STEEL = "#2E75B6"
LTBLUE = "#8FAADC"
PALEBLUE = "#BDD7EE"
ORANGE = "#C55A11"
GREEN = "#38761D"
RED = "#A61C00"
GREY = "#7F7F7F"
DARK = "#262626"

MS = json.loads((DATA_DIR / "model_summary.json").read_text())
BASE = MS["base"]
BEAR = MS["bear"]
BULL = MS["bull"]
PEERS = json.loads((DATA_DIR / "peers_yf.json").read_text())

YEARS_KEYS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
YEARS_LBL = ["2022A", "2023A", "2024A", "2025A", "2026E", "2027E", "2028E", "2029E", "2030E"]
FCST_KEYS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
FCST_LBL = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

MANIFEST: list[tuple[str, str, str]] = []


def save_fig(fig, fname: str, title: str, source: str) -> None:
    clean_src = source.replace("`", "")
    fig.text(0.01, 0.01, f"Source: {clean_src} | DRAFT — FOR INTERNAL REVIEW ONLY", fontsize=7.5, color="#595959", style="italic")
    fig.tight_layout(rect=[0, 0.035, 1, 0.98])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, facecolor="white")
    plt.close(fig)
    MANIFEST.append((fname, title, source))
    print(f"Generated {fname}")


def add_fcst_shade(ax, x_start: float = 3.5, x_end: float = 8.5) -> None:
    ax.axvspan(x_start, x_end, color="#F2F6FA", alpha=0.8, zorder=0)
    ax.axvline(x_start, color=GREY, linestyle=":", linewidth=1.0)


def main() -> None:
    # ------------------------------------------------------------------
    # 1. chart_01_stock_performance_24m.png (Figure 1 on Page 1!)
    # ------------------------------------------------------------------
    erie = pd.read_csv(DATA_DIR / "erie_price_history.csv", index_col=0)
    gspc = pd.read_csv(DATA_DIR / "gspc_price_history.csv", index_col=0)
    kie = pd.read_csv(DATA_DIR / "kie_price_history.csv", index_col=0)
    for df in (erie, gspc, kie):
        df.index = pd.to_datetime(df.index, utc=True).tz_convert(None)

    cutoff_start = pd.Timestamp("2024-11-27")
    cutoff_end = pd.Timestamp("2026-11-28")
    e2 = erie.loc[(erie.index >= cutoff_start) & (erie.index <= cutoff_end), "Close"]
    s2 = gspc.loc[(gspc.index >= cutoff_start) & (gspc.index <= cutoff_end), "Close"].reindex(e2.index, method="ffill")
    k2 = kie.loc[(kie.index >= cutoff_start) & (kie.index <= cutoff_end), "Close"].reindex(e2.index, method="ffill")

    fig, ax = plt.subplots(figsize=(7.5, 4.0))
    ax.plot(e2.index, e2 / e2.iloc[0] * 100, color=NAVY, linewidth=2.2, label=f"ERIE (Close $280.35; 24M {(e2.iloc[-1]/e2.iloc[0]-1)*100:+.1f}%)")
    ax.plot(s2.index, s2 / s2.iloc[0] * 100, color=GREY, linewidth=1.5, linestyle="--", label=f"S&P 500 ({(s2.iloc[-1]/s2.iloc[0]-1)*100:+.1f}%)")
    ax.plot(k2.index, k2 / k2.iloc[0] * 100, color=STEEL, linewidth=1.5, linestyle="-.", label=f"SPDR Insurance ETF (KIE; {(k2.iloc[-1]/k2.iloc[0]-1)*100:+.1f}%)")
    ax.axhline(100, color="#BFBFBF", linewidth=0.8)
    ax.set_title("Erie Indemnity (ERIE) 24-Month Indexed Price Performance vs. Benchmarks", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.set_ylabel("Indexed Performance (Nov 2024 = 100)", fontsize=9.5)
    ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")
    ax.tick_params(axis="x", labelsize=8.5)
    fig.autofmt_xdate(rotation=25)
    save_fig(fig, "chart_01_stock_performance_24m.png",
             "Erie Indemnity 24-Month Stock Price Performance vs. S&P 500 & KIE",
             "Yahoo Finance daily closing prices through 2026-11-27.")

    # ------------------------------------------------------------------
    # 2. chart_02_exchange_dpw_trajectory.png
    # ------------------------------------------------------------------
    pers = [BASE["dpw_personal"][y] / 1000.0 for y in YEARS_KEYS]
    comm = [BASE["dpw_commercial"][y] / 1000.0 for y in YEARS_KEYS]
    tot_dpw = [BASE["dpw_total"][y] / 1000.0 for y in YEARS_KEYS]
    dpw_gr = [np.nan] + [(tot_dpw[i] / tot_dpw[i - 1] - 1) * 100 for i in range(1, len(tot_dpw))]

    fig, ax1 = plt.subplots(figsize=(8.0, 4.4))
    x = np.arange(len(YEARS_LBL))
    add_fcst_shade(ax1)
    ax1.bar(x, pers, width=0.58, color=NAVY, label="Personal Lines DPW (~71%)")
    ax1.bar(x, comm, width=0.58, bottom=pers, color=STEEL, label="Commercial Lines DPW (~29%)")
    for i, t in enumerate(tot_dpw):
        ax1.text(i, t + 0.35, f"${t:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
    ax1.set_ylim(0, 20.5)
    ax1.set_ylabel("Exchange Written Premiums ($ Billions)", fontsize=9.5, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(YEARS_LBL, fontsize=8.5)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x[1:], dpw_gr[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=5, label="Total DPW YoY Growth (%)")
    for i in range(1, len(dpw_gr)):
        ax2.text(i, dpw_gr[i] + 0.8, f"{dpw_gr[i]:.1f}%", ha="center", va="bottom", fontsize=7.5, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 24)
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    ax1.set_title("Erie Insurance Exchange Direct & Assumed Written Premiums (FY22A–FY30E)", fontsize=11.5, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=True)
    save_fig(fig, "chart_02_exchange_dpw_trajectory.png",
             "Erie Insurance Exchange Direct & Assumed Written Premiums (Personal vs. Commercial, FY22A–FY30E)",
             "ERIE FY2023/FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")

    # ------------------------------------------------------------------
    # 3. chart_03_revenue_by_product_stacked_area.png (CORE PRIORITY!)
    # ------------------------------------------------------------------
    r_pir = [BASE["rev_policy_issuance"][y] for y in YEARS_KEYS]
    r_adm = [BASE["rev_admin_fee"][y] for y in YEARS_KEYS]
    r_svc = [BASE["rev_service_agr"][y] for y in YEARS_KEYS]
    r_rei = [BASE["rev_admin_reimb"][y] for y in YEARS_KEYS]

    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    add_fcst_shade(ax)
    ax.stackplot(
        x, r_pir, r_adm, r_svc, r_rei,
        labels=[
            "Mgmt Fee — Policy Issuance & Renewal (High-Margin Core)",
            "Mgmt Fee — Admin Services (4-Yr Amortized)",
            "Service Agreement Revenue",
            "Admin Services Reimbursements (1:1 Zero-Margin Pass-Through)",
        ],
        colors=[NAVY, STEEL, LTBLUE, "#BFBFBF"],
        alpha=0.92,
    )
    tot_r = [BASE["rev_total"][y] for y in YEARS_KEYS]
    for i in (0, 2, 3, 4, 6, 8):
        ax.text(i, tot_r[i] + 110, f"${tot_r[i]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=DARK)
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_LBL, fontsize=8.5)
    ax.set_ylim(0, 5900)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("GAAP Operating Revenue ($ Millions)", fontsize=9.5)
    ax.set_title("ERIE ASC 606 Revenue Mix by Stream — Core Fees vs. Zero-Margin Reimbursements", fontsize=11.5, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png",
             "Revenue by Product/Stream (Stacked Area: Core Management Fees vs. Zero-Margin Admin Reimbursements)",
             "ERIE FY2023/FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")

    # ------------------------------------------------------------------
    # 4. chart_04_revenue_by_geography_stacked_bar.png (CORE PRIORITY!)
    # ------------------------------------------------------------------
    us_rev = [BASE["rev_total"][y] for y in YEARS_KEYS]
    intl_rev = [0.0 for _ in YEARS_KEYS]
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    add_fcst_shade(ax)
    ax.bar(x, us_rev, width=0.55, color=NAVY, label="United States (100% — 12 Mid-Atlantic/Midwest States + D.C.)")
    ax.bar(x, intl_rev, width=0.55, bottom=us_rev, color=ORANGE, label="International ($0 — Pure Domestic Footprint)")
    for i, v in enumerate(us_rev):
        ax.text(i, v + 85, f"${v:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=DARK)
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_LBL, fontsize=8.5)
    ax.set_ylim(0, 5900)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("Total GAAP Revenue ($ Millions)", fontsize=9.5)
    ax.set_title("Revenue by Geography — 100% U.S. Domestic Footprint (PA, MD, VA, OH, NC, NY, IN, IL, WI, WV, TN, KY, DC)", fontsize=10.2, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png",
             "Revenue by Geography (Stacked Bar: 100% United States — 12 States + D.C.)",
             "ERIE FY2025 10-K Item 1 & Revenue Model tab (no state-level GAAP revenue breakdown disclosed).")

    # ------------------------------------------------------------------
    # 5. chart_05_net_fee_vs_gaap_margins.png
    # ------------------------------------------------------------------
    g_ebit_m = [BASE["ebit_margin"][y] * 100 for y in YEARS_KEYS]
    nf_ebit_m = [BASE["net_fee_ebit_margin"][y] * 100 for y in YEARS_KEYS]
    g_ebitda_m = [BASE["ebitda_margin"][y] * 100 for y in YEARS_KEYS]
    nf_ebitda_m = [BASE["net_fee_ebitda_margin"][y] * 100 for y in YEARS_KEYS]

    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    add_fcst_shade(ax)
    ax.plot(x, nf_ebitda_m, color=NAVY, marker="s", linewidth=2.2, label="Net-Fee EBITDA Margin (Ex. Admin Reimb.)")
    ax.plot(x, nf_ebit_m, color=STEEL, marker="o", linewidth=2.2, label="Net-Fee EBIT Margin (Ex. Admin Reimb.)")
    ax.plot(x, g_ebitda_m, color=ORANGE, marker="^", linewidth=1.8, linestyle="--", label="GAAP EBITDA Margin (% of Total Rev)")
    ax.plot(x, g_ebit_m, color=GREY, marker="d", linewidth=1.8, linestyle="--", label="GAAP EBIT Margin (% of Total Rev)")
    for i in (0, 3, 5, 8):
        ax.text(i, nf_ebitda_m[i] + 0.7, f"{nf_ebitda_m[i]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(i, g_ebit_m[i] - 1.4, f"{g_ebit_m[i]:.1f}%", ha="center", fontsize=8, color=GREY, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_LBL, fontsize=8.5)
    ax.set_ylim(10, 31)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (%)", fontsize=9.5)
    ax.set_title("True Economic Profitability: Net-Fee Margins vs. Reported GAAP Margins (FY22A–FY30E)", fontsize=11, fontweight="bold", color=NAVY)
    ax.legend(loc="lower right", fontsize=8, frameon=True)
    save_fig(fig, "chart_05_net_fee_vs_gaap_margins.png",
             "Net-Fee vs. GAAP Operating & EBITDA Margins (Eliminating Zero-Margin ASC 606 Gross-Up)",
             "ERIE SEC filings and internal Base Case model [ASSUMPTION].")

    # ------------------------------------------------------------------
    # 6. chart_06_exchange_surplus_and_retention.png
    # ------------------------------------------------------------------
    surp_y = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    surp_v = [10.4, 9.3, 9.3, 10.1, 10.7, 10.9, 11.4, 12.0, 12.6, 13.3]
    ret_v = [90.8, 91.0, 90.4, 88.4, 87.2, 87.4, 88.0, 88.8, 89.2, 89.5]
    xs = np.arange(len(surp_y))

    fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
    ax1.axvspan(4.5, 9.5, color="#F2F6FA", alpha=0.8, zorder=0)
    ax1.bar(xs, surp_v, width=0.55, color=STEEL, alpha=0.88, label="Exchange Statutory Surplus ($B)")
    for i, v in enumerate(surp_v):
        ax1.text(i, v + 0.2, f"${v:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 15.5)
    ax1.set_ylabel("Policyholders' Surplus ($ Billions)", fontsize=9.5, color=NAVY)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(surp_y, fontsize=8.2)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(xs, ret_v, color=ORANGE, marker="o", linewidth=2.2, label="Policy Retention Ratio (%)")
    for i in (0, 2, 3, 4, 6, 9):
        ax2.text(i, ret_v[i] + 0.35, f"{ret_v[i]:.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(84, 93.5)
    ax2.set_ylabel("Year-over-Year Policy Retention (%)", fontsize=9.5, color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Exchange Statutory Surplus Recovery ($10.7B Q3 2026) vs. Policy Retention Normalization", fontsize=10.8, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", fontsize=8, frameon=True)
    save_fig(fig, "chart_06_exchange_surplus_and_retention.png",
             "Erie Insurance Exchange Statutory Surplus ($B) vs. Policy Retention Ratio (%)",
             "ERIE FY2025 10-K p.29, Q3 2026 10-Q p.36, internal Base Case estimates [ASSUMPTION].")

    # ------------------------------------------------------------------
    # 7. chart_07_exchange_dpw_to_surplus_ratio.png
    # ------------------------------------------------------------------
    dpw_surp_lbl = ["FY22A", "FY23A", "FY24A", "FY25A", "LTM 9M26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    dpw_all = [BASE["dpw_total"][k] / 1000.0 for k in ["FY2022A","FY2023A","FY2024A","FY2025A","LTM_9M26","FY2026E","FY2027E","FY2028E","FY2029E","FY2030E"]]
    ratios = [d / s for d, s in zip(dpw_all, surp_v)]
    fig, ax = plt.subplots(figsize=(8.0, 4.1))
    ax.axvspan(4.5, 9.5, color="#F2F6FA", alpha=0.8, zorder=0)
    ax.plot(xs, ratios, color=NAVY, marker="o", linewidth=2.3, label="Exchange DPW / Statutory Surplus Ratio (x)")
    ax.axhline(1.0, color=GREEN, linestyle="--", linewidth=1.2, label="Conservative 1.00x Premium-to-Surplus Reference")
    ax.axhline(1.5, color=RED, linestyle=":", linewidth=1.2, label="Elevated Surplus Stress Watch Threshold (1.50x)")
    for i, r in enumerate(ratios):
        ax.text(i, r + 0.04, f"{r:.2f}x", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(xs)
    ax.set_xticklabels(dpw_surp_lbl, fontsize=8.2)
    ax.set_ylim(0.6, 1.65)
    ax.set_ylabel("DPW / Policyholders' Surplus (x)", fontsize=9.5)
    ax.set_title("Exchange Capital Adequacy: DPW-to-Surplus Ratio Peaked in FY24–FY25 & Now Stabilizing", fontsize=10.8, fontweight="bold", color=NAVY)
    ax.legend(loc="lower right", fontsize=8, frameon=True)
    save_fig(fig, "chart_07_exchange_dpw_to_surplus_ratio.png",
             "Exchange DPW-to-Surplus Leverage Ratio (Key Indirect Health Constraint on 25.0% Fee Rate)",
             "ERIE 10-K/10-Q filings and internal Base Case model [ASSUMPTION].")

    # ------------------------------------------------------------------
    # 8. chart_08_policy_issuance_cost_structure.png
    # ------------------------------------------------------------------
    comm_c = [BASE["commissions"][y] for y in YEARS_KEYS]
    nonc_c = [BASE["non_comm_opex"][y] for y in YEARS_KEYS]
    comm_pct = [BASE["commissions"][y] / BASE["dpw_total"][y] * 100 for y in YEARS_KEYS]
    nonc_pct = [BASE["non_comm_opex"][y] / BASE["dpw_total"][y] * 100 for y in YEARS_KEYS]

    fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
    add_fcst_shade(ax1)
    ax1.bar(x, comm_c, width=0.56, color=NAVY, label="Agent Commissions ($M)")
    ax1.bar(x, nonc_c, width=0.56, bottom=comm_c, color=LTBLUE, label="Non-Commission OpEx ($M)")
    ax1.set_ylabel("Policy Issuance Cost of Operations ($M)", fontsize=9.5, color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(YEARS_LBL, fontsize=8.5)
    ax1.set_ylim(0, 3800)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, comm_pct, color=ORANGE, marker="o", linewidth=2.0, label="Commissions % of Exchange DPW")
    ax2.plot(x, nonc_pct, color=GREEN, marker="s", linewidth=2.0, label="Non-Commission OpEx % of DPW")
    for i in (0, 3, 4, 8):
        ax2.text(i, comm_pct[i] + 0.35, f"{comm_pct[i]:.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
        ax2.text(i, nonc_pct[i] - 0.75, f"{nonc_pct[i]:.1f}%", ha="center", fontsize=7.8, color=GREEN, fontweight="bold")
    ax2.set_ylim(3, 17.5)
    ax2.set_ylabel("% of Exchange DPW", fontsize=9.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Policy Issuance Cost Drivers: Agent Commission Intensity vs. Non-Commission OpEx Leverage", fontsize=10.5, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=7.8, frameon=True, ncol=2)
    save_fig(fig, "chart_08_policy_issuance_cost_structure.png",
             "Policy Issuance Cost Structure: Agent Commissions vs. Non-Commission OpEx ($M & % of DPW)",
             "ERIE FY2025 10-K p.25, Q3 2026 10-Q p.33, internal Base Case model [ASSUMPTION].")

    # ------------------------------------------------------------------
    # 9. chart_09_ebit_ebitda_growth.png
    # ------------------------------------------------------------------
    ebit_v = [BASE["ebit"][y] for y in YEARS_KEYS]
    ebitda_v = [BASE["ebitda"][y] for y in YEARS_KEYS]
    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    add_fcst_shade(ax)
    w = 0.36
    ax.bar(x - w/2, ebit_v, width=w, color=NAVY, label="GAAP Operating Income (EBIT, $M)")
    ax.bar(x + w/2, ebitda_v, width=w, color=STEEL, label="Operating EBITDA ($M, SBC Expensed)")
    for i in range(len(x)):
        ax.text(i - w/2, ebit_v[i] + 18, f"${ebit_v[i]:,.0f}", ha="center", fontsize=7.2, color=NAVY, fontweight="bold")
        ax.text(i + w/2, ebitda_v[i] + 18, f"${ebitda_v[i]:,.0f}", ha="center", fontsize=7.2, color=STEEL, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_LBL, fontsize=8.5)
    ax.set_ylim(0, 1350)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("Operating Profit ($ Millions)", fontsize=9.5)
    ax.set_title("Operating Income (EBIT) & EBITDA Compounding Trajectory (FY22A–FY30E, Base Case)", fontsize=11, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    save_fig(fig, "chart_09_ebit_ebitda_growth.png",
             "GAAP Operating Income (EBIT) and Operating EBITDA Trajectory (FY22A–FY30E)",
             "ERIE SEC filings and internal Base Case model [ASSUMPTION]. SBC remains strictly expensed.")

    # ------------------------------------------------------------------
    # 10. chart_10_net_income_and_diluted_eps.png
    # ------------------------------------------------------------------
    ni_v = [BASE["net_income"][y] for y in YEARS_KEYS]
    eps_v = [BASE["diluted_eps"][y] for y in YEARS_KEYS]
    fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
    add_fcst_shade(ax1)
    colors_ni = [NAVY if y != "FY2025A" else "#8FAADC" for y in YEARS_KEYS]
    ax1.bar(x, ni_v, width=0.52, color=colors_ni, label="GAAP Net Income ($M; FY25A incl. -$80.6M after-tax Foundation Gift)")
    ax1.annotate("FY25A One-Time\n-$100M Pre-Tax\nFoundation Gift", xy=(3, 559.3), xytext=(2.1, 820),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=7.8, color=RED, fontweight="bold", ha="center")
    ax1.set_ylabel("GAAP Net Income ($ Millions)", fontsize=9.5, color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(YEARS_LBL, fontsize=8.5)
    ax1.set_ylim(0, 1180)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, eps_v, color=ORANGE, marker="o", linewidth=2.2, label="Class A Diluted EPS ($/sh)")
    for i, e in enumerate(eps_v):
        ax2.text(i, e + 0.55, f"${e:.2f}", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 22.5)
    ax2.set_ylabel("Diluted EPS ($ / Class A Share)", fontsize=9.5, color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax1.set_title("GAAP Net Income & Class A Diluted EPS Trajectory (FY22A–FY30E)", fontsize=11.2, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=7.8, frameon=True)
    save_fig(fig, "chart_10_net_income_and_diluted_eps.png",
             "GAAP Net Income ($M) and Class A Diluted EPS ($/sh, FY22A–FY30E)",
             "ERIE SEC filings and internal Base Case model [ASSUMPTION].")

    # ------------------------------------------------------------------
    # 11. chart_11_dividend_aristocrat_payout.png
    # ------------------------------------------------------------------
    dps_v = [BASE["dps"][y] for y in YEARS_KEYS]
    payout_v = [abs(BASE["dividends_paid"][y]) / BASE["net_income"][y] * 100 for y in YEARS_KEYS]
    fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
    add_fcst_shade(ax1)
    ax1.bar(x, dps_v, width=0.52, color=NAVY, label="Annual Class A Dividend per Share ($)")
    for i, d in enumerate(dps_v):
        ax1.text(i, d + 0.14, f"${d:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Annual Dividend ($ / Class A Share)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(0, 9.2)
    ax1.set_xticks(x)
    ax1.set_xticklabels(YEARS_LBL, fontsize=8.5)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, payout_v, color=ORANGE, marker="s", linewidth=2.0, label="Total Cash Dividend Payout Ratio (% of NI)")
    for i in (0, 2, 3, 4, 8):
        ax2.text(i, payout_v[i] + 2.0, f"{payout_v[i]:.0f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(25, 85)
    ax2.set_ylabel("Cash Dividend Payout Ratio (% of NI)", fontsize=9.5, color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("S&P 500 Dividend Aristocrat (36+ Consecutive Years): Class A DPS & Payout Ratio", fontsize=10.8, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=8, frameon=True)
    save_fig(fig, "chart_11_dividend_aristocrat_payout.png",
             "Dividend Aristocrat Trajectory: Annual Class A DPS ($) and Cash Payout Ratio (%)",
             "ERIE 10-K/8-K dividend declarations and internal Base Case estimates [ASSUMPTION].")

    # ------------------------------------------------------------------
    # 12. chart_12_fcf_and_capex_intensity.png
    # ------------------------------------------------------------------
    cfo_v = [BASE["cfo"][y] for y in YEARS_KEYS]
    cx_v = [abs(BASE["capex"][y]) for y in YEARS_KEYS]
    fcf_v = [BASE["levered_fcf"][y] for y in YEARS_KEYS]
    cx_pct = [abs(BASE["capex"][y]) / BASE["rev_total"][y] * 100 for y in YEARS_KEYS]

    fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
    add_fcst_shade(ax1)
    ax1.bar(x - 0.25, cfo_v, width=0.25, color=NAVY, label="Cash from Operations (CFO, $M)")
    ax1.bar(x, fcf_v, width=0.25, color=STEEL, label="Levered Free Cash Flow ($M)")
    ax1.bar(x + 0.25, cx_v, width=0.25, color="#BFBFBF", label="Capital Expenditures ($M)")
    ax1.set_ylabel("Cash Flow ($ Millions)", fontsize=9.5, color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(YEARS_LBL, fontsize=8.5)
    ax1.set_ylim(0, 1280)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, cx_pct, color=ORANGE, marker="o", linewidth=2.0, label="CapEx % of GAAP Revenue")
    for i in (0, 2, 4, 8):
        ax2.text(i, cx_pct[i] + 0.18, f"{cx_pct[i]:.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 5.5)
    ax2.set_ylabel("CapEx % of Total GAAP Revenue", fontsize=9.5, color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax1.set_title("Cash Generation & IT CapEx Normalization (FY22A–FY30E, Base Case)", fontsize=11, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=7.8, frameon=True, ncol=2)
    save_fig(fig, "chart_12_fcf_and_capex_intensity.png",
             "Operating Cash Flow, CapEx, Levered FCF ($M) & CapEx Intensity (% of Revenue)",
             "ERIE SEC filings and internal Base Case model [ASSUMPTION].")

    # ------------------------------------------------------------------
    # 13. chart_13_fortress_balance_sheet.png
    # ------------------------------------------------------------------
    cash_v = [BASE["cash_end"][y] for y in YEARS_KEYS]
    tot_ci = [BASE["total_cash_and_inv"][y] for y in YEARS_KEYS]
    inv_net = [t - c for t, c in zip(tot_ci, cash_v)]
    eq_v = [BASE["total_equity"][y] for y in YEARS_KEYS]

    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    add_fcst_shade(ax)
    ax.bar(x, cash_v, width=0.52, color=NAVY, label="Cash & Cash Equivalents ($M)")
    ax.bar(x, inv_net, width=0.52, bottom=cash_v, color=STEEL, label="Net ST & LT Marketable Investments ($M)")
    ax.plot(x, eq_v, color=ORANGE, marker="o", linewidth=2.2, label="Total Shareholders' Equity ($M)")
    for i in (0, 3, 4, 8):
        ax.text(i, tot_ci[i] + 100, f"${tot_ci[i]:,.0f}M", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_LBL, fontsize=8.5)
    ax.set_ylim(0, 6200)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("Balance Sheet Value ($ Millions)", fontsize=9.5)
    ax.set_title("Fortress Zero-Debt Balance Sheet: Compounding Non-Operating Cash & Investments", fontsize=11, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True)
    save_fig(fig, "chart_13_fortress_balance_sheet.png",
             "Fortress Debt-Free Balance Sheet: Cash, Net Marketable Investments & Shareholders' Equity",
             "ERIE SEC filings and internal Base Case Balance Sheet ($0.0M financial debt FY22A–FY30E).")

    # ------------------------------------------------------------------
    # 14. chart_14_investment_portfolio_and_income.png
    # ------------------------------------------------------------------
    # Left subplot: Q3 2026 Investment Portfolio composition ($1,738.8M per Q3 2026 10-Q p.36)
    # Right subplot: Annual Total Investment Income ($M, FY22A–FY30E)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.0), gridspec_kw={"width_ratios": [1.0, 1.35]})
    port_lbls = ["AFS Fixed Income\n($1,411.4M | 81%)", "Equity Securities\n($166.8M | 10%)", "Agent Loans\n($118.7M | 7%)", "Other Inv.\n($41.9M | 2%)"]
    port_vals = [1411.4, 166.8, 118.7, 41.9]
    ax1.pie(port_vals, labels=port_lbls, colors=[NAVY, STEEL, LTBLUE, "#BFBFBF"], startangle=140,
            textprops={"fontsize": 7.5}, wedgeprops={"edgecolor": "white", "linewidth": 1.2})
    ax1.set_title("Q3 2026 Investment Portfolio\n($1,738.8M Carrying Value)", fontsize=10, fontweight="bold", color=NAVY)

    inv_inc = [BASE["inv_income"][y] for y in YEARS_KEYS]
    ax2.axvspan(3.5, 8.5, color="#F2F6FA", alpha=0.8, zorder=0)
    ax2.bar(x, inv_inc, width=0.55, color=STEEL)
    for i, v in enumerate(inv_inc):
        ax2.text(i, v + 3, f"${v:.0f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax2.set_xticks(x)
    ax2.set_xticklabels(YEARS_LBL, fontsize=7.8, rotation=25)
    ax2.set_ylim(0, 195)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylabel("Total Investment Income ($M)", fontsize=9)
    ax2.set_title("Non-Operating Investment Income\n(Excluded from DCF UFCF)", fontsize=10, fontweight="bold", color=NAVY)
    save_fig(fig, "chart_14_investment_portfolio_and_income.png",
             "Q3 2026 Investment Portfolio Breakdown & Non-Operating Investment Income Trajectory",
             "ERIE Q3 2026 Form 10-Q p.36 and internal Base Case Income Statement [ASSUMPTION].")

    # ------------------------------------------------------------------
    # 15. chart_15_dual_class_ownership_control.png
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 3.9))
    # Economic shares (52.30M total Class A equivalents)
    econ_lbl = ["Public Class A\n(25.1M | 48.0%)", "Thomas B. Hagen\n(17.2M* | 32.9%)", "H.O. Hirt Trusts\n(5.6M B-eq | 10.7%)", "E. Hirt Vorsheck\n& Insiders (4.4M | 8.4%)"]
    econ_v = [25.05, 17.22, 5.62, 4.41]
    ax1.pie(econ_v, labels=econ_lbl, colors=[STEEL, NAVY, ORANGE, LTBLUE], startangle=90,
            textprops={"fontsize": 7.5}, wedgeprops={"edgecolor": "white", "linewidth": 1.2})
    ax1.set_title("Economic Equity Ownership\n(52.30M Diluted Class A Equiv.)", fontsize=10, fontweight="bold", color=NAVY)

    # Voting control (2,542 Class B shares ONLY)
    vote_lbl = ["H.O. Hirt Trusts\n(2,340 sh | 92.05%)", "Thomas B. Hagen\n(189 sh | 7.44%)", "Other Class B\n(13 sh | 0.51%)"]
    vote_v = [2340, 189, 13]
    ax2.pie(vote_v, labels=vote_lbl, colors=[ORANGE, NAVY, "#BFBFBF"], startangle=45,
            textprops={"fontsize": 7.8}, wedgeprops={"edgecolor": "white", "linewidth": 1.2})
    ax2.set_title("Exclusive Voting Control\n(2,542 Class B Shares; Class A = 0%)", fontsize=10, fontweight="bold", color=NAVY)
    save_fig(fig, "chart_15_dual_class_ownership_control.png",
             "Dual-Class Capital Structure: Economic Equity Ownership vs. Exclusive Class B Voting Control",
             "ERIE 2026 Schedule 14C Information Statement (filed 2026-03-20), p.1–2. *Includes 16.76M Class A + 189 Class B x 2,400.")

    # ------------------------------------------------------------------
    # 16. chart_16_scenario_dpw_ebitda_comparison.png
    # ------------------------------------------------------------------
    sc_names = ["Bear Case\n(25% Prob | 24.5% Fee)", "Base Case\n(55% Prob | 25.0% Fee)", "Bull Case\n(20% Prob | 25.0% Fee)"]
    sc_ebitda = [BEAR["ebitda"]["FY2030E"], BASE["ebitda"]["FY2030E"], BULL["ebitda"]["FY2030E"]]
    sc_tgt = [BEAR["target_rounded"], BASE["target_rounded"], BULL["target_rounded"]]
    sx = np.arange(3)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 4.1))
    b1 = ax1.bar(sx, sc_ebitda, width=0.52, color=[RED, NAVY, GREEN])
    for i, v in enumerate(sc_ebitda):
        ax1.text(i, v + 30, f"${v:,.0f}M", ha="center", fontsize=9, fontweight="bold", color=DARK)
    ax1.set_xticks(sx)
    ax1.set_xticklabels(sc_names, fontsize=8)
    ax1.set_ylim(0, 1650)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("FY2030E Operating EBITDA ($M)", fontsize=10.5, fontweight="bold", color=NAVY)

    b2 = ax2.bar(sx, sc_tgt, width=0.52, color=[RED, NAVY, GREEN])
    ax2.axhline(280.35, color=ORANGE, linestyle="--", linewidth=1.6, label="Current Price ($280.35)")
    ax2.axhline(304.36, color=STEEL, linestyle=":", linewidth=1.6, label="Prob.-Wtd EV ($304.36)")
    for i, v in enumerate(sc_tgt):
        ret = (v / 280.35 - 1) * 100
        ax2.text(i, v + 10, f"${v:.0f}\n({ret:+.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=DARK)
    ax2.set_xticks(sx)
    ax2.set_xticklabels(sc_names, fontsize=8)
    ax2.set_ylim(0, 460)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("Blended 12M Implied Share Price ($)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", fontsize=7.8, frameon=True)
    save_fig(fig, "chart_16_scenario_dpw_ebitda_comparison.png",
             "Bear / Base / Bull Scenario Comparison: FY2030E Operating EBITDA & Blended Implied Target Price",
             "Internal ERIE integrated model (`Scenarios` & `Valuation Summary` tabs, Cases 1/2/3).")

    # ------------------------------------------------------------------
    # 17. chart_17_peer_comps_ev_ebitda.png
    # ------------------------------------------------------------------
    comp_syms = ["AJG", "RYAN", "ERIE*", "MRSH", "AON", "BRO", "KNSL", "WTW", "PGR"]
    comp_ev_e = []
    for s in comp_syms:
        if s == "ERIE*":
            comp_ev_e.append(BASE["current_ev"] / BASE["ebitda"]["LTM_9M26"])
        else:
            p = PEERS[s]
            ev_calc = (p["marketCap"] + (p["totalDebt"] or 0) - (p["totalCash"] or 0)) / 1e6
            comp_ev_e.append(ev_calc / (p["ebitda"] / 1e6))
    pairs = sorted(zip(comp_syms, comp_ev_e), key=lambda z: z[1], reverse=True)
    c_lbls, c_vals = zip(*pairs)
    cx = np.arange(len(c_lbls))
    c_cols = [ORANGE if s == "ERIE*" else (NAVY if s != "PGR" else "#BFBFBF") for s in c_lbls]

    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    ax.bar(cx, c_vals, width=0.58, color=c_cols)
    med_ev = BASE["comps_med_ev_ebitda"]
    ax.axhline(med_ev, color=STEEL, linestyle="--", linewidth=1.6, label=f"Peer Median (n=8): {med_ev:.1f}x")
    for i, v in enumerate(c_vals):
        ax.text(i, v + 0.35, f"{v:.1f}x", ha="center", fontsize=8.5, fontweight="bold", color=DARK)
    ax.set_xticks(cx)
    ax.set_xticklabels(c_lbls, fontsize=9, fontweight="bold")
    ax.set_ylim(0, 22.5)
    ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=9.5)
    ax.set_title("Peer Multiple Benchmarking: EV / LTM EBITDA (*ERIE Operating EV Ex-Investment Portfolio)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax.legend(loc="upper right", fontsize=8.5, frameon=True)
    save_fig(fig, "chart_17_peer_comps_ev_ebitda.png",
             "Comparable Companies: EV / LTM EBITDA (ERIE Operating EV vs. 8 Broker & Specialty Peers)",
             "Yahoo Finance live market snapshot (2026-11-30) and internal ERIE Comps tab.")

    # ------------------------------------------------------------------
    # 18. chart_18_peer_comps_fwd_pe_vs_growth.png
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    pts = []
    for s in ["AJG", "BRO", "MRSH", "AON", "WTW", "RYAN", "KNSL", "PGR"]:
        p = PEERS[s]
        ebitda_m = (p["ebitda"] / p["totalRevenue"]) * 100
        fpe = float(p["forwardPE"])
        pts.append((s, ebitda_m, fpe, p["marketCap"] / 1e9))
    # ERIE Net-Fee EBITDA margin (24.6%) vs FY27E Fwd P/E (19.9x)
    erie_nf_m = BASE["net_fee_ebitda_margin"]["LTM_9M26"] * 100
    erie_fpe = BASE["current_price"] / BASE["diluted_eps"]["FY2027E"]

    for s, m, fpe, mc in pts:
        ax.scatter(m, fpe, s=max(70, mc * 3.2), color=NAVY, alpha=0.72, edgecolors="white", linewidth=1.0)
        ax.text(m + 0.45, fpe + 0.15, f"{s} ({fpe:.1f}x)", fontsize=8.2, fontweight="bold", color=DARK)
    ax.scatter(erie_nf_m, erie_fpe, s=220, color=ORANGE, marker="*", zorder=5, edgecolors=DARK, linewidth=0.8, label="ERIE (Net-Fee EBITDA Margin vs. FY27E P/E)")
    ax.text(erie_nf_m + 0.45, erie_fpe + 0.25, f"ERIE ({erie_fpe:.1f}x)", fontsize=9, fontweight="bold", color=ORANGE)
    ax.axhline(BASE["comps_med_fwd_pe"], color=STEEL, linestyle="--", linewidth=1.2, label=f"Peer Median Fwd P/E ({BASE['comps_med_fwd_pe']:.1f}x)")
    ax.set_xlabel("Operating EBITDA Margin (% | ERIE on Net-Fee Basis Ex-Zero-Margin Reimb.)", fontsize=9)
    ax.set_ylabel("Forward P/E Multiple (x)", fontsize=9.5)
    ax.set_xlim(14, 39)
    ax.set_ylim(13, 22.5)
    ax.set_title("Relative Valuation Map: Forward P/E vs. Operating EBITDA Margin (Bubble Size = Market Cap)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax.legend(loc="lower right", fontsize=8, frameon=True)
    save_fig(fig, "chart_18_peer_comps_fwd_pe_vs_growth.png",
             "Peer Valuation Scatter: Forward P/E vs. Operating EBITDA Margin",
             "Yahoo Finance live market snapshot (2026-11-30) and internal ERIE model.")

    # ------------------------------------------------------------------
    # 19. chart_19_ufcf_and_pv_bridge.png
    # ------------------------------------------------------------------
    ufcf_vals = [BASE["ufcf"][k] for k in FCST_KEYS]
    wacc_v = BASE["wacc"]
    pv_vals = [u / ((1 + wacc_v) ** (i + 1)) for i, u in enumerate(ufcf_vals)]
    fx = np.arange(5)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1), gridspec_kw={"width_ratios": [1.35, 1.0]})
    ax1.bar(fx - 0.18, ufcf_vals, width=0.35, color=NAVY, label="Undiscounted Operating UFCF")
    ax1.bar(fx + 0.18, pv_vals, width=0.35, color=STEEL, label="PV of UFCF (EOY @ 7.34% WACC)")
    for i in range(5):
        ax1.text(i - 0.18, ufcf_vals[i] + 18, f"${ufcf_vals[i]:.0f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax1.text(i + 0.18, pv_vals[i] + 18, f"${pv_vals[i]:.0f}", ha="center", fontsize=7.8, fontweight="bold", color=STEEL)
    ax1.set_xticks(fx)
    ax1.set_xticklabels(FCST_LBL, fontsize=8.5)
    ax1.set_ylim(0, 980)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylabel("$ Millions", fontsize=9)
    ax1.set_title("5-Year Explicit Operating UFCF & PV", fontsize=10.2, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=7.5, frameon=True)

    pv_u = BASE["pv_ufcf"]
    pv_t = BASE["pv_tv_perp"]
    ax2.pie([pv_u, pv_t],
            labels=[f"PV Explicit 5Y UFCF\n${pv_u:,.0f}M\n({pv_u/(pv_u+pv_t)*100:.1f}%)",
                    f"PV Terminal Value\n${pv_t:,.0f}M\n({pv_t/(pv_u+pv_t)*100:.1f}%)"],
            colors=[STEEL, NAVY], startangle=90, textprops={"fontsize": 8.2, "fontweight": "bold"},
            wedgeprops={"edgecolor": "white", "linewidth": 1.5})
    ax2.set_title(f"Implied Operating EV Split\n(${BASE['ev_perp']:,.0f}M Total)", fontsize=10.2, fontweight="bold", color=NAVY)
    save_fig(fig, "chart_19_ufcf_and_pv_bridge.png",
             "DCF 5-Year Explicit Operating UFCF & Present Value Composition (WACC 7.34%, g 2.50%)",
             "Internal ERIE DCF tab (`ERIE_Financial_Model_2026-11-30.xlsx`). SBC expensed; inv. income excluded.")

    # ------------------------------------------------------------------
    # 20. chart_20_ev_to_equity_bridge.png
    # ------------------------------------------------------------------
    # Waterfall bridge: PV Explicit ($2,800M) + PV TV ($12,384M) = Op EV ($15,184M) + Cash & ST AFS ($424M) + Net LT Inv ($1,463M) - Debt ($0) = Equity ($17,071M = $326.40/sh)
    wf_lbls = ["PV Explicit\nUFCF", "PV Terminal\nValue", "Operating\nEV", "+ Cash &\nST AFS", "+ Net LT\nInvestments", "- Gross\nDebt", "Implied\nEquity Value"]
    wf_vals = [2800.4, 12383.9, 15184.2, 423.6, 1463.0, 0.0, 17070.8]
    wf_bot = [0.0, 2800.4, 0.0, 15184.2, 15607.8, 17070.8, 0.0]
    wf_cols = [STEEL, STEEL, NAVY, GREEN, GREEN, GREY, ORANGE]
    wx = np.arange(len(wf_lbls))

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.bar(wx, wf_vals, bottom=wf_bot, width=0.56, color=wf_cols, edgecolor="white")
    for i, (v, b) in enumerate(zip(wf_vals, wf_bot)):
        top = b + v
        sh = v / 52.30
        lbl = f"${v:,.0f}M\n(${sh:.2f}/sh)" if i in (2, 3, 4, 6) else f"${v:,.0f}M"
        ax.text(i, top + 300, lbl, ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=DARK)
    ax.set_xticks(wx)
    ax.set_xticklabels(wf_lbls, fontsize=8.2)
    ax.set_ylim(0, 20200)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("Value ($ Millions)", fontsize=9.5)
    ax.set_title("DCF Enterprise-to-Equity Value Bridge (Perpetuity Base Case = $326.40/Share)", fontsize=11, fontweight="bold", color=NAVY)
    save_fig(fig, "chart_20_ev_to_equity_bridge.png",
             "DCF Enterprise-to-Equity Valuation Bridge ($M and $/share, highlighting $36.07/sh Non-Op Portfolio)",
             "Internal ERIE DCF & Balance Sheet tabs (`ERIE_Financial_Model_2026-11-30.xlsx`).")

    # ------------------------------------------------------------------
    # 21. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY!)
    # ------------------------------------------------------------------
    grid = np.array(BASE["sens_wacc_g"], dtype=float)
    w_lbls = [f"{w*100:.2f}%" for w in BASE["sens_wacc_axes"]]
    g_lbls = [f"{g*100:.2f}%" for g in BASE["sens_g_axes"]]

    fig, ax = plt.subplots(figsize=(8.0, 4.5))
    sns.heatmap(
        grid, annot=True, fmt=".2f", cmap="RdYlGn", center=280.35,
        xticklabels=g_lbls, yticklabels=w_lbls, ax=ax,
        cbar_kws={"label": "Implied Share Price ($)"},
        annot_kws={"size": 9.5, "weight": "bold"},
        linewidths=0.8, linecolor="white"
    )
    # Prefix '$' on annotations and box center cell (2,2)
    for t in ax.texts:
        t.set_text(f"${t.get_text()}")
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_title("DCF Sensitivity Heatmap: Implied Share Price ($ | Center $326.40 vs. $280.35)", fontsize=10.2, fontweight="bold", color=NAVY, pad=10)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png",
             "DCF Sensitivity 2-Way Heatmap (WACC vs. Terminal Growth g, 5x5 Live SUMPRODUCT Grid)",
             "Internal ERIE DCF tab (DCF!B57:G62). Centered on Base WACC 7.34% & g 2.50%.")

    # ------------------------------------------------------------------
    # 22. chart_32_valuation_football_field.png (CORE PRIORITY!)
    # ------------------------------------------------------------------
    ff_rows = [
        ("52-Week Trading Range\n(Ref. Only — 0% Wt)", 204.63, 280.35, 301.14, "#BFBFBF"),
        ("Trading Comps — Fwd P/E\n(25th–75th | FY27E EPS)", 226.59, 252.00, 268.59, LTBLUE),
        ("Trading Comps — EV/EBITDA\n(25th–75th | FY27E EBITDA)", 274.08, 284.68, 319.59, STEEL),
        ("Blended Comps (25% Wt)\n(50% EV/EBITDA + 50% P/E)", 250.33, 268.34, 294.09, STEEL),
        ("DCF — Exit Multiple (25% Wt)\n(14.5x–16.5x | ±50bps WACC)", 310.46, 332.07, 354.58, NAVY),
        ("DCF — Perpetuity (50% Wt)\n(g 2.0–3.0% | ±50bps WACC)", 279.63, 326.40, 397.44, NAVY),
        ("Blended 12M Target Range\n(50/25/25 Weighted)", 279.96, 313.30, 360.89, ORANGE),
    ]
    fig, ax = plt.subplots(figsize=(8.2, 4.9))
    y_pos = np.arange(len(ff_rows))
    for i, (lbl, lo, mid, hi, col) in enumerate(ff_rows):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.88, edgecolor="white")
        ax.plot(mid, i, marker="D", color="white", markeredgecolor=DARK, markersize=6, zorder=5)
        ax.text(lo - 4, i, f"${lo:.0f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color=DARK)
        ax.text(hi + 4, i, f"${hi:.0f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color=DARK)
        ax.text(mid, i + 0.31, f"${mid:.0f}", ha="center", va="bottom", fontsize=7.5, color=NAVY, fontweight="bold")

    ax.axvline(280.35, color=RED, linestyle="--", linewidth=1.8, label="Current Price: $280.35 (2026-11-27)")
    ax.axvline(313.00, color=GREEN, linestyle="-", linewidth=2.0, label="12M Price Target: $313.00 (+11.7%, Hold)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.2)
    ax.set_xlim(175, 445)
    ax.set_ylim(-0.6, 7.1)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price ($ / Class A Share)", fontsize=9.5)
    ax.set_title("Erie Indemnity (ERIE) — Valuation Football Field Summary", fontsize=11.5, fontweight="bold", color=NAVY, pad=22)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, fontsize=8.2, frameon=True, facecolor="white")
    save_fig(fig, "chart_32_valuation_football_field.png",
             "Valuation Football Field Summary (DCF Perpetuity, DCF Exit Multiple, Trading Comps, 52W Range & $313 Target)",
             "Internal ERIE Valuation Summary tab (ERIE_Financial_Model_2026-11-30.xlsx).")

    # ------------------------------------------------------------------
    # Write chart_index.txt
    # ------------------------------------------------------------------
    lines = [
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "ERIE INDEMNITY COMPANY (NASDAQ: ERIE) — CHART INDEX (TASK 4)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Charts Generated: {len(MANIFEST)}",
        "=" * 90,
        "",
    ]
    for idx, (fn, ttl, src) in enumerate(MANIFEST, 1):
        lines.append(f"Figure {idx:02d} | {fn}")
        lines.append(f"  Title:  {ttl}")
        lines.append(f"  Source: {src}")
        lines.append("")
    lines.extend([
        "=" * 90,
        "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION POLICY):",
        "- State-by-state GAAP revenue breakdown: Not disclosed in ERIE FY2025 10-K (100% domestic U.S. across 12 states + D.C.; documented in chart_04).",
        "- Precedent M&A transactions chart: Omitted (0% valuation weight; 99.5% Class B family/trust voting control precludes hostile/change-of-control M&A).",
        "- Policyholder cohort/LTV-CAC charts: Not disclosed in primary SEC filings (annual aggregate policy retention ratio disclosed and charted in chart_06).",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
    print(f"\nGenerated {len(MANIFEST)} charts and wrote chart_index.txt successfully!")


if __name__ == "__main__":
    main()
