"""Generate institutional 300 DPI charts (Part 2: Charts 13-20, 28, 32 + index) for Capital One (COF)."""
import os
import openpyxl
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
from matplotlib.colors import LinearSegmentedColormap
from PIL import Image

OUT_DIR = "research/companies/COF/reports/charts"
os.makedirs(OUT_DIR, exist_ok=True)

NAVY = "#003366"
BLUE = "#0066B2"
TEAL = "#0D9488"
AMBER = "#D97706"
CRIMSON = "#C0392B"
SLATE = "#64748B"
GRID_CLR = "#E2E8F0"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": GRID_CLR,
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "text.parse_math": False,
})

wb = openpyxl.load_workbook("research/companies/COF/models/COF_Financial_Model_2026-11-30.xlsx", data_only=True)
ws_is = wb["Income Statement"]
ws_bs = wb["Balance Sheet"]
ws_rc = wb["RegCapital"]
ws_dcf = wb["DCF"]
ws_cc = wb["Comparable Companies"]
ws_vs = wb["Valuation Summary"]

ANN_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
ANN_LBLS = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

def row_vals(ws, r, cols=ANN_COLS):
    return [float(ws.cell(r, c).value or 0.0) for c in cols]

def style_ax(ax, title, subtitle="", ylabel="", source="Source: COF SEC Filings, Institutional Bank Model (COF_Financial_Model_2026-11-30.xlsx)."):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title(title, fontsize=12.5, fontweight="bold", color=NAVY, loc="left", pad=18 if subtitle else 10)
    if subtitle:
        ax.text(0.0, 1.02, subtitle, transform=ax.transAxes, fontsize=9, color=SLATE)
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=9.5, color="#334155", fontweight="bold")
    ax.tick_params(colors="#334155", labelsize=8.5)
    ax.figure.text(0.01, 0.01, source, fontsize=7.5, color=SLATE, style="italic")

def save_fig(fig, fname):
    fig.tight_layout(rect=[0, 0.035, 1, 0.98])
    fig.savefig(os.path.join(OUT_DIR, fname), dpi=300, bbox_inches="tight")
    plt.close(fig)

# --- CHART 13: GAAP vs Adjusted Diluted EPS Convergence ---
def make_chart_13():
    gaap = row_vals(ws_is, 32)
    adj = row_vals(ws_is, 34)
    x = np.arange(len(ANN_LBLS))
    w = 0.36

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.bar(x - w/2, gaap, width=w, color=NAVY, label="GAAP Diluted EPS ($/sh)")
    ax.bar(x + w/2, adj, width=w, color=TEAL, alpha=0.85, label="Adjusted Non-GAAP Diluted EPS ($/sh)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for i, (g, a) in enumerate(zip(gaap, adj)):
        ax.text(i - w/2, g + 0.6, f"${g:.1f}", ha="center", fontsize=7.2, fontweight="bold", color=NAVY)
        if abs(a - g) > 0.4:
            ax.text(i + w/2, a + 0.6, f"${a:.1f}", ha="center", fontsize=7.2, fontweight="bold", color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, 42)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax, "GAAP vs. Adjusted Diluted EPS Convergence (FY21A–FY31E)",
             "Purchase accounting & integration drag fades after FY26E; buybacks + synergies compound GAAP EPS to $34.86 by FY31E",
             "Diluted EPS ($/Share)")
    save_fig(fig, "chart_13_eps_gaap_vs_adj.png")

# --- CHART 14: ROTCE & TBVPS Compounding ---
def make_chart_14():
    rotce = [v * 100 for v in row_vals(ws_is, 39)]
    tbvps = row_vals(ws_bs, 35)
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.bar(x, tbvps, width=0.55, color=BLUE, alpha=0.82, label="Tangible Book Value Per Share (TBVPS, $/sh)")
    for i, t in enumerate(tbvps):
        ax.text(i, t + 3, f"${t:.0f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 220)

    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, rotce, color=CRIMSON, marker="o", lw=2.4, markersize=6, label="GAAP Return on Tangible Common Equity (ROTCE %)")
    ax2.axhline(10.91, color=AMBER, ls=":", lw=1.4, label="Cost of Common Equity (Ke = 10.91%)")
    for i, r in enumerate(rotce):
        ax2.text(i, r + 1.1, f"{r:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=CRIMSON)
    ax2.set_ylim(0, 34)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("ROTCE / Cost of Equity (%)", fontsize=9, color=CRIMSON, fontweight="bold")
    ax2.grid(False)

    ax.axvline(4.5, color=SLATE, ls="--", lw=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    style_ax(ax, "Economic Profit Engine: ROTCE vs. Cost of Equity & TBVPS Compounding",
             "ROTCE expands 578–982 bps above 10.91% Ke (FY27E–FY31E), compounding TBVPS from $102.72 (Q3 26) to $179.73",
             "TBVPS ($/Share)")
    save_fig(fig, "chart_14_rotce_tbvps.png")

# --- CHART 15: Basel III CET1 Capital Fortress ---
def make_chart_15():
    cet1 = [v * 100 for v in row_vals(ws_rc, 12)]
    exc = [v / 1000 for v in row_vals(ws_rc, 16)]
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.bar(x, exc, width=0.52, color="#BFDBFE", edgecolor=BLUE, lw=0.7, label="Excess CET1 Capital Above 11.5% Floor ($B)")
    ax.set_ylim(0, 20)
    ax.set_ylabel("Excess CET1 Capital ($ Billions)", fontsize=9, color=BLUE, fontweight="bold")

    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, cet1, color=NAVY, marker="o", lw=2.5, markersize=6, label="Ending Basel III Standardized CET1 Ratio (%)")
    ax2.axhline(11.5, color=TEAL, ls="--", lw=1.5, label="Management Target CET1 Floor (11.5%)")
    ax2.axhline(9.0, color=CRIMSON, ls="-.", lw=1.4, label="Fed Regulatory Minimum (9.0% = 4.5% Min + 4.5% SCB)")
    for i, v in enumerate(cet1):
        ax2.text(i, v + 0.25, f"{v:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2.set_ylim(7.5, 16.0)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylabel("CET1 Ratio (%)", fontsize=9, color=NAVY, fontweight="bold")
    ax2.grid(False)

    ax.axvline(4.5, color=SLATE, ls="--", lw=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax2.legend(h2 + h1, l2 + l1, loc="lower left", frameon=True, facecolor="white", fontsize=8.0)
    style_ax(ax, "Basel III Standardized CET1 Fortress & Excess Capital Glide Path (FY21A–FY31E)",
             "13.8% Q3 2026 CET1 sits 479 bps above 9.0% Fed minimum (locked through Jan 1, 2028 SCB Averaging Rule)",
             "Excess CET1 Capital ($ Billions)")
    save_fig(fig, "chart_15_cet1_capital_fortress.png")

# --- CHART 16: Distributable Capital Return & Share Count Shrink ---
def make_chart_16():
    div = [v / 1000 for v in row_vals(ws_rc, 17)]
    bb = [v / 1000 for v in row_vals(ws_rc, 18)]
    sh = row_vals(ws_rc, 20)
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.bar(x, div, width=0.55, color=BLUE, label="Common Cash Dividends ($9.6B FY27E–FY31E)")
    ax.bar(x, bb, width=0.55, bottom=div, color=TEAL, label="Excess-Capital Share Repurchases ($61.7B FY27E–FY31E)")
    ax.set_ylim(0, 21)

    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, sh, color=NAVY, marker="o", lw=2.5, markersize=6, label="Period-End Common Shares Outstanding (M)")
    for i, s in enumerate(sh):
        ax2.text(i, s + 14, f"{s:.0f}M", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
    ax2.set_ylim(250, 720)
    ax2.set_ylabel("Period-End Common Shares (Millions)", fontsize=9, color=NAVY, fontweight="bold")
    ax2.grid(False)

    ax.axvline(4.5, color=SLATE, ls="--", lw=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    style_ax(ax, "Distributable Equity Capital Return & Share Count Reduction (FY21A–FY31E)",
             "$71.3B FY27E–FY31E dividends + buybacks retire ~40% of post-Discover share count (625.1M -> 374.5M)",
             "Annual Capital Return ($ Billions)")
    save_fig(fig, "chart_16_capital_return_shares.png")

# --- CHART 17: Deposit Franchise Scale & Loan-to-Deposit Ratio ---
def make_chart_17():
    deps = [v / 1000 for v in row_vals(ws_bs, 18)]
    ltd = [v * 100 for v in row_vals(ws_bs, 39)]
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    ax.bar(x, deps, width=0.56, color=NAVY, alpha=0.88, label="Total Deposits ($B; ~81% FDIC-Insured Consumer)")
    for i, d in enumerate(deps):
        ax.text(i, d + 10, f"${d:.0f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 670)

    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, ltd, color=AMBER, marker="s", lw=2.3, markersize=6, label="Loans-to-Deposits Ratio (%)")
    ax2.set_ylim(75, 108)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Loans-to-Deposits Ratio (%)", fontsize=9, color=AMBER, fontweight="bold")
    ax2.grid(False)

    ax.axvline(4.5, color=SLATE, ls="--", lw=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
    style_ax(ax, "Digital-First Deposit Franchise Scale & Funding Stability (FY21A–FY31E)",
             "Capital One 360 + Discover Online Savings anchor $480.7B deposits (Q3 26), keeping funding stable near ~96% LTD",
             "Total Deposits ($ Billions)")
    save_fig(fig, "chart_17_deposits_funding.png")

# --- CHART 18: Peer P/TBV vs ROTCE Regression Scatter ---
def make_chart_18():
    peers = []
    for r in range(6, 16):
        tkr = ws_cc.cell(r, 2).value
        sub = ws_cc.cell(r, 3).value
        rotce = float(ws_cc.cell(r, 8).value) * 100
        ptbv = float(ws_cc.cell(r, 11).value)
        peers.append((tkr, sub, rotce, ptbv))

    cof_ltm_rotce = float(ws_cc.cell(23, 8).value) * 100
    cof_ptbv = float(ws_cc.cell(23, 11).value)
    cof_fwd_rotce = float(ws_cc.cell(30, 4).value) * 100
    cof_fwd_ptbv = 183.87 / float(ws_bs.cell(35, 9).value)  # Spot / FY27E TBVPS = 1.56x

    # Exclude AXP outlier on main bank scatter zoom, annotate AXP off-axis box
    bank_peers = [p for p in peers if p[0] != "AXP"]
    xs = np.array([p[2] for p in bank_peers])
    ys = np.array([p[3] for p in bank_peers])
    slope, intercept = np.polyfit(xs, ys, 1)
    x_line = np.linspace(9, 26, 100)

    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    ax.plot(x_line, slope * x_line + intercept, color=SLATE, ls="--", lw=1.6,
            label=f"9-Bank/Card OLS Trendline (ex-AXP): P/TBV = {slope*100:.2f}×ROTCE + {intercept:.2f}")
    for tkr, sub, r, p in bank_peers:
        clr = BLUE if "Bank" in sub or "Regional" in sub else AMBER
        ax.scatter(r, p, s=85, color=clr, edgecolors="white", lw=1.2, zorder=4)
        dx, dy = (0.35, 0.05) if tkr not in ("SYF", "WFC", "PNC") else (0.35, -0.10)
        ax.text(r + dx, p + dy, f"{tkr} ({p:.2f}x)", fontsize=8.3, fontweight="bold", color="#1E293B")

    # COF Spot vs FY27E TBVPS & Target
    ax.scatter(cof_fwd_rotce, cof_fwd_ptbv, s=160, color=CRIMSON, marker="D", edgecolors="white", lw=1.5, zorder=6,
               label=f"COF Spot / FY27E TBVPS ({cof_fwd_ptbv:.2f}x @ {cof_fwd_rotce:.1f}% Fwd ROTCE)")
    ax.scatter(cof_fwd_rotce, 235.0 / float(ws_bs.cell(35, 9).value), s=170, color=TEAL, marker="*", edgecolors=NAVY, lw=1.0, zorder=6,
               label=f"COF $235 Target ({235.0/float(ws_bs.cell(35,9).value):.2f}x FY27E TBVPS)")
    ax.annotate("", xy=(cof_fwd_rotce, 235.0 / float(ws_bs.cell(35, 9).value) - 0.04),
                xytext=(cof_fwd_rotce, cof_fwd_ptbv + 0.04),
                arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.8))

    ax.text(0.98, 0.06, "Note: Outlier AXP (39.5% ROTCE, 6.87x P/TBV)\nexcluded from 9-bank OLS fit; All-10 R² = 82.5%",
            transform=ax.transAxes, ha="right", fontsize=8, color=SLATE,
            bbox=dict(boxstyle="round,pad=0.35", fc="#F8FAFC", ec="#CBD5E1"))
    ax.set_xlim(9, 27)
    ax.set_ylim(0.7, 3.2)
    ax.set_xlabel("Return on Tangible Common Equity (ROTCE %)", fontsize=9.5, color="#334155", fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.1)
    style_ax(ax, "Bank Valuation Regression: Price / Tangible Book Value vs. ROTCE",
             "COF trades below the bank regression line at 1.56x FY27E TBVPS despite 17.1% forward ROTCE & closed-loop upside",
             "Price / Tangible Book Value (x)",
             "Source: Yahoo Finance live prices (Nov 30, 2026), SEC Q3 2026 10-Qs, Comparable Companies tab.")
    save_fig(fig, "chart_18_peer_ptbv_rotce_scatter.png")

# --- CHART 19: Peer Multiples Comparison (P/TBV & Forward P/E) ---
def make_chart_19():
    tkrs, ptbvs, pes = [], [], []
    for r in range(6, 16):
        tkrs.append(ws_cc.cell(r, 2).value)
        ptbvs.append(float(ws_cc.cell(r, 11).value))
        pes.append(float(ws_cc.cell(r, 12).value))
    tkrs.append("COF\n(Spot)")
    ptbvs.append(float(ws_cc.cell(23, 11).value))
    pes.append(float(ws_cc.cell(23, 12).value))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    x = np.arange(len(tkrs))
    c1 = [CRIMSON if "COF" in t else (AMBER if t in ("AXP", "SYF", "BFH", "ALLY") else NAVY) for t in tkrs]
    ax1.bar(x, ptbvs, color=c1, width=0.62)
    ax1.axhline(float(ws_cc.cell(19, 11).value), color=TEAL, ls="--", lw=1.3, label=f"10-Peer Median ({float(ws_cc.cell(19,11).value):.2f}x)")
    for i, v in enumerate(ptbvs):
        ax1.text(i, v + 0.12, f"{v:.2f}x", ha="center", fontsize=7.2, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(tkrs, fontsize=7.8)
    ax1.set_ylim(0, 7.8)
    ax1.set_title("Price / Tangible Book Value (P/TBV)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper right", fontsize=8)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.bar(x, pes, color=c1, width=0.62)
    ax2.axhline(float(ws_cc.cell(19, 12).value), color=TEAL, ls="--", lw=1.3, label=f"10-Peer Median ({float(ws_cc.cell(19,12).value):.1f}x)")
    for i, v in enumerate(pes):
        ax2.text(i, v + 0.28, f"{v:.1f}x", ha="center", fontsize=7.2, fontweight="bold")
    ax2.set_xticks(x); ax2.set_xticklabels(tkrs, fontsize=7.8)
    ax2.set_ylim(0, 18.0)
    ax2.set_title("Forward P/E Multiple (FY27E GAAP)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper right", fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Relative Bank & Card Peer Multiples (NYSE Close Nov 30, 2026 | Crimson = COF, Amber = Card/Auto, Navy = Banks)",
                 fontsize=10.8, fontweight="bold", color=NAVY, y=0.99)
    fig.text(0.01, 0.01, "Source: Yahoo Finance live prices (2026-11-30), SEC Q3 2026 10-Qs. COF Forward P/E is 9.9x FY27E GAAP EPS (8.5x Adjusted EPS).",
             fontsize=7.4, color=SLATE, style="italic")
    save_fig(fig, "chart_19_peer_multiples_bar.png")

# --- CHART 20: DDM & Residual Income Equity Value Decomposition ---
def make_chart_20():
    pv_cf = float(ws_dcf.cell(32, 3).value) / 1000
    pv_tv = float(ws_dcf.cell(35, 3).value) / 1000
    tot_ddm = float(ws_dcf.cell(37, 3).value) / 1000

    anc_tce = float(ws_dcf.cell(47, 2).value) / 1000
    pv_ri = float(ws_dcf.cell(51, 8).value) / 1000
    pv_tri = float(ws_dcf.cell(52, 8).value) / 1000
    tot_ri = float(ws_dcf.cell(53, 8).value) / 1000

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
    # DDM Waterfall
    ax1.bar([0, 1, 2], [pv_cf, pv_tv, tot_ddm], bottom=[0, pv_cf, 0], color=[BLUE, TEAL, NAVY], width=0.55)
    ax1.text(0, pv_cf + 3, f"${pv_cf:.1f}B\n(30.7%)", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
    ax1.text(1, pv_cf + pv_tv + 3, f"${pv_tv:.1f}B\n(69.3%)", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax1.text(2, tot_ddm + 3, f"${tot_ddm:.1f}B\n($279.93/sh)", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.set_xticks([0, 1, 2]); ax1.set_xticklabels(["PV Explicit\nDistributable CFs", "PV Terminal\nValue (g=2.75%)", "Total Equity\nValue (DDM)"])
    ax1.set_ylim(0, 200); ax1.set_ylabel("Equity Value ($ Billions)", fontsize=9, fontweight="bold")
    ax1.set_title("Model 1: Excess-Capital Equity DDM", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Residual Income Waterfall
    ax2.bar([0, 1, 2, 3], [anc_tce, pv_ri, pv_tri, tot_ri], bottom=[0, anc_tce, anc_tce+pv_ri, 0],
            color=[SLATE, BLUE, TEAL, NAVY], width=0.55)
    ax2.text(0, anc_tce + 3, f"${anc_tce:.1f}B\n(Anchor TCE)", ha="center", fontsize=8, fontweight="bold", color=SLATE)
    ax2.text(1, anc_tce + pv_ri + 3, f"+${pv_ri:.1f}B\n(5Y PV RI)", ha="center", fontsize=8, fontweight="bold", color=BLUE)
    ax2.text(2, anc_tce + pv_ri + pv_tri + 3, f"+${pv_tri:.1f}B\n(Cont. RI)", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax2.text(3, tot_ri + 3, f"${tot_ri:.1f}B\n($215.98/sh)", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_xticks([0, 1, 2, 3]); ax2.set_xticklabels(["FY26E\nAnchor TCE", "PV Explicit\n5Y RI", "PV Term.\nCont. RI", "Total Equity\nValue (RI)"])
    ax2.set_ylim(0, 160)
    ax2.set_title("Model 2: Residual Income / Excess Return", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Intrinsic 100% Equity-Level Value Bridges (Ke = 10.91%, g = 2.75%, 603.8M Diluted Shares)",
                 fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
    fig.text(0.01, 0.01, "Source: COF_Financial_Model_2026-11-30.xlsx (DCF tab). Zero industrial EV/EBITDA or corporate WACC applied.",
             fontsize=7.4, color=SLATE, style="italic")
    save_fig(fig, "chart_20_ddm_value_bridge.png")

# --- CHART 28: CORE PRIORITY — 5x5 DDM Sensitivity Heatmap ---
def make_chart_28():
    ke_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(60, 65)]
    g_vals = [float(ws_dcf.cell(59, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(60, 65)], dtype=float)

    cmap = LinearSegmentedColormap.from_list("cof_heat", ["#FEE2E2", "#FEF9C3", "#DCFCE7", "#0D9488"])
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    im = ax.imshow(mat, cmap=cmap, aspect="auto", vmin=220, vmax=345)

    ax.set_xticks(np.arange(len(g_vals)))
    ax.set_yticks(np.arange(len(ke_vals)))
    ax.set_xticklabels([f"{g:.2f}%" for g in g_vals], fontsize=9.5, fontweight="bold")
    ax.set_yticklabels([f"{k:.2f}%" for k in ke_vals], fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_ylabel("Cost of Common Equity (Ke)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)

    for i in range(5):
        for j in range(5):
            val = mat[i, j]
            ups = (val / 183.87 - 1) * 100
            txt_clr = "white" if val > 315 else "#0F172A"
            is_center = (i == 2 and j == 2)
            ax.text(j, i, f"${val:.2f}\n({ups:+.1f}%)", ha="center", va="center",
                    fontsize=9.2 if is_center else 8.6,
                    fontweight="bold" if is_center else "normal", color=txt_clr)
            if is_center:
                rect = plt.Rectangle((j - 0.49, i - 0.49), 0.98, 0.98, fill=False, edgecolor=NAVY, lw=2.8)
                ax.add_patch(rect)

    cbar = fig.colorbar(im, ax=ax, shrink=0.88, pad=0.03)
    cbar.set_label("Implied Intrinsic Value ($/Share)", fontsize=9, fontweight="bold", color=NAVY)
    ax.grid(False)
    ax.set_title("Excess-Capital Equity DDM 5×5 Sensitivity Matrix (Ke vs. Terminal g)",
                 fontsize=12.5, fontweight="bold", color=NAVY, loc="left", pad=18)
    ax.text(0.0, 1.02, "Base Center ($279.93 @ Ke=10.91%, g=2.75%) | Every cell exceeds $183.87 spot price (min $239.61, +30.3%)",
            transform=ax.transAxes, fontsize=8.8, color=SLATE)
    fig.text(0.01, 0.01, "Source: COF_Financial_Model_2026-11-30.xlsx (DCF!B59:G64 live-formula SUMPRODUCT grid).",
             fontsize=7.5, color=SLATE, style="italic")
    save_fig(fig, "chart_28_ddm_sensitivity_heatmap.png")

# --- CHART 32: CORE PRIORITY — Valuation Football Field ---
def make_chart_32():
    labels = [
        "52-Week Trading Range\n(Ref. Only)",
        "Bear / Base / Bull\nScenario Range",
        "Exit P/E Cross-Check\n(10.0x FY31E NI, 0% wt)",
        "Forward P/E Comps\n(8.5x–11.5x FY27E, 15% wt)",
        "Justified P/TBV vs. ROTCE\n(1.57x–1.87x FY27E, 15% wt)",
        "Residual Income Model\n(Ke=10.91%, 30% wt)",
        "Excess-Capital Equity DDM\n(±50bps Ke / ±25bps g, 40% wt)",
        "BLENDED 12M TARGET\n(4-Method Weighted)"
    ]
    lows = [174.24, 132.46, 200.47, 157.41, 185.02, 190.06, 258.09, 211.61]
    mids = [183.87, 234.94, 222.74, 185.19, 202.67, 215.98, 279.93, 234.94]
    highs = [259.64, 370.55, 245.02, 212.97, 220.33, 241.90, 306.09, 259.98]
    colors = ["#CBD5E1", "#93C5FD", "#A5B4FC", "#60A5FA", "#38BDF8", "#2DD4BF", "#0D9488", NAVY]

    fig, ax = plt.subplots(figsize=(10.0, 5.4))
    y = np.arange(len(labels))
    for i in range(len(labels)):
        ax.barh(y[i], highs[i] - lows[i], left=lows[i], height=0.52, color=colors[i],
                edgecolor=NAVY if i == 7 else "#475569", lw=1.5 if i == 7 else 0.7, alpha=0.92)
        ax.scatter(mids[i], y[i], color="white" if i == 7 else NAVY, s=42, zorder=5, edgecolors=NAVY, lw=1.0)
        ax.text(lows[i] - 4, y[i], f"${lows[i]:.0f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color="#334155")
        ax.text(highs[i] + 4, y[i], f"${highs[i]:.0f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color="#334155")
        ax.text(mids[i], y[i] + 0.31, f"Base: ${mids[i]:.0f}", ha="center", va="bottom", fontsize=7.6,
                fontweight="bold", color=NAVY)

    ax.axvline(183.87, color=CRIMSON, ls="--", lw=1.8, zorder=6, label="Current Price: $183.87 (Nov 30, 2026)")
    ax.axvline(235.00, color=TEAL, ls="-", lw=2.0, zorder=6, label="12M Target Price: $235.00 (+27.8% | BUY)")
    ax.axvline(252.61, color=AMBER, ls=":", lw=1.6, zorder=6, label="Street Mean Target: $252.61 (22 Analysts)")

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=8.6, fontweight="bold", color="#1E293B")
    ax.set_xlim(105, 405)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor="#CBD5E1", fontsize=8.3)
    style_ax(ax, "Capital One (COF) 100% Equity-Level Valuation Football Field ($/Share)",
             "Four-method triangulation yields $235.00 12M Target (+27.8% upside; +29.7% total return) | Prob.-Weighted EV: $241.57",
             "",
             "Source: COF_Financial_Model_2026-11-30.xlsx (Valuation Summary tab), Yahoo Finance (Nov 30, 2026).")
    save_fig(fig, "chart_32_valuation_football_field.png")

for fn in [make_chart_13, make_chart_14, make_chart_15, make_chart_16, make_chart_17,
           make_chart_18, make_chart_19, make_chart_20, make_chart_28, make_chart_32]:
    fn()

# Build chart_index.txt and validate every PNG via PIL
pngs = sorted([f for f in os.listdir(OUT_DIR) if f.endswith(".png")])
descriptions = {
    "chart_01_stock_performance.png": "3-Year Indexed Stock Performance: COF vs. S&P 500, XLF, KBE (Discover & Brex Close Annotations)",
    "chart_02_revenue_nii_nonii.png": "Consolidated Net Revenue Composition (NII vs. Non-Interest Income) & YoY Growth (FY21A–FY31E)",
    "chart_03_revenue_by_segment.png": "[CORE] Net Revenue Mix by Reportable Segment Stacked Area (Credit Card, Consumer/Network, Commercial)",
    "chart_04_revenue_by_geography.png": "[CORE] Consolidated Net Revenue by Geography Stacked Bar (United States ~97.5% vs. International)",
    "chart_05_loan_portfolio_mix.png": "Period-End Loans Held for Investment by Segment ($277B -> $557B, FY21A–FY31E)",
    "chart_06_nim_spread_trajectory.png": "Net Interest Margin (NIM) Structural Advantage (~8.0%) vs. U.S. Universal Bank Peer Average",
    "chart_07_discover_network_volume.png": "Quarterly Credit Card Purchase Volume ($254.7B) & Discover Global Payment Network Volume ($190.9B, +25% YoY)",
    "chart_08_discover_synergies.png": "Discover Synergy Realization Ramp ($0.65B -> $2.70B+) vs. Integration Cost Roll-Off (FY24A–FY31E)",
    "chart_09_credit_quality_quarterly.png": "Credit Normalization Inflection: Domestic Card NCO (5.10% -> 3.98% Q3 -> 4.02% Oct), 30+ Delinq & Auto NCO",
    "chart_10_fico_credit_mix.png": "Underwriting Risk Profile: Domestic Card Refreshed FICO & Auto Origination FICO Distributions (Q3 2026)",
    "chart_11_ppnr_provision_ni.png": "Earnings Power Bridge: Pre-Provision Net Revenue (PPNR), Credit Provision & GAAP Net Income (FY21A–FY31E)",
    "chart_12_efficiency_ratio.png": "Operating Leverage: GAAP Efficiency Ratio, Operating Efficiency ex-Marketing & Marketing Investment (FY21A–FY31E)",
    "chart_13_eps_gaap_vs_adj.png": "GAAP vs. Adjusted Non-GAAP Diluted EPS Convergence ($17.90/$22.37 FY26E -> $34.86/$36.22 FY31E)",
    "chart_14_rotce_tbvps.png": "Economic Profit Engine: GAAP ROTCE vs. Cost of Equity (10.91% Ke) & TBVPS Compounding ($102.72 -> $179.73)",
    "chart_15_cet1_capital_fortress.png": "Basel III Standardized CET1 Fortress (13.8% -> 11.5% Floor) vs. 9.0% Fed Regulatory Minimum",
    "chart_16_capital_return_shares.png": "Distributable Equity Capital Return ($61.7B 5Y Buybacks + $9.6B Dividends) & Share Count Shrink (625M -> 375M)",
    "chart_17_deposits_funding.png": "Digital-First Deposit Franchise Scale ($311B -> $576B) & Loans-to-Deposits Ratio (FY21A–FY31E)",
    "chart_18_peer_ptbv_rotce_scatter.png": "Bank Valuation Regression: P/TBV vs. ROTCE across 10 Peers (9-Bank OLS Fit ex-AXP; All-10 R² = 82.5%)",
    "chart_19_peer_multiples_bar.png": "Relative Peer Multiples Benchmarking: P/TBV (x) and Forward P/E (x) across COF & 10 Institutional Peers",
    "chart_20_ddm_value_bridge.png": "Intrinsic 100% Equity-Level Value Bridges: Excess-Capital DDM ($279.93/sh) & Residual Income ($215.98/sh)",
    "chart_28_ddm_sensitivity_heatmap.png": "[CORE] Excess-Capital Equity DDM 5×5 Sensitivity Matrix Heatmap (Ke 9.92%–11.92% vs. Terminal g 2.25%–3.25%)",
    "chart_32_valuation_football_field.png": "[CORE] Valuation Triangulation Football Field (Spot $183.87 vs. 12M Target $235.00 | BUY)",
}

lines = [
    "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — INSTITUTIONAL CHART INDEX",
    "Date: 2026-11-30 | Resolution: 300 DPI | Total Charts: " + str(len(pngs)),
    "=" * 92,
]
for idx, f in enumerate(pngs, 1):
    p = os.path.join(OUT_DIR, f)
    with Image.open(p) as im:
        w, h = im.size
    kb = os.path.getsize(p) / 1024.0
    lines.append(f"{idx:02d}. {f} ({w}x{h}px, {kb:.0f} KB) — {descriptions.get(f, '')}")

with open(os.path.join(OUT_DIR, "chart_index.txt"), "w") as out:
    out.write("\n".join(lines) + "\n")

print(f"Part 2 complete. Verified {len(pngs)} PNGs via PIL and wrote chart_index.txt.")
