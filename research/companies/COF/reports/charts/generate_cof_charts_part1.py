"""Generate institutional 300 DPI charts (Part 1: Charts 01-12) for Capital One (COF)."""
import os
import openpyxl
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick

OUT_DIR = "research/companies/COF/reports/charts"
os.makedirs(OUT_DIR, exist_ok=True)

NAVY = "#003366"
BLUE = "#0066B2"
TEAL = "#0D9488"
AMBER = "#D97706"
CRIMSON = "#C0392B"
SLATE = "#64748B"
LIGHT_BG = "#F8FAFC"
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
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_bs = wb["Balance Sheet"]

# Columns B..M -> FY21A..FY25A, LTM3Q26 (col G=7), FY26E..FY31E (cols H..M = 8..13)
# Annual series excludes LTM col 7 for clean annual time series: cols [2,3,4,5,6, 8,9,10,11,12,13]
ANN_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
ANN_LBLS = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

def row_vals(ws, r, cols=ANN_COLS):
    return [float(ws.cell(r, c).value or 0.0) for c in cols]

def style_ax(ax, title, subtitle="", ylabel="", source="Source: COF SEC Filings (FY21-FY25 10-K, Q3 2026 10-Q), Institutional Bank Model."):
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

# --- CHART 01: 3-Year Indexed Stock Performance vs Benchmarks ---
def make_chart_01():
    dfs = {}
    for k, fn in [("COF", "cof_price_history.csv"), ("S&P 500", "gspc_price_history.csv"),
                  ("XLF (Financials)", "xlf_price_history.csv"), ("KBE (Banks)", "kbe_price_history.csv")]:
        df = pd.read_csv(f"research/companies/COF/data/{fn}")
        date_col = "Date" if "Date" in df.columns else df.columns[0]
        close_col = "Close" if "Close" in df.columns else df.columns[1]
        df[date_col] = pd.to_datetime(df[date_col], utc=True).dt.tz_localize(None)
        df = df[[date_col, close_col]].dropna().sort_values(date_col)
        df = df[df[date_col] >= "2023-11-30"]
        df["idx"] = df[close_col] / df[close_col].iloc[0] * 100.0
        dfs[k] = df.set_index(date_col)["idx"]

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.plot(dfs["COF"].index, dfs["COF"].values, color=NAVY, lw=2.3, label=f"Capital One (COF): {dfs['COF'].iloc[-1]:.0f}")
    ax.plot(dfs["S&P 500"].index, dfs["S&P 500"].values, color=SLATE, lw=1.5, ls="--", label=f"S&P 500: {dfs['S&P 500'].iloc[-1]:.0f}")
    ax.plot(dfs["XLF (Financials)"].index, dfs["XLF (Financials)"].values, color=TEAL, lw=1.4, label=f"XLF Financials: {dfs['XLF (Financials)'].iloc[-1]:.0f}")
    ax.plot(dfs["KBE (Banks)"].index, dfs["KBE (Banks)"].values, color=AMBER, lw=1.4, label=f"KBE Banks: {dfs['KBE (Banks)'].iloc[-1]:.0f}")

    # Annotate Discover close & Brex close
    for dt, lbl, y_off in [("2025-05-18", "Discover Close\n(May 2025)", 22), ("2026-04-07", "Brex Close\n(Apr 2026)", -32)]:
        ts = pd.Timestamp(dt)
        if ts >= dfs["COF"].index[0]:
            nearest = dfs["COF"].index[dfs["COF"].index.get_indexer([ts], method="nearest")[0]]
            val = dfs["COF"].loc[nearest]
            ax.axvline(nearest, color="#94A3B8", ls=":", lw=1.0)
            ax.annotate(lbl, xy=(nearest, val), xytext=(0, y_off), textcoords="offset points",
                        ha="center", fontsize=8, fontweight="bold", color=NAVY,
                        arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.8),
                        bbox=dict(boxstyle="round,pad=0.25", fc="#F1F5F9", ec="#CBD5E1", lw=0.7))

    ax.axhline(100, color="#94A3B8", lw=0.7, ls=":")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#CBD5E1", fontsize=8.5)
    style_ax(ax, "Capital One (COF) 3-Year Indexed Performance vs. Benchmarks (Base = 100)",
             "NYSE Close Nov 30, 2026: $183.87 (-29.2% from 52W High $259.64) | 12M Target: $235.00 (+27.8%)",
             "Indexed Price (Nov 30, 2023 = 100)",
             "Source: Yahoo Finance daily closes through November 30, 2026.")
    save_fig(fig, "chart_01_stock_performance.png")

# --- CHART 02: Consolidated Revenue (NII vs Non-II) & Growth ---
def make_chart_02():
    nii = [v / 1000 for v in row_vals(ws_is, 7)]
    nonii = [v / 1000 for v in row_vals(ws_is, 11)]
    tot = [a + b for a, b in zip(nii, nonii)]
    g = [None] + [(tot[i] / tot[i-1] - 1) * 100 for i in range(1, len(tot))]

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    x = np.arange(len(ANN_LBLS))
    ax.bar(x, nii, width=0.58, color=NAVY, label="Net Interest Income (NII)")
    ax.bar(x, nonii, width=0.58, bottom=nii, color=TEAL, label="Non-Interest Income (Interchange / Network / Fees)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax.text(4.6, max(tot)*1.06, "Forecast →", fontsize=8.5, color=SLATE, fontweight="bold")
    for i, t in enumerate(tot):
        ax.text(i, t + 1.2, f"${t:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x[1:], g[1:], color=AMBER, marker="o", lw=2.0, markersize=5, label="Total Net Revenue YoY Growth (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("YoY Growth (%)", fontsize=9, color=AMBER, fontweight="bold")
    ax2.tick_params(axis="y", colors=AMBER, labelsize=8.5)
    ax2.set_ylim(-5, 48)
    ax2.grid(False)

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, max(tot)*1.18)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    style_ax(ax, "Consolidated Net Revenue Composition & YoY Growth (FY21A–FY31E)",
             "Discover merger elevates revenue scale from $39.1B (FY24A) to $63.7B (FY26E) and $73.5B (FY31E)",
             "Net Revenue ($ Billions)")
    save_fig(fig, "chart_02_revenue_nii_nonii.png")

# --- CHART 03: CORE PRIORITY — Revenue by Segment Stacked Area ---
def make_chart_03():
    cc = [v / 1000 for v in row_vals(ws_rev, 29)]
    cb = [v / 1000 for v in row_vals(ws_rev, 30)]
    comm = [v / 1000 for v in row_vals(ws_rev, 31)]
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.stackplot(x, cc, cb, comm,
                 labels=["Credit Card (Domestic + Brex + Intl)", "Consumer Banking (Auto, Retail, Discover Network)", "Commercial Banking"],
                 colors=[NAVY, BLUE, TEAL], alpha=0.92)
    ax.axvline(4.5, color="white", ls="--", lw=1.4)
    ax.text(4.65, 68, "Forecast →", fontsize=8.5, color=NAVY, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.2", fc="white", ec=SLATE, alpha=0.9))

    # Endpoint mix labels
    tot_31 = cc[-1] + cb[-1] + comm[-1]
    ax.annotate(f"Card: ${cc[-1]:.1f}B ({cc[-1]/tot_31*100:.0f}%)", xy=(10, cc[-1]*0.5), xytext=(8.0, 26),
                fontsize=8.3, fontweight="bold", color="white")
    ax.annotate(f"Consumer & Net.: ${cb[-1]:.1f}B ({cb[-1]/tot_31*100:.0f}%)", xy=(10, cc[-1]+cb[-1]*0.5),
                xytext=(6.4, 57), fontsize=8.2, fontweight="bold", color="white")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 82)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax, "Net Revenue Mix by Reportable Business Segment (FY21A–FY31E)",
             "Credit Card drives ~72%–75% of revenue; Consumer Banking & Discover Network expand to $16.2B (22%) by FY31E",
             "Segment Net Revenue ($ Billions)")
    save_fig(fig, "chart_03_revenue_by_segment.png")

# --- CHART 04: CORE PRIORITY — Revenue by Geography Stacked Bar ---
def make_chart_04():
    us = [v / 1000 for v in row_vals(ws_rev, 37)]
    intl = [v / 1000 for v in row_vals(ws_rev, 38)]
    us_pct = [u / (u + i) * 100 for u, i in zip(us, intl)]
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.bar(x, us, width=0.58, color=NAVY, label="United States")
    ax.bar(x, intl, width=0.58, bottom=us, color=AMBER, label="International (U.K. & Canada)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for i, (u, it, p) in enumerate(zip(us, intl, us_pct)):
        ax.text(i, u + it + 1.2, f"{p:.1f}%\nU.S.", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, 84)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax, "Consolidated Net Revenue by Geography (FY21A–FY31E)",
             "Overwhelmingly U.S.-centric franchise (~97.5% U.S. post-Discover); U.K./Canada International Card ~2.5%",
             "Net Revenue ($ Billions)")
    save_fig(fig, "chart_04_revenue_by_geography.png")

# --- CHART 05: Loan Portfolio Mix ---
def make_chart_05():
    cc = [v / 1000 for v in row_vals(ws_rev, 6)]
    cb = [v / 1000 for v in row_vals(ws_rev, 7)]
    cm = [v / 1000 for v in row_vals(ws_rev, 8)]
    tot = [a + b + c for a, b, c in zip(cc, cb, cm)]
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.bar(x, cc, width=0.58, color=NAVY, label="Credit Card Loans ($276.4B Q3 26)")
    ax.bar(x, cb, width=0.58, bottom=cc, color=BLUE, label="Consumer Banking / Auto Loans ($94.0B Q3 26)")
    ax.bar(x, cm, width=0.58, bottom=[a+b for a, b in zip(cc, cb)], color=TEAL, label="Commercial Banking Loans ($92.1B Q3 26)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for i, t in enumerate(tot):
        ax.text(i, t + 9, f"${t:.0f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, 640)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax, "Period-End Loans Held for Investment by Segment (FY21A–FY31E)",
             "Discover merger vaulted COF to #1 U.S. Credit Card issuer (~60% card mix); disciplined 3.4%–3.7% forward growth",
             "Loans Held for Investment ($ Billions)")
    save_fig(fig, "chart_05_loan_portfolio_mix.png")

# --- CHART 06: Net Interest Margin (NIM) Expansion & Normalization ---
def make_chart_06():
    nim = [v * 100 for v in row_vals(ws_is, 35)]
    x = np.arange(len(ANN_LBLS))
    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    ax.plot(x[:5], nim[:5], color=NAVY, marker="o", lw=2.4, markersize=6, label="COF Historical NIM (%)")
    ax.plot(x[4:], nim[4:], color=BLUE, marker="s", lw=2.4, ls="--", markersize=6, label="COF Base Forecast NIM (%)")
    ax.axhline(8.41, color=TEAL, ls=":", lw=1.3, label="Q3 2026 Standalone NIM Peak (8.41%)")
    ax.axhline(2.65, color=SLATE, ls="-.", lw=1.2, label="U.S. Universal Bank Peer Avg NIM (~2.65%)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=0.9)
    for i, v in enumerate(nim):
        ax.text(i, v + 0.25, f"{v:.2f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(1.5, 9.8)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.legend(loc="center left", frameon=True, facecolor="white", fontsize=8.3)
    style_ax(ax, "Net Interest Margin (NIM) Structural Advantage vs. Universal Banks (FY21A–FY31E)",
             "Card-heavy asset mix drives ~8.0% NIM (3x universal bank average), gradually moderating to 7.80% on Fed easing",
             "Net Interest Margin (% of Avg. IEA)")
    save_fig(fig, "chart_06_nim_spread_trajectory.png")

# --- CHART 07: Global Payment Network & Card Purchase Volume ---
def make_chart_07():
    qtrs = ["Q3 2025", "Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026"]
    net_vol = [153.1, 174.6, 174.3, 189.6, 190.9]
    purch_vol = [230.4, 238.7, 220.5, 253.8, 254.7]
    x = np.arange(len(qtrs))
    w = 0.36

    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    b1 = ax.bar(x - w/2, purch_vol, width=w, color=NAVY, label="Credit Card Purchase Volume ($B, +11% YoY)")
    b2 = ax.bar(x + w/2, net_vol, width=w, color=TEAL, label="Global Payment Network Volume ($B, +25% YoY)")
    for bars, clr in [(b1, NAVY), (b2, TEAL)]:
        for b in bars:
            h = b.get_height()
            ax.text(b.get_x() + b.get_width()/2, h + 4, f"${h:.1f}B", ha="center", fontsize=8, fontweight="bold", color=clr)
    ax.set_xticks(x)
    ax.set_xticklabels(qtrs)
    ax.set_ylim(0, 300)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax, "Quarterly Credit Card Spend & Discover Global Payment Network Volume",
             "Debit card migration (~25M cards onto Discover/PULSE) lifted Global Network volume +25% YoY to $190.9B in Q3 2026",
             "Quarterly Transaction Volume ($ Billions)",
             "Source: COF Q3 2026 Financial Supplement (Tables 10 & 11, filed Oct 20, 2026).")
    save_fig(fig, "chart_07_discover_network_volume.png")

# --- CHART 08: Discover Synergy Ramp vs Integration Expenses ---
def make_chart_08():
    yrs = ["FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cols = [5, 6, 8, 9, 10, 11, 12, 13]
    syn = [v / 1000 for v in row_vals(ws_rev, 24, cols)]
    integ = [v / 1000 for v in row_vals(ws_is, 41, cols)]
    x = np.arange(len(yrs))
    w = 0.36

    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    ax.bar(x - w/2, syn, width=w, color=TEAL, label="Annualized Discover Network & Expense Synergies ($B)")
    ax.bar(x + w/2, integ, width=w, color=CRIMSON, alpha=0.85, label="Discover & Brex One-Time Integration Costs ($B)")
    for i, (s, ig) in enumerate(zip(syn, integ)):
        if s > 0:
            ax.text(i - w/2, s + 0.06, f"${s:.2f}B", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
        if ig > 0:
            ax.text(i + w/2, ig + 0.06, f"${ig:.2f}B", ha="center", fontsize=7.8, fontweight="bold", color=CRIMSON)
    ax.axhline(2.70, color=NAVY, ls="--", lw=1.1, label="Management Target Run-Rate Synergy ($2.7B)")
    ax.set_xticks(x)
    ax.set_xticklabels(yrs)
    ax.set_ylim(0, 3.45)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    style_ax(ax, "Discover Synergy Realization Ramp vs. Integration Cost Roll-Off (FY24A–FY31E)",
             "~$1.8B annualized synergies achieved by Q3 2026; Q1 2027 tech conversion unlocks $2.5B–$2.7B run-rate as costs fade",
             "Annualized Run-Rate / Expense ($ Billions)")
    save_fig(fig, "chart_08_discover_synergies.png")

# --- CHART 09: Quarterly Credit Normalization Inflection ---
def make_chart_09():
    p = ["Q3 2025", "Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026", "Oct 2026\n(Monthly)"]
    dom_nco = [4.63, 4.93, 5.10, 4.71, 3.98, 4.02]
    dom_dlq = [3.89, 3.99, 3.70, 3.39, 3.74, 3.87]
    auto_nco = [1.54, 1.82, 1.64, 1.43, 1.59, 1.84]
    x = np.arange(len(p))

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.plot(x, dom_nco, color=NAVY, marker="o", lw=2.5, markersize=6.5, label="Domestic Card Net Charge-Off Rate (%)")
    ax.plot(x, dom_dlq, color=AMBER, marker="s", lw=2.1, ls="--", markersize=6, label="Domestic Card 30+ Day Delinquency Rate (%)")
    ax.plot(x, auto_nco, color=TEAL, marker="^", lw=2.1, markersize=6, label="Auto Finance Net Charge-Off Rate (%)")
    for i in range(len(p)):
        ax.text(i, dom_nco[i] + 0.16, f"{dom_nco[i]:.2f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, dom_dlq[i] - 0.32, f"{dom_dlq[i]:.2f}%", ha="center", fontsize=7.8, fontweight="bold", color=AMBER)
        ax.text(i, auto_nco[i] + 0.14, f"{auto_nco[i]:.2f}%", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.annotate("-73 bps QoQ Inflection\n($225M Reserve Release)", xy=(4, 3.98), xytext=(2.8, 2.55),
                fontsize=8.2, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
                bbox=dict(boxstyle="round,pad=0.3", fc="#EFF6FF", ec=BLUE, lw=0.8))
    ax.set_xticks(x)
    ax.set_xticklabels(p)
    ax.set_ylim(0.8, 5.9)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    style_ax(ax, "Credit Quality Normalization Inflection: Domestic Card & Auto (Q3 2025 – Oct 2026)",
             "Domestic Card NCO fell 112 bps from Q1 2026 peak (5.10%) to 3.98% in Q3 2026 and stabilized at 4.02% in Oct 2026",
             "Annualized Rate (%)",
             "Source: COF Q3 2026 Financial Supplement & Oct 2026 Monthly Credit Metrics Form 8-K (filed Nov 16, 2026).")
    save_fig(fig, "chart_09_credit_quality_quarterly.png")

# --- CHART 10: Underwriting FICO Risk Profile (Card & Auto) ---
def make_chart_10():
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.5, 4.4))
    ax1.pie([73, 27], labels=["Prime / Super-Prime\n(FICO > 660): 73%", "Near-Prime / Subprime\n(FICO ≤ 660): 27%"],
            colors=[NAVY, CRIMSON], startangle=140, wedgeprops=dict(width=0.45, edgecolor="white", lw=2),
            textprops=dict(fontsize=8.8, fontweight="bold", color="#1E293B"))
    ax1.set_title("Domestic Credit Card ($260.3B)\nRefreshed FICO Mix (Q3 2026)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.text(0, 0, "3.98%\nQ3 NCO", ha="center", va="center", fontsize=10, fontweight="bold", color=NAVY)

    ax2.pie([49, 19, 32], labels=["Prime\n(FICO > 660): 49%", "Near-Prime\n(621–660): 19%", "Subprime\n(FICO ≤ 620): 32%"],
            colors=[BLUE, AMBER, CRIMSON], startangle=140, wedgeprops=dict(width=0.45, edgecolor="white", lw=2),
            textprops=dict(fontsize=8.6, fontweight="bold", color="#1E293B"))
    ax2.set_title("Auto Finance ($92.9B)\nOrigination FICO Mix (Q3 2026)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.text(0, 0, "1.59%\nQ3 NCO", ha="center", va="center", fontsize=10, fontweight="bold", color=NAVY)

    fig.suptitle("Capital One Underwriting Risk Segmentation & CECL Allowance Context (Q3 2026)",
                 fontsize=12, fontweight="bold", color=NAVY, y=0.99)
    fig.text(0.01, 0.01, "Source: COF Q3 2026 Financial Supplement (Tables 10 & 11). Consolidated CECL Allowance = $22.7B (4.92% of HFI loans).",
             fontsize=7.5, color=SLATE, style="italic")
    save_fig(fig, "chart_10_fico_credit_mix.png")

# --- CHART 11: PPNR, Credit Provision & GAAP Net Income to Common ---
def make_chart_11():
    ppnr = [v / 1000 for v in row_vals(ws_is, 23)]
    prov = [v / 1000 for v in row_vals(ws_is, 14)]
    ni = [v / 1000 for v in row_vals(ws_is, 30)]
    x = np.arange(len(ANN_LBLS))
    w = 0.27

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.bar(x - w, ppnr, width=w, color=NAVY, label="Pre-Provision Net Revenue (PPNR)")
    ax.bar(x, prov, width=w, color=CRIMSON, alpha=0.85, label="Provision for Credit Losses (incl. FY25 Day-2 CECL)")
    ax.bar(x + w, ni, width=w, color=TEAL, label="GAAP Net Income Available to Common")
    ax.axhline(0, color="#334155", lw=0.8)
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax.annotate("FY25 Day-2 CECL\n$8.8B Discover Build", xy=(4, 20.7), xytext=(2.4, 27.5),
                fontsize=7.8, fontweight="bold", color=CRIMSON,
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=0.9),
                bbox=dict(boxstyle="round,pad=0.25", fc="#FEF2F2", ec=CRIMSON, lw=0.7))
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(-4, 42)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    style_ax(ax, "Earnings Power Bridge: PPNR, Credit Provision & GAAP Net Income (FY21A–FY31E)",
             "PPNR scales to $30.2B (FY27E) and $36.4B (FY31E), absorbing through-cycle credit costs to drive $13.9B GAAP NI",
             "$ Billions")
    save_fig(fig, "chart_11_ppnr_provision_ni.png")

# --- CHART 12: GAAP Efficiency Ratio & Marketing Investment ---
def make_chart_12():
    eff = [v * 100 for v in row_vals(ws_is, 36)]
    opeff = [v * 100 for v in row_vals(ws_is, 37)]
    mktg = [v / 1000 for v in row_vals(ws_is, 17)]
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.bar(x, mktg, width=0.52, color="#CBD5E1", label="Marketing Expense ($B, Right Axis -> Left Scale Bar)")
    ax.set_ylabel("Marketing Expense ($ Billions)", fontsize=9, color=SLATE, fontweight="bold")
    ax.set_ylim(0, 14)

    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, eff, color=NAVY, marker="o", lw=2.4, label="GAAP Efficiency Ratio (%)")
    ax2.plot(x, opeff, color=TEAL, marker="s", lw=2.2, ls="--", label="Operating Efficiency Ratio ex-Marketing (%)")
    for i, (e, oe) in enumerate(zip(eff, opeff)):
        ax2.text(i, e + 0.9, f"{e:.1f}%", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
        ax2.text(i, oe - 2.1, f"{oe:.1f}%", ha="center", fontsize=7.4, fontweight="bold", color=TEAL)
    ax2.set_ylim(34, 64)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Efficiency Ratio (%)", fontsize=9, color=NAVY, fontweight="bold")
    ax2.grid(False)

    ax.axvline(4.5, color=SLATE, ls="--", lw=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax2.legend(h2 + h1, l2 + l1, loc="lower left", frameon=True, facecolor="white", fontsize=8.2)
    style_ax(ax, "Operating Leverage: GAAP Efficiency Ratio & Marketing Investment (FY21A–FY31E)",
             "Discover synergies drive GAAP efficiency from 57.1% (FY25A) to 50.5% (FY31E) despite elevated $7.3B FY27E marketing",
             "Marketing Expense ($ Billions)")
    save_fig(fig, "chart_12_efficiency_ratio.png")

for fn in [make_chart_01, make_chart_02, make_chart_03, make_chart_04, make_chart_05, make_chart_06,
           make_chart_07, make_chart_08, make_chart_09, make_chart_10, make_chart_11, make_chart_12]:
    fn()
print("Part 1 (12 charts) generated successfully.")
