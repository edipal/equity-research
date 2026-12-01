#!/usr/bin/env python3
"""Fetch verified peer comparable metrics from yfinance for EXPE initiation comps table."""

import json
from pathlib import Path
import yfinance as yf

OUT = Path("research/companies/EXPE/data/peer_comps_verified.json")
PEERS = ["EXPE", "BKNG", "ABNB", "TCOM", "TRIP", "MMYT", "UBER", "DASH", "MAR", "HLT"]


def main():
    fx_cny_hist = yf.Ticker("CNY=X").history(period="5d")
    fx_cny = float(fx_cny_hist["Close"].iloc[-1]) if len(fx_cny_hist) else 7.25
    fx_inr_hist = yf.Ticker("INR=X").history(period="5d")
    fx_inr = float(fx_inr_hist["Close"].iloc[-1]) if len(fx_inr_hist) else 84.5

    results = {}
    for t in PEERS:
        tk = yf.Ticker(t)
        info = tk.info or {}
        qinc = tk.quarterly_income_stmt
        bs = tk.quarterly_balance_sheet
        cf = tk.quarterly_cashflow

        def q_sum(df, names):
            if df is None or df.empty:
                return None
            for n in names:
                if n in df.index:
                    vals = df.loc[n].dropna().iloc[:4]
                    if len(vals) == 4:
                        return float(vals.sum()) / 1e6
            return None

        def bs_last(df, names):
            if df is None or df.empty:
                return None
            for n in names:
                if n in df.index:
                    vals = df.loc[n].dropna()
                    if len(vals):
                        return float(vals.iloc[0]) / 1e6
            return None

        fin_ccy = info.get("financialCurrency", "USD")
        fx = fx_cny if fin_ccy == "CNY" else (fx_inr if fin_ccy == "INR" else 1.0)

        def to_usd(x):
            return None if x is None else x / fx

        ltm_rev = to_usd(q_sum(qinc, ["Total Revenue", "Operating Revenue"]))
        ltm_gp = to_usd(q_sum(qinc, ["Gross Profit"]))
        ltm_ebit = to_usd(q_sum(qinc, ["Operating Income", "EBIT"]))
        ltm_da = to_usd(q_sum(cf, ["Depreciation And Amortization", "Depreciation Amortization Depletion", "Depreciation"]))
        ltm_sbc = to_usd(q_sum(cf, ["Stock Based Compensation"])) or 0.0
        ltm_ni = to_usd(q_sum(qinc, ["Net Income Common Stockholders", "Net Income"]))
        ltm_cfo = to_usd(q_sum(cf, ["Operating Cash Flow"]))
        ltm_capex = to_usd(q_sum(cf, ["Capital Expenditure"]))
        ltm_fcf = (ltm_cfo + ltm_capex) if (ltm_cfo is not None and ltm_capex is not None) else None
        ltm_gaap_ebitda = (ltm_ebit + ltm_da) if (ltm_ebit is not None and ltm_da is not None) else None
        ltm_adj_ebitda = (ltm_gaap_ebitda + ltm_sbc) if ltm_gaap_ebitda is not None else None

        cash = to_usd(bs_last(bs, ["Cash Cash Equivalents And Short Term Investments", "Cash And Cash Equivalents"]))
        debt = to_usd(bs_last(bs, ["Total Debt"]))
        nci = to_usd(bs_last(bs, ["Minority Interest"])) or 0.0
        pref = to_usd(bs_last(bs, ["Preferred Stock"])) or 0.0

        # Fallback to info if quarterly missing
        if ltm_rev is None and info.get("totalRevenue"):
            ltm_rev = info["totalRevenue"] / (1e6 * fx)
        if cash is None and info.get("totalCash"):
            cash = info["totalCash"] / (1e6 * fx)
        if debt is None and info.get("totalDebt"):
            debt = info["totalDebt"] / (1e6 * fx)

        # Forward estimates
        try:
            rev_est = tk.revenue_estimate
            eps_est = tk.earnings_estimate
            cur_yr_rev = float(rev_est.loc["0y", "avg"]) / (1e6 * fx) if (rev_est is not None and "0y" in rev_est.index) else None
            ntm_rev = float(rev_est.loc["+1y", "avg"]) / (1e6 * fx) if (rev_est is not None and "+1y" in rev_est.index) else None
            cur_yr_eps = float(eps_est.loc["0y", "avg"]) if (eps_est is not None and "0y" in eps_est.index) else None
            ntm_eps = float(eps_est.loc["+1y", "avg"]) if (eps_est is not None and "+1y" in eps_est.index) else None
            rev_growth_fwd = float(rev_est.loc["+1y", "growth"]) if (rev_est is not None and "+1y" in rev_est.index) else None
        except Exception:
            cur_yr_rev = ntm_rev = cur_yr_eps = ntm_eps = rev_growth_fwd = None

        hist = tk.history(period="5d")
        px = float(hist["Close"].iloc[-1]) if len(hist) else None
        px_date = str(hist.index[-1].date()) if len(hist) else None
        mcap = (info.get("marketCap") or 0.0) / 1e6
        fwd_pe = info.get("forwardPE")
        fwd_eps = info.get("forwardEps")
        if fin_ccy == "CNY" and ntm_eps is not None and ntm_eps > 20:
            ntm_eps_usd = ntm_eps / fx
        else:
            ntm_eps_usd = ntm_eps

        results[t] = {
            "name": info.get("shortName"),
            "price": px,
            "price_date": px_date,
            "fin_ccy": fin_ccy,
            "fx": fx,
            "marketCap_M": mcap,
            "debt_M": debt,
            "cash_M": cash,
            "nci_M": nci,
            "pref_M": pref,
            "ev_calc_M": mcap + (debt or 0) + (pref or 0) + (nci or 0) - (cash or 0),
            "ltm_rev_M": ltm_rev,
            "ltm_gp_M": ltm_gp,
            "ltm_ebit_M": ltm_ebit,
            "ltm_da_M": ltm_da,
            "ltm_sbc_M": ltm_sbc,
            "ltm_gaap_ebitda_M": ltm_gaap_ebitda,
            "ltm_adj_ebitda_M": ltm_adj_ebitda,
            "ltm_ni_M": ltm_ni,
            "ltm_cfo_M": ltm_cfo,
            "ltm_capex_M": ltm_capex,
            "ltm_fcf_M": ltm_fcf,
            "ltm_post_sbc_fcf_M": (ltm_fcf - ltm_sbc) if ltm_fcf is not None else None,
            "cur_yr_rev_M": cur_yr_rev,
            "ntm_rev_M": ntm_rev,
            "rev_growth_fwd": rev_growth_fwd,
            "cur_yr_eps": cur_yr_eps,
            "ntm_eps": ntm_eps,
            "ntm_eps_usd": ntm_eps_usd,
            "forwardPE_yf": fwd_pe,
            "forwardEps_yf": fwd_eps,
            "revenueGrowth_yf": info.get("revenueGrowth"),
            "grossMargins_yf": info.get("grossMargins"),
            "ebitdaMargins_yf": info.get("ebitdaMargins"),
            "beta": info.get("beta"),
        }
        r = results[t]
        ev_g = r["ev_calc_M"] / r["ltm_gaap_ebitda_M"] if (r["ltm_gaap_ebitda_M"] and r["ltm_gaap_ebitda_M"] > 0) else 0
        ev_a = r["ev_calc_M"] / r["ltm_adj_ebitda_M"] if (r["ltm_adj_ebitda_M"] and r["ltm_adj_ebitda_M"] > 0) else 0
        print(
            f"{t:5s} | Px={px:7.2f} | MCap={mcap:9.0f} | EV={r['ev_calc_M']:9.0f} | "
            f"Rev={r['ltm_rev_M'] or 0:7.0f} | GAAP_EB={r['ltm_gaap_ebitda_M'] or 0:6.0f} ({ev_g:4.1f}x) | "
            f"Adj_EB={r['ltm_adj_ebitda_M'] or 0:6.0f} ({ev_a:4.1f}x) | PostSBC_FCF={r['ltm_post_sbc_fcf_M'] or 0:6.0f} | "
            f"FwdPE={fwd_pe or 0:5.1f}x | FwdRev={ntm_rev or 0:7.0f} | g={rev_growth_fwd}"
        )

    OUT.write_text(json.dumps(results, indent=2))
    print(f"\nSaved {OUT}")


if __name__ == "__main__":
    main()
