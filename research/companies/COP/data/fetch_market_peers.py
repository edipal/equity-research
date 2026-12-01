#!/usr/bin/env python3
"""Fetch live yfinance market, commodity, benchmark, and peer financials for COP comps."""

import json
from pathlib import Path
import pandas as pd
import yfinance as yf

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/COP/data")


def fetch_market_and_peers():
    hist_tickers = {
        "COP": "cop_history.csv",
        "^GSPC": "gspc_history.csv",
        "XLE": "xle_history.csv",
        "XOP": "xop_history.csv",
        "^TNX": "tnx_history.csv",
        "CL=F": "cl_f_history.csv",
        "BZ=F": "bz_f_history.csv",
        "NG=F": "ng_f_history.csv",
    }
    summary = {}
    for sym, fname in hist_tickers.items():
        df = pd.read_csv(DATA_DIR / fname, index_col=0, parse_dates=True)
        df.index = pd.to_datetime(df.index, utc=True)
        df_sub = df[df.index.strftime("%Y-%m-%d") <= "2026-11-28"]
        last_dt = df_sub.index[-1].strftime("%Y-%m-%d")
        last_close = float(df_sub["Close"].iloc[-1])
        w52 = df_sub.tail(252)
        ytd_2026 = df_sub[df_sub.index.strftime("%Y-%m-%d") >= "2026-01-01"]
        yr_2025 = df_sub[(df_sub.index.strftime("%Y-%m-%d") >= "2025-01-01") & (df_sub.index.strftime("%Y-%m-%d") <= "2025-12-31")]
        summary[sym] = {
            "last_date": last_dt,
            "last_close": last_close,
            "high_52w": float(w52["High"].max()),
            "low_52w": float(w52["Low"].min()),
            "avg_2025": float(yr_2025["Close"].mean()) if len(yr_2025) else None,
            "avg_2026_ytd": float(ytd_2026["Close"].mean()) if len(ytd_2026) else None,
            "rows": len(df),
        }
        print(f"  {sym:6s} | last={last_dt} close={last_close:.2f} | 52W={summary[sym]['low_52w']:.2f}-{summary[sym]['high_52w']:.2f} | 2025avg={summary[sym]['avg_2025']:.2f} | 2026YTDavg={summary[sym]['avg_2026_ytd']:.2f}")

    # Compute 5Y monthly beta for COP vs ^GSPC
    cop_df = pd.read_csv(DATA_DIR / "cop_history.csv", index_col=0, parse_dates=True)
    spx_df = pd.read_csv(DATA_DIR / "gspc_history.csv", index_col=0, parse_dates=True)
    cop_df.index = pd.to_datetime(cop_df.index, utc=True)
    spx_df.index = pd.to_datetime(spx_df.index, utc=True)
    cop_m = cop_df["Adj Close"].resample("ME").last().pct_change().dropna()
    spx_m = spx_df["Adj Close"].resample("ME").last().pct_change().dropna()
    joined = pd.concat([cop_m.rename("cop"), spx_m.rename("spx")], axis=1).dropna().tail(60)
    raw_beta = float(joined["cop"].cov(joined["spx"]) / joined["spx"].var())
    blume_beta = (2.0 / 3.0) * raw_beta + (1.0 / 3.0) * 1.0
    summary["cop_beta_5y_monthly"] = {
        "months": len(joined),
        "raw_beta": raw_beta,
        "blume_beta": blume_beta,
    }
    print(f"\n  COP 5Y Monthly Raw Beta = {raw_beta:.4f} | Blume Adjusted Beta = {blume_beta:.4f}")

    # Peers: COP + requested peers + check OVV / EQT / PR as replacement if CTRA delisted
    peers = ["COP", "EOG", "FANG", "DVN", "OXY", "APA", "CTRA", "OVV", "CNQ", "XOM", "CVX", "SHEL"]
    peer_data = {}
    for sym in peers:
        try:
            t = yf.Ticker(sym)
            info = t.info or {}
            hist = t.history(period="1mo", auto_adjust=False)
            if hist is None or len(hist) == 0:
                print(f"  PEER {sym:5s} | NO PRICE DATA (possibly delisted/acquired)")
                peer_data[sym] = {"ticker": sym, "status": "delisted_or_no_data"}
                continue
            hist.index = pd.to_datetime(hist.index, utc=True)
            hist_sub = hist[hist.index.strftime("%Y-%m-%d") <= "2026-11-28"]
            close_27 = float(hist_sub["Close"].iloc[-1]) if len(hist_sub) else info.get("currentPrice")
            close_dt = hist_sub.index[-1].strftime("%Y-%m-%d") if len(hist_sub) else None

            # Extract LTM interest expense, exploration expense, capex, CFO, D&A from quarterly financials if available
            ltm_interest = None
            ltm_capex = None
            ltm_cfo = None
            ltm_exploration = None
            ltm_da = None
            ltm_tax = None
            ltm_ebit = None
            ltm_rev = None
            ltm_ni = None
            q_bs_debt = None
            q_bs_cash = None
            q_bs_pref = None
            q_bs_nci = None
            try:
                qis = t.quarterly_income_stmt
                if qis is not None and qis.shape[1] >= 4:
                    q4 = qis.iloc[:, :4]
                    def get_sum(names):
                        for nm in names:
                            if nm in q4.index:
                                s = q4.loc[nm].dropna()
                                if len(s) >= 3:
                                    return float(s.sum())
                        return None
                    ltm_rev = get_sum(["Total Revenue", "Operating Revenue"])
                    ltm_ebit = get_sum(["Operating Income", "EBIT"])
                    ltm_interest = get_sum(["Interest Expense", "Interest Expense Non Operating"])
                    ltm_tax = get_sum(["Tax Provision"])
                    ltm_ni = get_sum(["Net Income", "Net Income Common Stockholders"])
                qcf = t.quarterly_cashflow
                if qcf is not None and qcf.shape[1] >= 4:
                    c4 = qcf.iloc[:, :4]
                    def get_csum(names):
                        for nm in names:
                            if nm in c4.index:
                                s = c4.loc[nm].dropna()
                                if len(s) >= 3:
                                    return float(s.sum())
                        return None
                    ltm_cfo = get_csum(["Operating Cash Flow", "Cash Flow From Continuing Operating Activities"])
                    ltm_capex = get_csum(["Capital Expenditure", "Purchase Of PPE"])
                    ltm_da = get_csum(["Depreciation And Amortization", "Depreciation Amortization Depletion"])
                qbs = t.quarterly_balance_sheet
                if qbs is not None and qbs.shape[1] >= 1:
                    b0 = qbs.iloc[:, 0]
                    def get_b(names):
                        for nm in names:
                            if nm in b0.index and pd.notna(b0.loc[nm]):
                                return float(b0.loc[nm])
                        return None
                    q_bs_debt = get_b(["Total Debt"])
                    q_bs_cash = get_b(["Cash Cash Equivalents And Short Term Investments", "Cash And Cash Equivalents"])
                    q_bs_pref = get_b(["Preferred Stock", "Preferred Stock Equity"])
                    q_bs_nci = get_b(["Minority Interest"])
            except Exception as e:
                print(f"    (fin stmt partial for {sym}: {e})")

            peer_data[sym] = {
                "ticker": sym,
                "status": "active",
                "shortName": info.get("shortName"),
                "longName": info.get("longName"),
                "currency": info.get("currency"),
                "financialCurrency": info.get("financialCurrency"),
                "close_date": close_dt,
                "close_price": close_27,
                "fiftyTwoWeekLow": info.get("fiftyTwoWeekLow"),
                "fiftyTwoWeekHigh": info.get("fiftyTwoWeekHigh"),
                "marketCap": info.get("marketCap"),
                "enterpriseValue": info.get("enterpriseValue"),
                "sharesOutstanding": info.get("sharesOutstanding"),
                "beta": info.get("beta"),
                "dividendRate": info.get("dividendRate"),
                "dividendYield": info.get("dividendYield"),
                "totalRevenue": info.get("totalRevenue"),
                "ebitda": info.get("ebitda"),
                "operatingCashflow": info.get("operatingCashflow"),
                "freeCashflow": info.get("freeCashflow"),
                "netIncomeToCommon": info.get("netIncomeToCommon"),
                "totalDebt": info.get("totalDebt"),
                "totalCash": info.get("totalCash"),
                "trailingPE": info.get("trailingPE"),
                "forwardPE": info.get("forwardPE"),
                "trailingEps": info.get("trailingEps"),
                "forwardEps": info.get("forwardEps"),
                "enterpriseToRevenue": info.get("enterpriseToRevenue"),
                "enterpriseToEbitda": info.get("enterpriseToEbitda"),
                "revenueGrowth": info.get("revenueGrowth"),
                "ebitdaMargins": info.get("ebitdaMargins"),
                "operatingMargins": info.get("operatingMargins"),
                "profitMargins": info.get("profitMargins"),
                "returnOnEquity": info.get("returnOnEquity"),
                "targetMeanPrice": info.get("targetMeanPrice"),
                "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
                "recommendationKey": info.get("recommendationKey"),
                "ltm_q_rev": ltm_rev,
                "ltm_q_ebit": ltm_ebit,
                "ltm_q_interest": ltm_interest,
                "ltm_q_tax": ltm_tax,
                "ltm_q_ni": ltm_ni,
                "ltm_q_cfo": ltm_cfo,
                "ltm_q_capex": ltm_capex,
                "ltm_q_da": ltm_da,
                "q_bs_debt": q_bs_debt,
                "q_bs_cash": q_bs_cash,
                "q_bs_pref": q_bs_pref,
                "q_bs_nci": q_bs_nci,
            }
            print(f"  PEER {sym:5s} | finCcy={info.get('financialCurrency')} | px={close_27:.2f} | mcap=${(info.get('marketCap') or 0)/1e9:.1f}B | ev=${(info.get('enterpriseValue') or 0)/1e9:.1f}B | ev/ebitda={info.get('enterpriseToEbitda')} | fwdPE={info.get('forwardPE')} | cfo={(info.get('operatingCashflow') or 0)/1e9:.1f}B")
        except Exception as e:
            print(f"  PEER {sym:5s} | ERROR: {e}")

    # Also grab CADUSD FX rate for CNQ if financialCurrency == CAD
    try:
        fx = yf.Ticker("CADUSD=X").history(period="1mo")
        fx.index = pd.to_datetime(fx.index, utc=True)
        fx_sub = fx[fx.index.strftime("%Y-%m-%d") <= "2026-11-28"]
        cad_usd = float(fx_sub["Close"].iloc[-1])
        summary["CADUSD=X"] = {"last_date": fx_sub.index[-1].strftime("%Y-%m-%d"), "last_close": cad_usd}
        print(f"  FX CADUSD=X = {cad_usd:.4f}")
    except Exception as e:
        print(f"  FX error: {e}")

    out = {"benchmarks": summary, "peers": peer_data}
    (DATA_DIR / "market_peers_raw.json").write_text(json.dumps(out, indent=2), encoding="utf-8")
    print("Saved market_peers_raw.json")


if __name__ == "__main__":
    fetch_market_and_peers()
