#!/usr/bin/env python3
"""Fetch live yfinance market, benchmark, and peer data for CRL."""
from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import pandas as pd
import yfinance as yf

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/CRL/data")

def main() -> None:
    print("=== 1. Fetching 5Y daily price histories ===")
    for sym, out_csv in [
        ("CRL", "crl_5y.csv"),
        ("^GSPC", "gspc_5y.csv"),
        ("SPY", "spy_5y.csv"),
        ("XLV", "xlv_5y.csv"),
        ("^TNX", "tnx_5y.csv"),
    ]:
        t = yf.Ticker(sym)
        df = t.history(period="5y", interval="1d", auto_adjust=False)
        df.to_csv(DATA_DIR / out_csv)
        last_close = float(df["Close"].iloc[-1]) if len(df) else None
        last_dt = str(df.index[-1].date()) if len(df) else None
        print(f"  {sym:6s} -> {out_csv:12s} | rows={len(df)} | last={last_close:.4f} ({last_dt})")

    # Compute 5Y monthly OLS beta of CRL vs ^GSPC (and Blume adjusted)
    crl_m = yf.Ticker("CRL").history(period="5y", interval="1mo", auto_adjust=True)["Close"].pct_change().dropna()
    spx_m = yf.Ticker("^GSPC").history(period="5y", interval="1mo", auto_adjust=True)["Close"].pct_change().dropna()
    crl_m.index = crl_m.index.tz_localize(None).to_period("M")
    spx_m.index = spx_m.index.tz_localize(None).to_period("M")
    aligned = pd.concat([crl_m.rename("crl"), spx_m.rename("spx")], axis=1).dropna()
    cov = np.cov(aligned["crl"], aligned["spx"], ddof=1)
    raw_beta = float(cov[0, 1] / cov[1, 1])
    blume_beta = (2.0 / 3.0) * raw_beta + (1.0 / 3.0) * 1.0
    print(f"\n  5Y Monthly Beta ({len(aligned)} months): Raw OLS={raw_beta:.4f} | Blume={blume_beta:.4f}")

    print("\n=== 2. Fetching CRL + Peer Live Market & Multiples ===")
    tickers = ["CRL", "IQV", "ICLR", "MEDP", "LH", "DGX", "TMO", "DHR", "WAT", "A", "CERT", "LONN.SW", "RVTY", "MTD"]
    market_data = {
        "_beta_calc": {
            "months": len(aligned),
            "raw_5y_monthly_beta": raw_beta,
            "blume_adjusted_beta": blume_beta,
        }
    }
    for tk in tickers:
        try:
            t = yf.Ticker(tk)
            info = t.info or {}
            hist_1y = t.history(period="1y", auto_adjust=False)
            last_close = float(hist_1y["Close"].iloc[-1]) if len(hist_1y) else info.get("regularMarketPrice")
            last_date = str(hist_1y.index[-1].date()) if len(hist_1y) else None
            hi_52w = float(hist_1y["High"].max()) if len(hist_1y) else info.get("fiftyTwoWeekHigh")
            lo_52w = float(hist_1y["Low"].min()) if len(hist_1y) else info.get("fiftyTwoWeekLow")
            market_data[tk] = {
                "shortName": info.get("shortName"),
                "longName": info.get("longName"),
                "currency": info.get("currency"),
                "exchange": info.get("exchange"),
                "last_close": last_close,
                "last_date": last_date,
                "previousClose": info.get("previousClose"),
                "regularMarketPrice": info.get("regularMarketPrice"),
                "52w_high": hi_52w,
                "52w_low": lo_52w,
                "marketCap": info.get("marketCap"),
                "enterpriseValue": info.get("enterpriseValue"),
                "sharesOutstanding": info.get("sharesOutstanding"),
                "impliedSharesOutstanding": info.get("impliedSharesOutstanding"),
                "beta_yf": info.get("beta"),
                "totalRevenue": info.get("totalRevenue"),
                "ebitda": info.get("ebitda"),
                "totalDebt": info.get("totalDebt"),
                "totalCash": info.get("totalCash"),
                "trailingPE": info.get("trailingPE"),
                "forwardPE": info.get("forwardPE"),
                "trailingEps": info.get("trailingEps"),
                "forwardEps": info.get("forwardEps"),
                "enterpriseToRevenue": info.get("enterpriseToRevenue"),
                "enterpriseToEbitda": info.get("enterpriseToEbitda"),
                "grossMargins": info.get("grossMargins"),
                "ebitdaMargins": info.get("ebitdaMargins"),
                "operatingMargins": info.get("operatingMargins"),
                "revenueGrowth": info.get("revenueGrowth"),
                "targetMeanPrice": info.get("targetMeanPrice"),
                "targetHighPrice": info.get("targetHighPrice"),
                "targetLowPrice": info.get("targetLowPrice"),
                "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
                "recommendationKey": info.get("recommendationKey"),
                "dividendYield": info.get("dividendYield"),
            }
            mcap_b = (info.get("marketCap") or 0) / 1e9
            print(f"  {tk:8s} | px={last_close:8.2f} ({last_date}) | MCap=${mcap_b:6.1f}B | EV/Rev={info.get('enterpriseToRevenue')} | EV/EBITDA={info.get('enterpriseToEbitda')} | FwdPE={info.get('forwardPE')} | Beta={info.get('beta')}")
        except Exception as e:
            print(f"  WARN peer {tk}: {e}")

    # CHF/USD FX and ^TNX
    chf = yf.Ticker("CHFUSD=X").history(period="5d")
    if len(chf):
        market_data["CHFUSD=X"] = {"last_close": float(chf["Close"].iloc[-1]), "last_date": str(chf.index[-1].date())}
    tnx = yf.Ticker("^TNX").history(period="1mo")
    if len(tnx):
        market_data["^TNX"] = {"last_close": float(tnx["Close"].iloc[-1]), "last_date": str(tnx.index[-1].date())}
    print(f"\n  ^TNX: {market_data.get('^TNX')} | CHFUSD=X: {market_data.get('CHFUSD=X')}")

    (DATA_DIR / "market_and_peers.json").write_text(json.dumps(market_data, indent=2), encoding="utf-8")
    print("DONE saving market_and_peers.json")

if __name__ == "__main__":
    main()
