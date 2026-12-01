#!/usr/bin/env python3
"""Retry SBUX/XLY/^GSPC yfinance + compute 5Y beta + extract FY2022-FY2026 full 5Y statements, segments, stores, and DEF 14A governance."""

import json
import re
from pathlib import Path
import numpy as np
import pandas as pd
import yfinance as yf

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/SBUX/data")

def fetch_missing_market():
    mp = json.loads((DATA_DIR / "market_and_peers.json").read_text())
    # Retry SBUX info and XLY / ^GSPC history
    for sym, fname in [("XLY", "xly_5y.csv"), ("^GSPC", "sp500_5y.csv")]:
        df = yf.download(sym, start="2021-11-26", end="2026-11-30", auto_adjust=False, progress=False)
        if isinstance(df.columns, pd.MultiIndex):
            df.columns = [c[0] for c in df.columns]
        if len(df) > 0:
            df.to_csv(DATA_DIR / fname)
            print(f"Downloaded {sym}: {len(df)} rows, last={df.index[-1].strftime('%Y-%m-%d')} close={df['Close'].iloc[-1]:.2f}")
        else:
            print(f"WARN {sym} empty")

    info = {}
    for attempt in range(3):
        try:
            t = yf.Ticker("SBUX")
            info = t.info or {}
            if info:
                break
        except Exception as e:
            print(f"  SBUX info attempt {attempt+1} err: {e}")
    hist_sbux = pd.read_csv(DATA_DIR / "sbux_history_5y.csv", index_col=0, parse_dates=True)
    # 52W range ending 2026-11-27
    one_yr = hist_sbux.loc["2025-11-27":"2026-11-27"]
    w52_high = float(one_yr["High"].max())
    w52_low = float(one_yr["Low"].min())
    w52_high_close = float(one_yr["Close"].max())
    w52_low_close = float(one_yr["Close"].min())
    last_close = float(hist_sbux["Close"].iloc[-1])
    last_date = hist_sbux.index[-1].strftime("%Y-%m-%d")

    # Compute 5Y monthly raw beta vs SPY (Adj Close / Close)
    hist_spy = pd.read_csv(DATA_DIR / "spy_5y.csv", index_col=0, parse_dates=True)
    col_s = "Adj Close" if "Adj Close" in hist_sbux.columns else "Close"
    col_m = "Adj Close" if "Adj Close" in hist_spy.columns else "Close"
    m_sbux = hist_sbux[col_s].resample("ME").last().pct_change().dropna()
    m_spy = hist_spy[col_m].resample("ME").last().pct_change().dropna()
    aligned = pd.concat([m_sbux.rename("sbux"), m_spy.rename("spy")], axis=1).dropna()
    cov = np.cov(aligned["sbux"], aligned["spy"])
    raw_beta = float(cov[0, 1] / cov[1, 1])
    blume_beta = (2.0 / 3.0) * raw_beta + (1.0 / 3.0) * 1.0
    yf_beta = info.get("beta")

    mp["SBUX"] = {
        "shortName": info.get("shortName", "Starbucks Corporation"),
        "longName": info.get("longName", "Starbucks Corporation"),
        "currency": info.get("currency", "USD"),
        "financialCurrency": info.get("financialCurrency", "USD"),
        "lastClose": last_close,
        "lastDate": last_date,
        "w52HighIntraday": w52_high,
        "w52LowIntraday": w52_low,
        "w52HighClose": w52_high_close,
        "w52LowClose": w52_low_close,
        "fiftyTwoWeekHigh": info.get("fiftyTwoWeekHigh"),
        "fiftyTwoWeekLow": info.get("fiftyTwoWeekLow"),
        "marketCap": info.get("marketCap"),
        "enterpriseValue": info.get("enterpriseValue"),
        "sharesOutstanding": info.get("sharesOutstanding"),
        "beta_yfinance": yf_beta,
        "beta_5y_monthly_raw": round(raw_beta, 4),
        "beta_5y_monthly_blume": round(blume_beta, 4),
        "beta_obs_months": len(aligned),
        "trailingPE": info.get("trailingPE"),
        "forwardPE": info.get("forwardPE"),
        "trailingEps": info.get("trailingEps"),
        "forwardEps": info.get("forwardEps"),
        "dividendYield": info.get("dividendYield"),
        "dividendRate": info.get("dividendRate"),
        "targetMeanPrice": info.get("targetMeanPrice"),
        "targetHighPrice": info.get("targetHighPrice"),
        "targetLowPrice": info.get("targetLowPrice"),
        "recommendationKey": info.get("recommendationKey"),
        "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
    }

    # Also record exact 2026-11-27 close & 10Y yield
    tnx = pd.read_csv(DATA_DIR / "tnx_5y.csv", index_col=0, parse_dates=True)
    xly = pd.read_csv(DATA_DIR / "xly_5y.csv", index_col=0, parse_dates=True)
    mp["_benchmarks"] = {
        "valuation_date": last_date,
        "tnx_close_pct": float(tnx["Close"].iloc[-1]),
        "tnx_date": tnx.index[-1].strftime("%Y-%m-%d"),
        "spy_close": float(hist_spy["Close"].iloc[-1]),
        "xly_close": float(xly["Close"].iloc[-1]),
        "spy_1y_return": float(hist_spy["Close"].iloc[-1] / hist_spy.loc["2025-11-26":]["Close"].iloc[0] - 1.0),
        "xly_1y_return": float(xly["Close"].iloc[-1] / xly.loc["2025-11-26":]["Close"].iloc[0] - 1.0),
        "sbux_1y_return": float(hist_sbux["Close"].iloc[-1] / hist_sbux.loc["2025-11-26":]["Close"].iloc[0] - 1.0),
    }

    # Also grab peer financial details (forward revenue, forward EBITDA if available, exact 2026-11-27 closes, debt/cash/EV)
    peer_tickers = ["MCD", "CMG", "YUM", "QSR", "DPZ", "DRI", "WING", "BROS", "LKNCY", "DNUT", "CAVA"]
    try:
        peer_closes = yf.download(peer_tickers, start="2026-11-24", end="2026-11-29", auto_adjust=False, progress=False)["Close"]
        for p in peer_tickers:
            if p in mp:
                try:
                    px_27 = float(peer_closes[p].dropna().iloc[-1])
                    mp[p]["close_2026_11_27"] = px_27
                except Exception:
                    pass
    except Exception as e:
        print("WARN peer_closes:", e)
    for p in peer_tickers:
        if p in mp:
            try:
                tk = yf.Ticker(p)
                rev_est = tk.revenue_estimate
                if rev_est is not None and not rev_est.empty:
                    mp[p]["rev_est_0y"] = float(rev_est.loc["0y", "avg"]) if "0y" in rev_est.index else None
                    mp[p]["rev_est_1y"] = float(rev_est.loc["+1y", "avg"]) if "+1y" in rev_est.index else None
                    mp[p]["rev_growth_1y"] = float(rev_est.loc["+1y", "growth"]) if "+1y" in rev_est.index else None
                earn_est = tk.earnings_estimate
                if earn_est is not None and not earn_est.empty:
                    mp[p]["eps_est_0y"] = float(earn_est.loc["0y", "avg"]) if "0y" in earn_est.index else None
                    mp[p]["eps_est_1y"] = float(earn_est.loc["+1y", "avg"]) if "+1y" in earn_est.index else None
            except Exception:
                pass

    (DATA_DIR / "market_and_peers.json").write_text(json.dumps(mp, indent=2), encoding="utf-8")
    print("\n=== SBUX MARKET SNAPSHOT (2026-11-27) ===")
    print(json.dumps(mp["SBUX"], indent=2))
    print("\n=== BENCHMARKS ===")
    print(json.dumps(mp["_benchmarks"], indent=2))


def extract_fy22_fy23_and_def14a():
    # Extract FY2022 and FY2023 statements + segments + geographies + stores from 10K_20240929.txt
    txt24 = (DATA_DIR / "10K_20240929.txt").read_text(encoding="utf-8")
    lines24 = txt24.splitlines()
    out = []
    out.append("=== 10K_20240929 KEY SECTIONS ===")
    for pat, label, span in [
        (r"^CONSOLIDATED STATEMENTS OF EARNINGS$", "IS FY22-FY24", 130),
        (r"^CONSOLIDATED BALANCE SHEETS$", "BS FY23-FY24", 150),
        (r"^CONSOLIDATED STATEMENTS OF CASH FLOWS$", "CF FY22-FY24", 180),
        (r"^Information by geographic area", "GEOGRAPHY FY22-FY24", 60),
        (r"^Consolidated revenue mix by product type", "PRODUCT MIX FY22-FY24", 55),
        (r"^Fiscal 2023$", "SEGMENTS FY23", 75),
        (r"^Fiscal 2022$", "SEGMENTS FY22", 75),
    ]:
        rx = re.compile(pat, re.I)
        for i, l in enumerate(lines24):
            if rx.search(l):
                out.append(f"\n--- {label} (L{i+1}) ---")
                out.extend(lines24[i:i+span])
                break

    # Also grab FY2022-FY2025 comparable store sales and store counts from 10K_20240929 & 10K_20250928
    txt25 = (DATA_DIR / "10K_20250928.txt").read_text(encoding="utf-8")
    lines25 = txt25.splitlines()
    for name, lns in [("10K_2024", lines24), ("10K_2025", lines25)]:
        for i, l in enumerate(lns):
            if re.search(r"Company-operated and Licensed Store Summary|Company-operated store data|Licensed store data|Store Data", l, re.I):
                if i > 2000 and i < 4500:
                    out.append(f"\n--- {name} STORE SUMMARY (L{i+1}) ---")
                    out.extend(lns[i:i+70])
            if re.search(r"comparable store sales (increased|decreased)", l, re.I):
                if 3500 < i < 5200:
                    out.append(f"  [{name} L{i+1}] {l}")

    # DEF 14A Governance, Board, Insider Ownership, Executive Comp
    txt_def = (DATA_DIR / "DEF14A_20260325.txt").read_text(encoding="utf-8")
    lines_def = txt_def.splitlines()
    out.append(f"\n=== DEF14A_20260325 ({len(lines_def)} lines) ===")
    for kw, span in [
        (r"Beneficial Ownership of Common Stock", 90),
        (r"Summary Compensation Table", 80),
        (r"Board of Directors|Director Nominees", 80),
        (r"Starbucks Rewards", 15),
    ]:
        rx = re.compile(kw, re.I)
        hits = 0
        for i, l in enumerate(lines_def):
            if rx.search(l):
                out.append(f"\n--- DEF14A {kw} (L{i+1}) ---")
                out.extend(lines_def[max(0, i-2):i+span])
                hits += 1
                if hits >= 2:
                    break

    # Also search all 2026 8-K earnings releases & 10-Qs for Starbucks Rewards 90-day active members!
    out.append("\n=== STARBUCKS REWARDS ACTIVE MEMBERS SEARCH ===")
    for p in sorted(DATA_DIR.glob("*.txt")):
        if p.name.startswith(("10K_", "10Q_", "8K_")):
            t = p.read_text(encoding="utf-8")
            for m in re.finditer(r"(.{0,100}(?:90-day active|active members|Rewards members).{0,120})", t, re.I):
                out.append(f"  [{p.name}] {m.group(1)}")

    (DATA_DIR / "extracted_historical_and_def14a.txt").write_text("\n".join(out), encoding="utf-8")
    print("Wrote extracted_historical_and_def14a.txt")


if __name__ == "__main__":
    fetch_missing_market()
    extract_fy22_fy23_and_def14a()
