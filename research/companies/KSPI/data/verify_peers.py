#!/usr/bin/env python3
"""Verify exact USD-normalized peer financials for KSPI Comparable Companies tab."""
import json
import yfinance as yf
from pathlib import Path

OUT_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/KSPI/data")

# Check GEL FX
fx_to_usd = {"USD": 1.0}
for ccy, sym, inv in [
    ("BRL", "BRL=X", True),
    ("GBP", "GBPUSD=X", False),
    ("GEL", "USDGEL=X", True),
    ("KZT", "KZT=X", True),
    ("TRY", "TRY=X", True),
]:
    h = yf.Ticker(sym).history(period="10d", end="2026-11-28")
    if not h.empty:
        v = float(h["Close"].iloc[-1])
        fx_to_usd[ccy] = (1.0 / v) if inv else v
    else:
        print(f"No yfinance FX for {sym}")
if "GEL" not in fx_to_usd:
    # Try GELUSD=X
    h = yf.Ticker("GELUSD=X").history(period="10d", end="2026-11-28")
    if not h.empty:
        fx_to_usd["GEL"] = float(h["Close"].iloc[-1])
print("FX to USD:", fx_to_usd)

peers = ["MELI", "NU", "STNE", "PAGS", "GRAB", "SE", "DLO", "TBCG.L", "BGEO.L"]
rows = []
for sym in peers:
    tk = yf.Ticker(sym)
    inf = tk.info or {}
    bs = tk.quarterly_balance_sheet
    inc = tk.quarterly_income_stmt
    ann_inc = tk.income_stmt
    h = tk.history(period="10d", end="2026-11-28")
    px_native = float(h["Close"].iloc[-1]) if not h.empty else inf.get("currentPrice")
    tr_ccy = inf.get("currency", "USD")
    fin_ccy = inf.get("financialCurrency", "USD")

    if tr_ccy == "GBp":
        px_usd = (px_native / 100.0) * fx_to_usd["GBP"]
        sh = inf.get("sharesOutstanding") or 0
        mcap_usd_m = (sh * px_usd) / 1e6 if sh else (inf.get("marketCap", 0) * fx_to_usd["GBP"] / 1e6)
    else:
        px_usd = px_native * fx_to_usd.get(tr_ccy, 1.0)
        mcap_usd_m = (inf.get("marketCap") or 0) * fx_to_usd.get(tr_ccy, 1.0) / 1e6

    # Quarterly equity in financialCurrency
    q_eq = None
    if bs is not None and not bs.empty:
        for k in ["Stockholders Equity", "Common Stock Equity", "Total Equity Gross Minority Interest"]:
            if k in bs.index:
                vals = bs.loc[k].dropna()
                if not vals.empty:
                    q_eq = float(vals.iloc[0])
                    break

    # LTM Rev and NI from quarterly_income_stmt (or annual if <4 quarters)
    ltm_rev = inf.get("totalRevenue")
    ltm_ni = inf.get("netIncomeToCommon")
    if (not ltm_rev or not ltm_ni) and inc is not None and not inc.empty:
        for k in ["Total Revenue", "Operating Revenue"]:
            if k in inc.index:
                s = inc.loc[k].dropna()
                if len(s) >= 4:
                    ltm_rev = float(s.iloc[:4].sum())
                break
        for k in ["Net Income Common Stockholders", "Net Income"]:
            if k in inc.index:
                s = inc.loc[k].dropna()
                if len(s) >= 4:
                    ltm_ni = float(s.iloc[:4].sum())
                break
    if (not ltm_rev or not ltm_ni) and ann_inc is not None and not ann_inc.empty:
        for k in ["Total Revenue", "Operating Revenue"]:
            if k in ann_inc.index:
                s = ann_inc.loc[k].dropna()
                if not s.empty:
                    ltm_rev = float(s.iloc[0])
                break
        for k in ["Net Income Common Stockholders", "Net Income"]:
            if k in ann_inc.index:
                s = ann_inc.loc[k].dropna()
                if not s.empty:
                    ltm_ni = float(s.iloc[0])
                break

    fin_fx = fx_to_usd.get(fin_ccy)
    if fin_fx is None and fin_ccy == "GEL":
        # Derive implied GEL/USD from info priceToBook vs q_eq if GEL=X missing, or check spot
        fin_fx = 1.0 / 2.72  # placeholder only if unavailable; print warning!
        print(f"WARNING: GEL FX fallback used for {sym}")

    rev_usd_m = (ltm_rev * fin_fx / 1e6) if (ltm_rev and fin_fx) else None
    ni_usd_m = (ltm_ni * fin_fx / 1e6) if (ltm_ni and fin_fx) else None
    eq_usd_m = (q_eq * fin_fx / 1e6) if (q_eq and fin_fx) else None

    # Forward EPS: verify currency sanity!
    fwd_eps_raw = inf.get("forwardEps")
    fwd_pe_raw = inf.get("forwardPE")
    # If fin_ccy != USD and fwd_pe_raw looks wildly off vs LTM P/E, mark carefully
    ltm_pe = (mcap_usd_m / ni_usd_m) if (ni_usd_m and ni_usd_m > 0) else None
    pb = (mcap_usd_m / eq_usd_m) if (eq_usd_m and eq_usd_m > 0) else None
    roe_calc = (ni_usd_m / eq_usd_m) if (ni_usd_m and eq_usd_m and eq_usd_m > 0) else inf.get("returnOnEquity")
    p_rev = (mcap_usd_m / rev_usd_m) if (rev_usd_m and rev_usd_m > 0) else None
    div_y = inf.get("dividendYield") or 0.0
    if div_y > 1.0:
        div_y = div_y / 100.0

    rec = {
        "ticker": sym,
        "name": inf.get("shortName"),
        "tr_ccy": tr_ccy,
        "fin_ccy": fin_ccy,
        "px_usd": round(px_usd, 2),
        "mcap_usd_m": round(mcap_usd_m, 1),
        "rev_usd_m": round(rev_usd_m, 1) if rev_usd_m else None,
        "ni_usd_m": round(ni_usd_m, 1) if ni_usd_m else None,
        "eq_usd_m": round(eq_usd_m, 1) if eq_usd_m else None,
        "rev_growth": inf.get("revenueGrowth"),
        "net_margin": round(ni_usd_m / rev_usd_m, 4) if (ni_usd_m and rev_usd_m) else None,
        "roe": round(roe_calc, 4) if roe_calc else None,
        "ltm_pe": round(ltm_pe, 2) if ltm_pe else None,
        "yf_fwd_pe": round(fwd_pe_raw, 2) if fwd_pe_raw else None,
        "pb": round(pb, 2) if pb else None,
        "p_rev": round(p_rev, 2) if p_rev else None,
        "div_yield": round(div_y, 4),
    }
    rows.append(rec)
    print(
        f"{sym:7s} | fin={fin_ccy:3s} | MCap=${rec['mcap_usd_m']:8,.1f}M | Rev=${str(rec['rev_usd_m']):>8s}M | "
        f"NI=${str(rec['ni_usd_m']):>7s}M | Eq=${str(rec['eq_usd_m']):>7s}M | ROE={str(rec['roe']):>6s} | "
        f"LTM P/E={str(rec['ltm_pe']):>5s} | yfFwdPE={str(rec['yf_fwd_pe']):>5s} | P/B={str(rec['pb']):>5s} | DivY={rec['div_yield']:.2%}"
    )

(OUT_DIR / "peer_comps_verified.json").write_text(json.dumps({"fx_to_usd": fx_to_usd, "peers": rows}, indent=2))
print("Saved peer_comps_verified.json")
