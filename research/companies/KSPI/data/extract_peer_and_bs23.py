#!/usr/bin/env python3
"""Extract KSPI 52W range, beta, FY2023 BS from FY2024 20-F, and normalized peer comps from yfinance."""
import json, urllib.request
import numpy as np, pandas as pd
import yfinance as yf
from pathlib import Path
from lxml import html as lhtml

OUT_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/KSPI/data")

# 1. Exact KSPI 52W High/Low (as of 2026-11-27) & Beta vs ^GSPC
kspi = pd.read_csv(OUT_DIR / "hist_KSPI.csv")
gspc = pd.read_csv(OUT_DIR / "hist_GSPC.csv")
kspi["dt"] = pd.to_datetime(kspi["Date"], utc=True).dt.tz_localize(None)
gspc["dt"] = pd.to_datetime(gspc["Date"], utc=True).dt.tz_localize(None)
end_dt = pd.Timestamp("2026-11-27")
w52 = kspi[(kspi["dt"] >= end_dt - pd.Timedelta(days=365)) & (kspi["dt"] <= end_dt)]
print(f"KSPI Close (2026-11-27): {kspi.iloc[-1]['Close']:.2f}")
print(f"KSPI 52W Intraday Low/High: {w52['Low'].min():.2f} - {w52['High'].max():.2f}")
print(f"KSPI 52W Close Low/High:    {w52['Close'].min():.2f} - {w52['Close'].max():.2f}")

m = pd.merge(
    kspi[["dt", "Close"]].rename(columns={"Close": "k"}),
    gspc[["dt", "Close"]].rename(columns={"Close": "s"}),
    on="dt"
).set_index("dt")
wk = m.resample("W-FRI").last().pct_change().dropna()
beta_wk = float(wk["k"].cov(wk["s"]) / wk["s"].var())
print(f"KSPI Weekly Beta vs S&P 500 ({len(wk)} wks): {beta_wk:.3f}")

# 2. Fetch FY2023 exact Balance Sheet from FY2024 Form 20-F
headers = {"User-Agent": "EquityResearchHarness research@example.com"}
url24 = "https://www.sec.gov/Archives/edgar/data/1985487/000095017025035904/kspi-20241231.htm"
req = urllib.request.Request(url24, headers=headers)
raw24 = urllib.request.urlopen(req, timeout=45).read()
doc24 = lhtml.fromstring(raw24)
for tr in doc24.xpath("//tr"):
    txt = " | ".join([" ".join(c.text_content().split()) for c in tr.xpath("./th|./td") if c.text_content().strip()])
    if "6,821,932" in txt:
        tbl = tr.xpath("ancestor::table[1]")[0]
        print("\n=== AUDITED FY2023 & FY2024 BALANCE SHEET (from FY2024 20-F) ===")
        for r in tbl.xpath(".//tr"):
            cells = [" ".join(c.text_content().split()) for c in r.xpath("./th|./td") if c.text_content().strip()]
            if cells:
                print("  " + " | ".join(cells))
        break

# 3. Clean USD-normalized Peer Comps via yfinance (Anchor 2026-11-27)
# FX rates to USD as of 2026-11-27
fx_map = {"USD": 1.0}
for ccy, sym, inv in [("BRL", "BRL=X", True), ("GBP", "GBPUSD=X", False), ("GEL", "GEL=X", True), ("KZT", "KZT=X", True), ("TRY", "TRY=X", True)]:
    h = yf.Ticker(sym).history(period="10d", end="2026-11-28")
    if not h.empty:
        val = float(h["Close"].iloc[-1])
        fx_map[ccy] = (1.0 / val) if inv else val
print("\nFX to USD:", fx_map)

peers = ["MELI", "NU", "STNE", "PAGS", "GRAB", "SE", "DLO", "TBCG.L", "BGEO.L"]
peer_rows = []
for p in peers:
    tk = yf.Ticker(p)
    info = tk.info or {}
    h = tk.history(period="10d", end="2026-11-28")
    px_native = float(h["Close"].iloc[-1]) if not h.empty else info.get("currentPrice")
    tr_ccy = info.get("currency", "USD")
    fin_ccy = info.get("financialCurrency", "USD")
    # Handle GBp (pence)
    if tr_ccy == "GBp":
        px_usd = (px_native / 100.0) * fx_map.get("GBP", 1.26)
        mcap_usd = (info.get("marketCap") or 0) * fx_map.get("GBP", 1.26) / 1e6  # LSE marketCap in GBP
        # Verify mcap using shares * price
        sh = info.get("sharesOutstanding")
        if sh:
            mcap_usd = (sh * px_usd) / 1e6
    else:
        px_usd = px_native * fx_map.get(tr_ccy, 1.0)
        mcap_usd = (info.get("marketCap") or 0) * fx_map.get(tr_ccy, 1.0) / 1e6
    fin_fx = fx_map.get(fin_ccy, 1.0)
    rev_usd = (info.get("totalRevenue") or 0) * fin_fx / 1e6
    ni_usd = (info.get("netIncomeToCommon") or 0) * fin_fx / 1e6
    ebitda_usd = (info.get("ebitda") or 0) * fin_fx / 1e6
    # Book equity from balance sheet or bookValue * shares
    bv_sh = info.get("bookValue")
    sh_out = info.get("sharesOutstanding") or info.get("impliedSharesOutstanding")
    bv_usd = (bv_sh * sh_out * fin_fx / 1e6) if (bv_sh and sh_out) else None
    roe = info.get("returnOnEquity")
    rev_g = info.get("revenueGrowth")
    fwd_eps = info.get("forwardEps")
    # Note: yfinance forwardEps is usually in trading currency (or USD for US ADR; check GBp/GEL for LSE!)
    fwd_pe = info.get("forwardPE")
    # For non-USD financialCurrency stocks on US/LSE, yfinance forwardPE sometimes mixes currencies; check carefully!
    ltm_pe = (mcap_usd / ni_usd) if (ni_usd and ni_usd > 0) else None
    pb = (mcap_usd / bv_usd) if (bv_usd and bv_usd > 0) else None
    p_rev = (mcap_usd / rev_usd) if (rev_usd and rev_usd > 0) else None
    div_y = info.get("dividendYield")
    row = {
        "ticker": p,
        "name": info.get("shortName"),
        "tr_ccy": tr_ccy,
        "fin_ccy": fin_ccy,
        "px_native": round(px_native, 2) if px_native else None,
        "px_usd": round(px_usd, 2) if px_usd else None,
        "mcap_usd_m": round(mcap_usd, 1),
        "ltm_rev_usd_m": round(rev_usd, 1),
        "ltm_ni_usd_m": round(ni_usd, 1),
        "ltm_ebitda_usd_m": round(ebitda_usd, 1),
        "bv_usd_m": round(bv_usd, 1) if bv_usd else None,
        "rev_growth": round(rev_g, 4) if rev_g is not None else None,
        "roe": round(roe, 4) if roe is not None else None,
        "net_margin": round(ni_usd / rev_usd, 4) if rev_usd > 0 else None,
        "ltm_pe": round(ltm_pe, 2) if ltm_pe else None,
        "yf_fwd_pe": round(fwd_pe, 2) if fwd_pe else None,
        "pb": round(pb, 2) if pb else None,
        "p_rev": round(p_rev, 2) if p_rev else None,
        "div_yield": round(div_y / 100.0, 4) if (div_y and div_y > 1) else (round(div_y, 4) if div_y else 0.0),
    }
    peer_rows.append(row)
    print(f"  {p:7s} | MCap=${row['mcap_usd_m']:8,.0f}M | Rev=${row['ltm_rev_usd_m']:7,.0f}M | NI=${row['ltm_ni_usd_m']:6,.0f}M | RevG={str(row['rev_growth']):6s} | ROE={str(row['roe']):6s} | LTM P/E={str(row['ltm_pe']):6s} | yfFwdPE={str(row['yf_fwd_pe']):6s} | P/B={str(row['pb']):5s}")

(OUT_DIR / "peer_comps_normalized.json").write_text(json.dumps({"fx_to_usd": fx_map, "kspi_beta_wk": beta_wk, "kspi_52w_low": float(w52['Low'].min()), "kspi_52w_high": float(w52['High'].max()), "peers": peer_rows}, indent=2))
print("Saved peer_comps_normalized.json")
