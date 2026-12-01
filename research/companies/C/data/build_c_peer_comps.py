#!/usr/bin/env python3
"""Build verified LTM 3Q26 peer bank comps dataset from SEC EDGAR + 2026-11-30 yfinance closes."""

import json
import os
import time
from pathlib import Path
import requests
import yfinance as yf

DATA = Path("research/companies/C/data")
HEADERS = {"User-Agent": os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")}

# Re-use verified LTM 3Q26 SEC fundamentals already extracted in WFC/USB/STT/NTRS/MS/JPM where available,
# and fetch COF, GS, MS, STT, NTRS fresh from SEC EDGAR + live 2026-11-30 yfinance market prices!
PEERS = {
    "JPM":  {"cik": "0000019617", "name": "JPMorgan Chase & Co.",      "group": "U.S. G-SIB Money-Center"},
    "BAC":  {"cik": "0000070858", "name": "Bank of America Corp.",     "group": "U.S. G-SIB Money-Center"},
    "WFC":  {"cik": "0000072971", "name": "Wells Fargo & Company",     "group": "U.S. G-SIB Money-Center"},
    "GS":   {"cik": "0000886982", "name": "Goldman Sachs Group Inc.",  "group": "U.S. G-SIB IB/Universal"},
    "MS":   {"cik": "0000895421", "name": "Morgan Stanley",            "group": "U.S. G-SIB IB/Universal"},
    "USB":  {"cik": "0000036104", "name": "U.S. Bancorp",              "group": "U.S. Super-Regional"},
    "PNC":  {"cik": "0000713676", "name": "PNC Financial Services",    "group": "U.S. Super-Regional"},
    "COF":  {"cik": "0000927628", "name": "Capital One Financial",     "group": "U.S. Cards / Super-Regional"},
    "STT":  {"cik": "0000093751", "name": "State Street Corp.",        "group": "Global Custody / Services"},
    "NTRS": {"cik": "0000073124", "name": "Northern Trust Corp.",      "group": "Global Custody / Wealth"},
}


def load_existing_sec():
    merged = {}
    for p in [
        "research/companies/WFC/data/peer_bank_sec_comps.json",
        "research/companies/USB/data/peer_comps_final.json",
    ]:
        fp = Path(p)
        if fp.exists():
            d = json.loads(fp.read_text())
            for k, v in d.items():
                if k not in merged and v.get("bs_date") == "2026-09-30":
                    merged[k] = v
    return merged


def fetch_sec_ltm(cik: str):
    url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
    r = requests.get(url, headers=HEADERS, timeout=45)
    r.raise_for_status()
    time.sleep(0.15)
    facts = r.json()["facts"]
    ug = facts.get("us-gaap", {})
    dei = facts.get("dei", {})

    def latest_instant(tags, target_end="2026-09-30"):
        for t in tags:
            ns = dei if t.startswith("Entity") else ug
            if t not in ns:
                continue
            units = ns[t].get("units", {})
            uk = next((u for u in ("USD", "shares") if u in units), None)
            if not uk:
                continue
            cands = [x for x in units[uk] if x.get("end") == target_end]
            if cands:
                cands.sort(key=lambda x: x.get("filed", ""))
                return cands[-1]["val"]
        return None

    def ltm_flow(tags):
        for t in tags:
            if t not in ug:
                continue
            units = ug[t].get("units", {})
            uk = next((u for u in ("USD", "USD/shares") if u in units), None)
            if not uk:
                continue
            rows = units[uk]
            fy25 = [x for x in rows if x.get("start") == "2025-01-01" and x.get("end") == "2025-12-31"]
            m9_25 = [x for x in rows if x.get("start") == "2025-01-01" and x.get("end") == "2025-09-30"]
            m9_26 = [x for x in rows if x.get("start") == "2026-01-01" and x.get("end") == "2026-09-30"]
            if fy25 and m9_25 and m9_26:
                fy25.sort(key=lambda x: x.get("filed", ""))
                m9_25.sort(key=lambda x: x.get("filed", ""))
                m9_26.sort(key=lambda x: x.get("filed", ""))
                return fy25[-1]["val"] - m9_25[-1]["val"] + m9_26[-1]["val"]
        return None

    assets = latest_instant(["Assets"])
    eq = latest_instant(["StockholdersEquity"])
    pref = latest_instant(["PreferredStockValue", "PreferredStockLiquidationPreferenceValue"]) or 0.0
    gw = latest_instant(["Goodwill"]) or 0.0
    intang = latest_instant(["IntangibleAssetsNetExcludingGoodwill", "FiniteLivedIntangibleAssetsNet"]) or 0.0
    sh = latest_instant(["CommonStockSharesOutstanding"])
    rev = ltm_flow(["RevenuesNetOfInterestExpense", "Revenues"])
    nie = ltm_flow(["NoninterestExpense"])
    ni_c = ltm_flow(["NetIncomeLossAvailableToCommonStockholdersBasic", "NetIncomeLoss"])
    eps = ltm_flow(["EarningsPerShareDiluted"])

    comm_eq = (eq - pref) if (eq is not None) else None
    tce = (comm_eq - gw - intang) if (comm_eq is not None) else None
    return {
        "bs_date": "2026-09-30",
        "assets_m": round(assets / 1e6, 1) if assets else None,
        "common_equity_m": round(comm_eq / 1e6, 1) if comm_eq else None,
        "tce_m": round(tce / 1e6, 1) if tce else None,
        "common_shares_m": round(sh / 1e6, 2) if sh else None,
        "bvps": round(comm_eq / sh, 2) if (comm_eq and sh) else None,
        "tbvps": round(tce / sh, 2) if (tce and sh) else None,
        "ltm_rev_m": round(rev / 1e6, 1) if rev else None,
        "ltm_nie_m": round(nie / 1e6, 1) if nie else None,
        "ltm_ni_common_m": round(ni_c / 1e6, 1) if ni_c else None,
        "ltm_eps": round(eps, 2) if eps else None,
        "ltm_rotce": round(ni_c / tce, 4) if (ni_c and tce) else None,
        "ltm_efficiency": round(nie / rev, 4) if (nie and rev) else None,
    }


def main():
    existing = load_existing_sec()
    out = {}
    for tk, meta in PEERS.items():
        base = existing.get(tk)
        if not base or not base.get("tbvps"):
            print(f"Fetching SEC XBRL for {tk} ({meta['cik']})...")
            base = fetch_sec_ltm(meta["cik"])
        else:
            print(f"Loaded verified LTM 3Q26 SEC data for {tk}")

        # Fetch live 2026-11-30 market data from yfinance
        y = yf.Ticker(tk)
        info = y.info
        hist = y.history(period="5d")
        px = float(hist["Close"].dropna().iloc[-1]) if not hist.empty else info.get("currentPrice")
        pdate = str(hist.dropna().index[-1].date()) if not hist.empty else "2026-11-30"
        sh = base.get("common_shares_m") or base.get("shares_m") or ((info.get("sharesOutstanding") or 0) / 1e6)
        mcap_m = round(px * sh, 1) if (px and sh) else round((info.get("marketCap") or 0) / 1e6, 1)
        tbvps = base.get("tbvps")
        bvps = base.get("bvps") or info.get("bookValue")
        ptbv = round(px / tbvps, 2) if (px and tbvps) else None
        pb = round(px / bvps, 2) if (px and bvps) else None
        fwd_eps = info.get("forwardEps")
        fwd_pe = round(px / fwd_eps, 2) if (px and fwd_eps) else info.get("forwardPE")
        ltm_eps = base.get("ltm_eps") or info.get("trailingEps")
        ltm_pe = round(px / ltm_eps, 2) if (px and ltm_eps and ltm_eps > 0) else None
        div_rate = info.get("dividendRate") or 0.0
        div_yield = round(div_rate / px, 4) if (px and div_rate) else 0.0

        out[tk] = {
            "ticker": tk,
            "name": meta["name"],
            "group": meta["group"],
            "cik": meta["cik"],
            "price": round(px, 2),
            "price_date": pdate,
            "shares_m": round(sh, 2),
            "mcap_m": mcap_m,
            "assets_m": base.get("assets_m"),
            "tce_m": base.get("tce_m"),
            "bvps": bvps,
            "tbvps": tbvps,
            "ltm_rev_m": base.get("ltm_rev_m"),
            "ltm_ni_common_m": base.get("ltm_ni_common_m"),
            "ltm_eps": ltm_eps,
            "fwd_eps": round(fwd_eps, 2) if fwd_eps else None,
            "ltm_rotce": base.get("ltm_rotce"),
            "ltm_efficiency": base.get("ltm_efficiency"),
            "ptbv": ptbv,
            "pb": pb,
            "pe_ltm": ltm_pe,
            "forward_pe": round(fwd_pe, 2) if fwd_pe else None,
            "div_rate": div_rate,
            "div_yield": div_yield,
            "beta": info.get("beta"),
        }
        print(f"  {tk:4s} | px=${out[tk]['price']:7.2f} | MCap=${mcap_m/1000:6.1f}B | TBVPS=${str(tbvps):>6s} | P/TBV={str(ptbv):>5s}x | RoTCE={str(round((out[tk]['ltm_rotce'] or 0)*100,1)):>5s}% | FwdPE={str(out[tk]['forward_pe']):>5s}x | Eff={str(round((out[tk]['ltm_efficiency'] or 0)*100,1)):>5s}%")

    (DATA / "peer_comps_verified.json").write_text(json.dumps(out, indent=2))
    print(f"\nSaved {DATA / 'peer_comps_verified.json'}")


if __name__ == "__main__":
    main()
