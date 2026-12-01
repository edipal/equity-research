#!/usr/bin/env python3
"""Fetch SEC EDGAR XBRL facts for WFC's 9 U.S. bank peers (JPM, BAC, C, USB, PNC, TFC, GS, MS, COF) for institutional comps."""
import json
import os
import time
import urllib.request
from pathlib import Path

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/WFC/data")
HEADERS = {"User-Agent": os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")}

PEER_CIKS = {
    "WFC": "0000072971",
    "JPM": "0000019617",
    "BAC": "0000070858",
    "C":   "0000831001",
    "USB": "0000036104",
    "PNC": "0000713676",
    "TFC": "0000092230",
    "GS":  "0000886982",
    "MS":  "0000895421",
    "COF": "0000927628",
}


def fetch_json(url: str) -> dict:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        data = json.loads(resp.read())
    time.sleep(0.15)
    return data


def latest_instant(usg: dict, tags: list[str], min_date="2026-06-01"):
    for t in tags:
        if t not in usg:
            continue
        units = usg[t]["units"]
        uk = "USD" if "USD" in units else ("shares" if "shares" in units else list(units.keys())[0])
        cands = [v for v in units[uk] if v.get("form") in ("10-Q", "10-K") and not v.get("start") and v.get("end", "") >= min_date]
        if cands:
            cands.sort(key=lambda x: (x.get("end", ""), x.get("filed", "")))
            return cands[-1]["val"], cands[-1]["end"], t
    return None, None, None


def get_ltm(usg: dict, tags: list[str]):
    """Compute LTM as FY2025 + 9M2026 - 9M2025 (or fallback to FY2025)."""
    for t in tags:
        if t not in usg:
            continue
        units = usg[t]["units"]
        uk = "USD" if "USD" in units else ("USD/shares" if "USD/shares" in units else list(units.keys())[0])
        fy25 = None
        ytd26 = None
        ytd25 = None
        for v in units[uk]:
            f = v.get("form", "")
            s = v.get("start", "")
            e = v.get("end", "")
            fld = v.get("filed", "")
            if not s:
                continue
            if f in ("10-K", "10-K/A") and s == "2025-01-01" and e == "2025-12-31":
                if fy25 is None or fld >= fy25[1]:
                    fy25 = (v["val"], fld)
            elif f in ("10-Q", "10-Q/A") and s == "2026-01-01" and e == "2026-09-30":
                if ytd26 is None or fld >= ytd26[1]:
                    ytd26 = (v["val"], fld)
            elif f in ("10-Q", "10-Q/A") and s == "2025-01-01" and e == "2025-09-30":
                if ytd25 is None or fld >= ytd25[1]:
                    ytd25 = (v["val"], fld)
        if fy25 and ytd26 and ytd25:
            return fy25[0] + ytd26[0] - ytd25[0], "LTM_3Q26", t
        if fy25:
            return fy25[0], "FY25", t
    return None, None, None


results = {}
for ticker, cik in PEER_CIKS.items():
    try:
        cf = fetch_json(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json")
        usg = cf["facts"]["us-gaap"]
        assets, a_dt, _ = latest_instant(usg, ["Assets"])
        eq, eq_dt, _ = latest_instant(usg, ["StockholdersEquity"])
        pref, _, _ = latest_instant(usg, ["PreferredStockValue", "PreferredStockRedemptionAmount", "PreferredStockLiquidationPreferenceValue"])
        gw, _, _ = latest_instant(usg, ["Goodwill"])
        intang, _, _ = latest_instant(usg, ["IntangibleAssetsNetExcludingGoodwill", "FiniteLivedIntangibleAssetsNet", "OtherIntangibleAssetsNet"])
        sh, sh_dt, _ = latest_instant(usg, ["CommonStockSharesOutstanding"])
        if sh is None and "dei" in cf["facts"] and "EntityCommonStockSharesOutstanding" in cf["facts"]["dei"]:
            cands = cf["facts"]["dei"]["EntityCommonStockSharesOutstanding"]["units"]["shares"]
            cands.sort(key=lambda x: (x.get("end", ""), x.get("filed", "")))
            sh, sh_dt = cands[-1]["val"], cands[-1]["end"]
        rev, r_per, _ = get_ltm(usg, ["RevenuesNetOfInterestExpense", "Revenues"])
        nii, _, _ = get_ltm(usg, ["InterestIncomeExpenseNet"])
        nie, _, _ = get_ltm(usg, ["NoninterestExpense"])
        ni_com, _, _ = get_ltm(usg, ["NetIncomeLossAvailableToCommonStockholdersBasic", "NetIncomeLoss"])
        eps, eps_per, _ = get_ltm(usg, ["EarningsPerShareDiluted"])

        pref_val = pref or 0.0
        gw_val = gw or 0.0
        int_val = intang or 0.0
        com_eq = (eq - pref_val) if eq else None
        tce = (com_eq - gw_val - int_val) if com_eq else None
        tbvps = (tce / sh) if (tce and sh) else None
        bvps = (com_eq / sh) if (com_eq and sh) else None
        rotce = (ni_com / tce) if (ni_com and tce and tce > 0) else None
        eff = (nie / rev) if (nie and rev and rev > 0) else None

        results[ticker] = {
            "cik": cik,
            "bs_date": eq_dt or a_dt,
            "period": r_per,
            "assets_m": round(assets / 1e6, 1) if assets else None,
            "stockholders_equity_m": round(eq / 1e6, 1) if eq else None,
            "preferred_m": round(pref_val / 1e6, 1),
            "common_equity_m": round(com_eq / 1e6, 1) if com_eq else None,
            "goodwill_m": round(gw_val / 1e6, 1),
            "intangibles_m": round(int_val / 1e6, 1),
            "tce_m": round(tce / 1e6, 1) if tce else None,
            "common_shares_m": round(sh / 1e6, 2) if sh else None,
            "bvps": round(bvps, 2) if bvps else None,
            "tbvps": round(tbvps, 2) if tbvps else None,
            "ltm_rev_m": round(rev / 1e6, 1) if rev else None,
            "ltm_nii_m": round(nii / 1e6, 1) if nii else None,
            "ltm_nie_m": round(nie / 1e6, 1) if nie else None,
            "ltm_ni_common_m": round(ni_com / 1e6, 1) if ni_com else None,
            "ltm_eps": round(eps, 2) if eps else None,
            "ltm_rotce": round(rotce, 4) if rotce else None,
            "ltm_efficiency": round(eff, 4) if eff else None,
        }
        print(f"{ticker:4s} ({eq_dt}): Assets=${(assets or 0)/1e9:7.1f}B | TCE=${(tce or 0)/1e9:5.1f}B | BVPS=${bvps or 0:6.2f} | TBVPS=${tbvps or 0:6.2f} | LTM ROTCE={(rotce or 0)*100:5.1f}% | Eff={(eff or 0)*100:5.1f}%")
    except Exception as e:
        print(f"{ticker}: ERROR {e}")

(BASE / "peer_bank_sec_comps.json").write_text(json.dumps(results, indent=2))
print("Saved peer_bank_sec_comps.json")
