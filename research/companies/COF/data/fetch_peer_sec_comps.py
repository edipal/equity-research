#!/usr/bin/env python3
"""Fetch SEC XBRL primary financial data for COF's 10 bank & card peers for P/TBV, ROTCE, and Forward P/E comps."""

import json
import os
import time
import urllib.request
from pathlib import Path

DATA_DIR = Path("research/companies/COF/data")
HEADERS = {"User-Agent": os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")}

PEER_CIKS = {
    "COF": "0000927628",
    "AXP": "0000004962",
    "SYF": "0001601712",
    "BFH": "0001101215",
    "ALLY": "0000040729",
    "JPM": "0000019617",
    "BAC": "0000070858",
    "WFC": "0000072971",
    "C": "0000831001",
    "USB": "0000036104",
    "PNC": "0000713676",
}


def fetch_json(url: str):
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        raw = resp.read()
    time.sleep(0.15)
    return json.loads(raw)


def latest_instant(usg, tags, max_date="2026-10-31"):
    for tag in tags:
        if tag not in usg:
            continue
        units = usg[tag]["units"]
        uk = "USD" if "USD" in units else ("shares" if "shares" in units else next(iter(units)))
        best = None
        for e in units[uk]:
            if e.get("form") not in ("10-K", "10-Q", "10-K/A", "10-Q/A"):
                continue
            end = e.get("end", "")
            if end <= max_date and end >= "2025-12-31":
                key = (end, e.get("filed", ""))
                if best is None or key > best[0]:
                    best = (key, e["val"], end, tag)
        if best:
            return best[1], best[2], best[3]
    return None, None, None


def get_ltm_duration(usg, tags):
    """Compute LTM ending 2026-09-30 = FY2025 + 9M2026 - 9M2025 (or latest FY if 9M unavailable)."""
    for tag in tags:
        if tag not in usg:
            continue
        units = usg[tag]["units"]
        uk = "USD" if "USD" in units else next(iter(units))
        fy25 = m9_25 = m9_26 = None
        for e in units[uk]:
            form = e.get("form", "")
            s, end, filed = e.get("start", ""), e.get("end", ""), e.get("filed", "")
            if form in ("10-K", "10-K/A") and s == "2025-01-01" and end == "2025-12-31":
                if fy25 is None or filed >= fy25[1]:
                    fy25 = (e["val"], filed)
            elif form in ("10-Q", "10-Q/A") and s == "2025-01-01" and end == "2025-09-30":
                if m9_25 is None or filed >= m9_25[1]:
                    m9_25 = (e["val"], filed)
            elif form in ("10-Q", "10-Q/A") and s == "2026-01-01" and end == "2026-09-30":
                if m9_26 is None or filed >= m9_26[1]:
                    m9_26 = (e["val"], filed)
        if fy25 and m9_25 and m9_26:
            return fy25[0] + m9_26[0] - m9_25[0], "LTM 3Q26", tag
        if fy25:
            return fy25[0], "FY2025", tag
    return None, None, None


def main():
    peer_mkt = json.loads((DATA_DIR / "peer_market_data.json").read_text())
    results = {}

    for tkr, cik in PEER_CIKS.items():
        print(f"Fetching SEC XBRL for {tkr} ({cik})...")
        try:
            if tkr == "COF" and (DATA_DIR / "sec_companyfacts.json").exists():
                cf = json.loads((DATA_DIR / "sec_companyfacts.json").read_text())
            else:
                cf = fetch_json(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json")
            usg = cf["facts"]["us-gaap"]
            dei = cf["facts"].get("dei", {})

            tot_eq, eq_dt, _ = latest_instant(usg, ["StockholdersEquity"])
            pref, _, _ = latest_instant(usg, ["PreferredStockValue", "PreferredStockValueOutstanding", "PreferredStockLiquidationPreferenceValue"])
            gw, _, _ = latest_instant(usg, ["Goodwill"])
            intang, _, _ = latest_instant(usg, ["IntangibleAssetsNetExcludingGoodwill", "FiniteLivedIntangibleAssetsNet", "OtherIntangibleAssetsNet"])
            assets, _, _ = latest_instant(usg, ["Assets"])
            loans, _, _ = latest_instant(usg, ["FinancingReceivableExcludingAccruedInterestBeforeAllowanceForCreditLoss", "LoansAndLeasesReceivableGrossCarryingAmount", "LoansAndLeasesReceivableNetReportedAmount"])
            deposits, _, _ = latest_instant(usg, ["Deposits"])
            shares_bs, sh_dt, _ = latest_instant(usg, ["CommonStockSharesOutstanding"])
            if shares_bs is None:
                shares_bs, sh_dt, _ = latest_instant(dei, ["EntityCommonStockSharesOutstanding"])

            rev_ltm, rev_p, _ = get_ltm_duration(usg, ["RevenuesNetOfInterestExpense", "Revenues", "RevenueFromContractWithCustomerExcludingAssessedTax"])
            nii_ltm, _, _ = get_ltm_duration(usg, ["InterestIncomeExpenseNet"])
            nonii_ltm, _, _ = get_ltm_duration(usg, ["NoninterestIncome"])
            if rev_ltm is None and nii_ltm is not None and nonii_ltm is not None:
                rev_ltm = nii_ltm + nonii_ltm
                rev_p = "LTM 3Q26 (NII+NonII)"

            ni_common, ni_p, _ = get_ltm_duration(usg, ["NetIncomeLossAvailableToCommonStockholdersBasic", "NetIncomeLoss"])
            ni_tot, _, _ = get_ltm_duration(usg, ["NetIncomeLoss", "ProfitLoss"])

            mkt = peer_mkt.get(tkr, {})
            price = mkt.get("price")
            mcap = mkt.get("marketCap")
            sh_yf = mkt.get("sharesOutstanding")
            sh = shares_bs or sh_yf

            pref_v = pref or 0.0
            gw_v = gw or 0.0
            intang_v = intang or 0.0
            common_eq = (tot_eq - pref_v) if tot_eq is not None else None
            tce = (common_eq - gw_v - intang_v) if common_eq is not None else None
            tbvps = (tce / sh) if (tce and sh) else None
            bvps = (common_eq / sh) if (common_eq and sh) else None
            ptbv = (price / tbvps) if (price and tbvps and tbvps > 0) else None
            rotce = (ni_common / tce) if (ni_common and tce and tce > 0) else None
            roe = (ni_common / common_eq) if (ni_common and common_eq and common_eq > 0) else None

            results[tkr] = {
                "name": mkt.get("name"),
                "cik": cik,
                "as_of_bs": eq_dt,
                "price": price,
                "price_date": mkt.get("price_date"),
                "market_cap_m": round(mcap / 1e6, 1) if mcap else None,
                "shares_m": round(sh / 1e6, 2) if sh else None,
                "total_assets_m": round(assets / 1e6, 1) if assets else None,
                "total_equity_m": round(tot_eq / 1e6, 1) if tot_eq else None,
                "preferred_m": round(pref_v / 1e6, 1),
                "common_equity_m": round(common_eq / 1e6, 1) if common_eq else None,
                "goodwill_m": round(gw_v / 1e6, 1),
                "intangibles_m": round(intang_v / 1e6, 1),
                "tce_m": round(tce / 1e6, 1) if tce else None,
                "bvps": round(bvps, 2) if bvps else None,
                "tbvps": round(tbvps, 2) if tbvps else None,
                "p_bv": round(price / bvps, 2) if (price and bvps) else None,
                "p_tbv": round(ptbv, 2) if ptbv else None,
                "rev_ltm_m": round(rev_ltm / 1e6, 1) if rev_ltm else None,
                "rev_period": rev_p,
                "ni_common_ltm_m": round(ni_common / 1e6, 1) if ni_common else None,
                "ni_period": ni_p,
                "roe_ltm": round(roe, 4) if roe else None,
                "rotce_ltm": round(rotce, 4) if rotce else None,
                "fwd_eps": mkt.get("forwardEps"),
                "fwd_pe": round(mkt.get("forwardPE"), 2) if mkt.get("forwardPE") else None,
                "div_yield": round(mkt.get("dividendYield") / 100.0, 4) if mkt.get("dividendYield") else None,
                "beta": mkt.get("beta"),
            }
            print(f"  {tkr:5s} ({eq_dt}): P=${price:.2f} | TBVPS=${tbvps:.2f} | P/TBV={ptbv:.2f}x | ROTCE={rotce*100:.1f}% | FwdPE={results[tkr]['fwd_pe']}x" if tbvps and ptbv and rotce else f"  {tkr:5s}: partial data {results[tkr]}")
        except Exception as e:
            print(f"  ERROR {tkr}: {e}")

    (DATA_DIR / "peer_bank_sec_comps.json").write_text(json.dumps(results, indent=2))
    print("\nSaved peer_bank_sec_comps.json")


if __name__ == "__main__":
    main()
