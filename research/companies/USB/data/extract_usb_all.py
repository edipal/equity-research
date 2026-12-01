#!/usr/bin/env python3
"""
Download USB primary SEC filings (FY25 10-K, Q3 26 10-Q, Q3 26 Earnings 8-K + exhibits,
2026 DEF 14A, and key 2026 8-Ks), parse USB XBRL companyfacts (FY21-FY25 + 9M25/9M26/Q326),
and pull live SEC XBRL comps for 11 U.S. Super-Regional & Money-Center Bank peers.
"""

from __future__ import annotations

import json
import os
import re
import time
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/USB/data")
FILINGS_DIR = DATA_DIR / "filings"
FILINGS_DIR.mkdir(parents=True, exist_ok=True)
UA = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")
USB_CIK_NUM = "36104"

PEERS = {
    "USB": "0000036104",
    "PNC": "0000713676",
    "TFC": "0000092230",
    "FITB": "0000035527",
    "MTB": "0000036270",
    "HBAN": "0000049196",
    "RF": "0001281761",
    "CFG": "0000759944",
    "KEY": "0000091576",
    "JPM": "0000019617",
    "BAC": "0000070858",
    "WFC": "0000072971",
}


def sec_get(url: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept-Encoding": "identity"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        return resp.read()


def html_to_text(raw: bytes) -> str:
    soup = BeautifulSoup(raw, "lxml")
    for tag in soup(["script", "style", "ix:hidden"]):
        tag.decompose()
    text = soup.get_text("\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    return "\n".join(ln for ln in lines if ln)


def download_usb_filings():
    idx = json.loads((DATA_DIR / "recent_filings_index.json").read_text())
    wanted = {}
    for row in idx:
        f = row["form"]
        dt = row["filingDate"]
        if f == "10-K" and dt.startswith("2026-") and "fy25_10k" not in wanted:
            wanted["fy25_10k"] = row
        elif f == "10-Q" and row["reportDate"] == "2026-09-30" and "q3_26_10q" not in wanted:
            wanted["q3_26_10q"] = row
        elif f == "DEF 14A" and dt.startswith("2026-") and "def14a_2026" not in wanted:
            wanted["def14a_2026"] = row
        elif f == "8-K" and dt == "2026-10-15" and "q3_26_8k" not in wanted:
            wanted["q3_26_8k"] = row
        elif f == "8-K" and dt == "2026-11-06" and "8k_2026_11_06" not in wanted:
            wanted["8k_2026_11_06"] = row
        elif f == "8-K" and dt == "2026-10-29" and "8k_2026_10_29" not in wanted:
            wanted["8k_2026_10_29"] = row
        elif f == "8-K" and dt == "2026-06-24" and "8k_2026_06_24" not in wanted:
            wanted["8k_2026_06_24"] = row
        elif f == "8-K" and dt == "2026-01-13" and "8k_2026_01_13" not in wanted:
            wanted["8k_2026_01_13"] = row
        elif f == "8-K" and dt == "2026-01-28" and "8k_2026_01_28" not in wanted:
            wanted["8k_2026_01_28"] = row
        elif f == "8-K" and dt == "2026-01-29" and "8k_2026_01_29" not in wanted:
            wanted["8k_2026_01_29"] = row

    urls_log = {}
    for key, row in wanted.items():
        acc_nodash = row["accessionNumber"].replace("-", "")
        doc = row["primaryDocument"]
        url = f"https://www.sec.gov/Archives/edgar/data/{USB_CIK_NUM}/{acc_nodash}/{doc}"
        urls_log[key] = {"url": url, **row}
        out_txt = DATA_DIR / f"{key}.txt"
        out_htm = FILINGS_DIR / f"{key}.htm"
        if not out_txt.exists():
            print(f"Downloading {key}: {url}")
            raw = sec_get(url)
            out_htm.write_bytes(raw)
            txt = html_to_text(raw)
            out_txt.write_text(txt, encoding="utf-8")
            print(f"  -> {len(txt):,} chars")
            time.sleep(0.2)

        # For Q3 2026 8-K and 11-06 8-K, also check index.json for Exhibit 99.1 / 99.2!
        if key in ("q3_26_8k", "8k_2026_11_06", "8k_2026_01_13", "8k_2026_06_24"):
            idx_url = f"https://www.sec.gov/Archives/edgar/data/{USB_CIK_NUM}/{acc_nodash}/index.json"
            try:
                dir_data = json.loads(sec_get(idx_url))
                items = dir_data.get("directory", {}).get("item", [])
                for it in items:
                    nm = it.get("name", "")
                    if re.search(r"(99|ex99|release|press|earnings|supplement|presentation)", nm, re.I) and nm.lower().endswith((".htm", ".html")):
                        ex_url = f"https://www.sec.gov/Archives/edgar/data/{USB_CIK_NUM}/{acc_nodash}/{nm}"
                        ex_key = f"{key}_{Path(nm).stem}"
                        urls_log[ex_key] = {"url": ex_url, "filingDate": row["filingDate"]}
                        ex_txt = DATA_DIR / f"{ex_key}.txt"
                        if not ex_txt.exists():
                            print(f"  Downloading exhibit {ex_key}: {ex_url}")
                            raw_ex = sec_get(ex_url)
                            (FILINGS_DIR / f"{ex_key}.htm").write_bytes(raw_ex)
                            t_ex = html_to_text(raw_ex)
                            ex_txt.write_text(t_ex, encoding="utf-8")
                            print(f"    -> {len(t_ex):,} chars")
                            time.sleep(0.2)
            except Exception as exc:
                print(f"  WARN exhibit index {key}: {exc}")

    (DATA_DIR / "filing_urls.json").write_text(json.dumps(urls_log, indent=2))


def parse_xbrl_facts(cf: dict, tags: list[str], *, unit: str = "USD", period_type: str = "duration") -> dict:
    """Extract annual (FY2021-FY2025) and latest quarterly/YTD facts for the first matching tag."""
    us_gaap = cf.get("facts", {}).get("us-gaap", {})
    dei = cf.get("facts", {}).get("dei", {})
    for tag in tags:
        node = us_gaap.get(tag) or dei.get(tag)
        if not node:
            continue
        entries = node.get("units", {}).get(unit, [])
        if not entries:
            continue
        out = {"tag": tag, "annual": {}, "ytd_9m": {}, "q3": {}, "instant": {}}
        for e in entries:
            form = e.get("form", "")
            val = e.get("val")
            end = e.get("end", "")
            start = e.get("start", "")
            filed = e.get("filed", "")
            if period_type == "instant":
                if form in ("10-K", "10-Q") and end >= "2021-12-01":
                    prev = out["instant"].get(end)
                    if prev is None or filed > prev["filed"]:
                        out["instant"][end] = {"val": val, "filed": filed, "form": form}
            else:
                if not start or not end:
                    continue
                d_start = int(start[:4]) * 365 + int(start[5:7]) * 30 + int(start[8:10])
                d_end = int(end[:4]) * 365 + int(end[5:7]) * 30 + int(end[8:10])
                days = d_end - d_start
                if form == "10-K" and 340 <= days <= 380 and end >= "2021-12-01":
                    yr = end[:4]
                    prev = out["annual"].get(yr)
                    if prev is None or filed > prev["filed"]:
                        out["annual"][yr] = {"val": val, "filed": filed, "start": start, "end": end}
                elif form == "10-Q" and 250 <= days <= 290 and end.endswith("-09-30") and end >= "2025-09-30":
                    yr = end[:4]
                    prev = out["ytd_9m"].get(yr)
                    if prev is None or filed > prev["filed"]:
                        out["ytd_9m"][yr] = {"val": val, "filed": filed, "start": start, "end": end}
                elif form == "10-Q" and 75 <= days <= 105 and end.endswith("-09-30") and end >= "2025-09-30":
                    yr = end[:4]
                    prev = out["q3"].get(yr)
                    if prev is None or filed > prev["filed"]:
                        out["q3"][yr] = {"val": val, "filed": filed, "start": start, "end": end}
        if out["annual"] or out["instant"]:
            return out
    return {}


def parse_usb_xbrl():
    cf = json.loads((DATA_DIR / "sec_companyfacts.json").read_text())
    specs = {
        "interest_income": (["InterestAndDividendIncomeOperating"], "USD", "duration"),
        "interest_expense": (["InterestExpense"], "USD", "duration"),
        "net_interest_income": (["InterestIncomeExpenseNet"], "USD", "duration"),
        "noninterest_income": (["NoninterestIncome"], "USD", "duration"),
        "total_revenue": (["Revenues", "RevenuesNetOfInterestExpense"], "USD", "duration"),
        "provision": (["ProvisionForLoanLeaseAndOtherLosses", "ProvisionForLoanAndLeaseLosses"], "USD", "duration"),
        "noninterest_expense": (["NoninterestExpense"], "USD", "duration"),
        "pretax_income": (["IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest"], "USD", "duration"),
        "income_tax": (["IncomeTaxExpenseBenefit"], "USD", "duration"),
        "net_income_usb": (["NetIncomeLoss"], "USD", "duration"),
        "net_income_common": (["NetIncomeLossAvailableToCommonStockholdersBasic"], "USD", "duration"),
        "preferred_dividends": (["PreferredStockDividendsIncomeStatementImpact", "PreferredStockDividendsAndOtherAdjustments"], "USD", "duration"),
        "eps_basic": (["EarningsPerShareBasic"], "USD/shares", "duration"),
        "eps_diluted": (["EarningsPerShareDiluted"], "USD/shares", "duration"),
        "shares_basic_avg": (["WeightedAverageNumberOfSharesOutstandingBasic"], "shares", "duration"),
        "shares_diluted_avg": (["WeightedAverageNumberOfDilutedSharesOutstanding"], "shares", "duration"),
        "dps": (["CommonStockDividendsPerShareDeclared", "CommonStockDividendsPerShareCashPaid"], "USD/shares", "duration"),
        "sbc": (["ShareBasedCompensation", "AllocatedShareBasedCompensationExpense"], "USD", "duration"),
        "cfo": (["NetCashProvidedByUsedInOperatingActivities"], "USD", "duration"),
        "cfi": (["NetCashProvidedByUsedInInvestingActivities"], "USD", "duration"),
        "cff": (["NetCashProvidedByUsedInFinancingActivities"], "USD", "duration"),
        "common_dividends_paid": (["PaymentsOfDividendsCommonStock"], "USD", "duration"),
        "preferred_dividends_paid": (["PaymentsOfDividendsPreferredStockAndPreferenceStock"], "USD", "duration"),
        "buybacks": (["PaymentsForRepurchaseOfCommonStock"], "USD", "duration"),
        "total_assets": (["Assets"], "USD", "instant"),
        "cash_and_due": (["CashAndDueFromBanks", "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents"], "USD", "instant"),
        "loans_gross": (["LoansAndLeasesReceivableNetOfDeferredIncome", "FinancingReceivableExcludingAccruedInterestBeforeAllowanceForCreditLoss"], "USD", "instant"),
        "acl_loans": (["FinancingReceivableAllowanceForCreditLosses", "LoansAndLeasesReceivableAllowance"], "USD", "instant"),
        "goodwill": (["Goodwill"], "USD", "instant"),
        "intangibles": (["IntangibleAssetsNetExcludingGoodwill", "FiniteLivedIntangibleAssetsNet"], "USD", "instant"),
        "deposits": (["Deposits"], "USD", "instant"),
        "short_term_borrowings": (["ShortTermBorrowings"], "USD", "instant"),
        "long_term_debt": (["LongTermDebt"], "USD", "instant"),
        "total_liabilities": (["Liabilities"], "USD", "instant"),
        "preferred_stock": (["PreferredStockValue"], "USD", "instant"),
        "stockholders_equity": (["StockholdersEquity"], "USD", "instant"),
        "total_equity": (["StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest"], "USD", "instant"),
        "aoci": (["AccumulatedOtherComprehensiveIncomeLossNetOfTax"], "USD", "instant"),
        "common_shares_out": (["CommonStockSharesOutstanding", "EntityCommonStockSharesOutstanding"], "shares", "instant"),
    }
    summary = {}
    for k, (tags, unit, ptype) in specs.items():
        summary[k] = parse_xbrl_facts(cf, tags, unit=unit, period_type=ptype)
    (DATA_DIR / "xbrl_summary.json").write_text(json.dumps(summary, indent=2))
    print("\n=== USB XBRL KEY SUMMARY ===")
    for k in ["net_interest_income", "noninterest_income", "total_revenue", "provision", "noninterest_expense", "net_income_usb", "net_income_common", "eps_diluted", "shares_diluted_avg", "dps", "sbc"]:
        s = summary.get(k, {})
        ann = {y: v["val"] for y, v in sorted(s.get("annual", {}).items())}
        y9 = {y: v["val"] for y, v in sorted(s.get("ytd_9m", {}).items())}
        print(f"  {k:22s} ({s.get('tag')}): annual={ann} | 9M={y9}")
    for k in ["total_assets", "loans_gross", "acl_loans", "deposits", "long_term_debt", "goodwill", "intangibles", "preferred_stock", "stockholders_equity", "aoci", "common_shares_out"]:
        s = summary.get(k, {})
        inst = {d: v["val"] for d, v in sorted(s.get("instant", {}).items()) if d.endswith(("-12-31", "-09-30"))}
        print(f"  {k:22s} ({s.get('tag')}): inst={inst}")


def fetch_peer_sec_comps():
    print("\nFetching live SEC XBRL for 11 Peer Banks...")
    peer_mkt = json.loads((DATA_DIR / "peer_market_data.json").read_text())
    results = {}
    for tk, cik in PEERS.items():
        try:
            if tk == "USB":
                cf = json.loads((DATA_DIR / "sec_companyfacts.json").read_text())
            else:
                url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
                cf = json.loads(sec_get(url))
                time.sleep(0.18)

            def get_latest_inst(tags, unit="USD"):
                r = parse_xbrl_facts(cf, tags, unit=unit, period_type="instant")
                inst = r.get("instant", {})
                dates = sorted([d for d in inst if d >= "2025-12-31"])
                if not dates:
                    return None, None
                d = dates[-1]
                return inst[d]["val"], d

            def get_ltm(tags, unit="USD"):
                r = parse_xbrl_facts(cf, tags, unit=unit, period_type="duration")
                ann25 = r.get("annual", {}).get("2025", {}).get("val")
                m9_26 = r.get("ytd_9m", {}).get("2026", {}).get("val")
                m9_25 = r.get("ytd_9m", {}).get("2025", {}).get("val")
                if ann25 is not None and m9_26 is not None and m9_25 is not None:
                    return ann25 + m9_26 - m9_25, "LTM 3Q26"
                elif ann25 is not None:
                    return ann25, "FY2025"
                return None, None

            assets, bs_dt = get_latest_inst(["Assets"])
            eq, _ = get_latest_inst(["StockholdersEquity"])
            pref, _ = get_latest_inst(["PreferredStockValue", "PreferredStockLiquidationPreferenceValue"])
            pref = pref or 0.0
            gw, _ = get_latest_inst(["Goodwill"])
            gw = gw or 0.0
            intang, _ = get_latest_inst(["IntangibleAssetsNetExcludingGoodwill", "FiniteLivedIntangibleAssetsNet"])
            intang = intang or 0.0
            shs, shs_dt = get_latest_inst(["CommonStockSharesOutstanding", "EntityCommonStockSharesOutstanding"], unit="shares")

            # Also get FY2025 ending TCE for avg TCE in ROTCE
            eq_r = parse_xbrl_facts(cf, ["StockholdersEquity"], period_type="instant").get("instant", {})
            pref_r = parse_xbrl_facts(cf, ["PreferredStockValue"], period_type="instant").get("instant", {})
            gw_r = parse_xbrl_facts(cf, ["Goodwill"], period_type="instant").get("instant", {})
            int_r = parse_xbrl_facts(cf, ["IntangibleAssetsNetExcludingGoodwill", "FiniteLivedIntangibleAssetsNet"], period_type="instant").get("instant", {})
            tce_now = (eq or 0) - pref - gw - intang
            eq_25 = eq_r.get("2025-12-31", {}).get("val") or eq or 0
            pref_25 = pref_r.get("2025-12-31", {}).get("val") or pref
            gw_25 = gw_r.get("2025-12-31", {}).get("val") or gw
            int_25 = int_r.get("2025-12-31", {}).get("val") or intang
            tce_25 = eq_25 - pref_25 - gw_25 - int_25
            avg_tce = (tce_now + tce_25) / 2.0 if tce_25 > 0 else tce_now

            ni_com, ni_per = get_ltm(["NetIncomeLossAvailableToCommonStockholdersBasic", "NetIncomeLoss"])
            nii, _ = get_ltm(["InterestIncomeExpenseNet"])
            nonii, _ = get_ltm(["NoninterestIncome"])
            rev_ltm, _ = get_ltm(["Revenues", "RevenuesNetOfInterestExpense"])
            if rev_ltm is None and nii is not None and nonii is not None:
                rev_ltm = nii + nonii
            nonie, _ = get_ltm(["NoninterestExpense"])
            eps_ltm, _ = get_ltm(["EarningsPerShareDiluted"], unit="USD/shares")
            dps_ltm, _ = get_ltm(["CommonStockDividendsPerShareDeclared", "CommonStockDividendsPerShareCashPaid"], unit="USD/shares")

            px = peer_mkt.get(tk, {}).get("price")
            mcap_m = (px * shs / 1e6) if (px and shs) else None
            bvps = ((eq - pref) / shs) if (eq and shs) else None
            tbvps = (tce_now / shs) if (tce_now and shs) else None
            rotce = (ni_com / avg_tce) if (ni_com and avg_tce > 0) else None
            eff = (nonie / rev_ltm) if (nonie and rev_ltm and rev_ltm > 0) else None
            ptbv = (px / tbvps) if (px and tbvps and tbvps > 0) else None
            pb = (px / bvps) if (px and bvps and bvps > 0) else None
            pe_ltm = (px / eps_ltm) if (px and eps_ltm and eps_ltm > 0) else None
            div_y = (dps_ltm / px) if (px and dps_ltm and dps_ltm > 0) else None

            results[tk] = {
                "cik": cik,
                "price": px,
                "price_date": peer_mkt.get(tk, {}).get("price_date"),
                "bs_date": bs_dt,
                "ltm_period": ni_per,
                "shares_m": round(shs / 1e6, 2) if shs else None,
                "mcap_m": round(mcap_m, 1) if mcap_m else None,
                "assets_m": round(assets / 1e6, 1) if assets else None,
                "common_equity_m": round((eq - pref) / 1e6, 1) if eq else None,
                "tce_m": round(tce_now / 1e6, 1) if tce_now else None,
                "bvps": round(bvps, 2) if bvps else None,
                "tbvps": round(tbvps, 2) if tbvps else None,
                "ltm_rev_m": round(rev_ltm / 1e6, 1) if rev_ltm else None,
                "ltm_ni_common_m": round(ni_com / 1e6, 1) if ni_com else None,
                "ltm_eps": round(eps_ltm, 2) if eps_ltm else None,
                "ltm_dps": round(dps_ltm, 2) if dps_ltm else None,
                "ltm_rotce": round(rotce, 4) if rotce else None,
                "ltm_efficiency": round(eff, 4) if eff else None,
                "ptbv": round(ptbv, 2) if ptbv else None,
                "pb": round(pb, 2) if pb else None,
                "pe_ltm": round(pe_ltm, 2) if pe_ltm else None,
                "div_yield": round(div_y, 4) if div_y else None,
            }
            print(f"  {tk:4s} ({bs_dt}): px=${px} mcap=${(mcap_m or 0)/1e3:.1f}B assets=${(assets or 0)/1e9:.0f}B TBVPS=${tbvps:.2f} P/TBV={ptbv:.2f}x ROTCE={(rotce or 0)*100:.1f}% Eff={(eff or 0)*100:.1f}% LTM_EPS=${eps_ltm}")
        except Exception as exc:
            print(f"  ERROR peer {tk}: {exc}")

    (DATA_DIR / "peer_bank_sec_comps.json").write_text(json.dumps(results, indent=2))


if __name__ == "__main__":
    download_usb_filings()
    parse_usb_xbrl()
    fetch_peer_sec_comps()
