# Salesforce, Inc. (NYSE: CRM) — Primary Data Source Log

**Report Date:** 2026-11-30  
**Market Close / Valuation Date:** 2026-11-27  
**SEC CIK:** `0001108524`  
**Fiscal Calendar:** Fiscal Year ends January 31 (`FY2026` ended January 31, 2026; `Q2 FY2027` ended July 31, 2026)  

## 1. Primary SEC EDGAR Filings (CIK `0001108524`)

| Document | Filing Date | Period / Event Date | Accession Number | Key Data Extracted |
|---|---|---|---|---|
| **Form 10-K (FY2026)** | 2026-03-02 | FY Ended 2026-01-31 | `0001108524-26-000060` | FY2024–FY2026 GAAP IS/BS/CF, 5-cloud revenue disaggregation, geography, RPO ($72.4B) / cRPO ($35.1B), employees (83,334), Informatica acquisition ($6B credit facilities), lease & SBC footnotes |
| **Form 10-K (FY2024)** | 2024-03-06 | FY Ended 2024-01-31 | `0001108524-24-000005` | FY2022–FY2023 historical GAAP IS/BS/CF, 5-cloud and geographic revenue disaggregation |
| **Form 10-Q (Q2 FY2027)** | 2026-08-27 | 3M & 6M Ended 2026-07-31 | `0001108524-26-000190` | Q2/6M FY27 IS/BS/CF, Strategic Investments ($11,324M; +$3,171M 6M gains), Debt ($39,288M carrying / $39,500M principal), $25B ASR mechanics (103M initial shares @ $198.34, $4.6B unsettled in APIC), 823M basic shares (Aug 20, 2026), RSU/Option overhang (33M expected to vest, 7M options @ $205.71) |
| **Form 8-K (Q2 FY2027 Earnings)** | 2026-08-26 | 2026-08-26 | `0001108524-26-000187` | Exhibit 99.1: Q2 FY27 results, cRPO ($33.5B, +14% YoY), AI & Data ARR (~$4B), Informatica Q2 contribution ($456M), Q3 FY27 & raised FY27 guidance ($46.1B–$46.4B rev, 20.1% GAAP / 34.3% Non-GAAP EBIT margin, $10.21–$10.25 GAAP / $16.67–$16.71 Non-GAAP EPS, 838M FY27E diluted shares) |
| **Form 8-K (Braze Acquisition)** | 2026-10-20 | 2026-10-20 | `0001193125-26-425881` | Exhibits 99.1 & 99.2: Definitive agreement to acquire Braze (NASDAQ: BRZE) for ~$5.66B EV ($47.50/share all-cash), expected close FY2028; no change to FY27 guidance |
| **Form 8-K (Investor Day)** | 2026-09-17 | 2026-09-16 | `0001108524-26-000210` | September 16, 2026 Investor Day disclosure |
| **Form 8-K (Senior Notes Offering)** | 2026-03-13 | 2026-03-13 | `0001193125-26-106356` | $25.0B 8-tranche Senior Notes offering (4.50%–6.70%, due 2028–2066) funding $25B ASR |
| **Form 8-K (Informatica Close)** | 2025-11-18 | 2025-11-18 | `0001108524-25-000207` | Completion of Informatica acquisition ($4B 364-day + $2B 3-year credit agreements, later refinanced into $6B 2026 Term Loan) |
| **Form 8-K (Leadership Update)** | 2026-08-05 | 2026-08-05 | `0001108524-26-000160` | Srini Tallapragada transition from President & Chief Engineering/CSO to Special Advisor through Aug 2027 |
| **Form DEF 14A (2026 Proxy)** | 2026-04-16 | Annual Meeting 2026-05-28 | `0001108524-26-000085` | Executive biographies (Marc Benioff, Robin Washington, Parker Harris, Miguel Milano), board composition (Arnold Donald Lead Independent Director, Mason Morfit / ValueAct, David Kirk), beneficial ownership (Vanguard 10.2%, BlackRock 8.9%, State Street 6.0%, Marc Benioff 2.8%, insiders 3.5%), FY26 Non-GAAP reconciliations |
| **SEC XBRL Companyfacts** | Live pull 2026-11-30 | Full history | `sec_companyfacts.json` | Automated XBRL verification ground truth for Pillar 1 (`verify_coverage.py`) |

## 2. Market & Peer Data (`yfinance`, as of 2026-11-27 Market Close)
- **CRM Closing Price (2026-11-27):** `$198.21` (`52-Week Range: $146.32 – $269.11`, 5Y monthly beta `1.233`, annualized dividend `$1.76/sh` = `0.89%` yield).
- **US 10-Year Treasury Yield (`^TNX`, 2026-11-27 close):** `4.936%` (`4.94%`).
- **EUR/USD Spot Rate (`EURUSD=X`, 2026-11-27):** `1.0884` (used to convert SAP SE EUR statements into USD).
- **Enterprise Software Peer Comps (`yfinance`, 2026-11-27):** `MSFT`, `ORCL`, `SAP`, `NOW`, `ADBE`, `INTU`, `WDAY`, `HUBS` saved in `yfinance_market_peers.json`.
- **5-Year Daily Price History:** `crm_price_history_5y.csv` and `sp500_price_history_5y.csv`.
