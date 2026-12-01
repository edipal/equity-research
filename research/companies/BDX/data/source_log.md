# Becton, Dickinson and Company (NYSE: BDX) — Primary Data Source Log

**Report Date:** 2026-11-30  
**Market Close / Valuation As-Of Date:** 2026-11-27  
**SEC CIK:** 0000010795 | **Fiscal Year-End:** September 30  
**Status:** `DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)`

---

## 1. Primary SEC EDGAR Filings (Verified Live via `data.sec.gov`)

| Document | Filing Date | Report Period | Accession Number | Local File / URL |
|---|---|---|---|---|
| **FY2026 Form 10-K** | 2026-11-24 | FY Ended 2026-09-30 | `0000010795-26-000039` | `data/fy2026_10k.html` — https://www.sec.gov/Archives/edgar/data/10795/000001079526000039/bdx-20260930.htm |
| **Q4 & FY2026 Earnings Form 8-K (Ex. 99.1)** | 2026-11-05 | Q4 & FY2026 + FY2027 Guidance | `0001628280-26-070511` | `data/q4_fy26_8k_ex9919302026.htm` — https://www.sec.gov/Archives/edgar/data/10795/000162828026070511/ex9919302026.htm |
| **Waters RMT Closing Form 8-K** | 2026-02-09 | Event Date 2026-02-09 | `0001193125-26-042827` | `data/feb09_8k_042827_d104936d8k.htm` — https://www.sec.gov/Archives/edgar/data/10795/000119312526042827/d104936d8k.htm |
| **2026 Proxy Statement (DEF 14A)** | 2025-12-18 | Record Date 2025-12-08 | `0001628280-25-057846` | `data/def14a_2025.html` — https://www.sec.gov/Archives/edgar/data/10795/000162828025057846/bdx-20251217.htm |
| **SEC EDGAR XBRL Company Facts** | 2026-11-30 | Historical FY2022–FY2026 | Live API Snapshot | `data/sec_companyfacts.json` — https://data.sec.gov/api/xbrl/companyfacts/CIK0000010795.json |
| **SEC EDGAR Submissions Index** | 2026-11-30 | All Filings | Live API Snapshot | `data/sec_submissions.json` — https://data.sec.gov/submissions/CIK0000010795.json |

---

## 2. Live Market Data & Peer Comps Feed (Verified via `yfinance`)

| Dataset | As-Of Date | Coverage | Local File |
|---|---|---|---|
| **BDX & Peer Market Snapshot** | 2026-11-27 Close | `BDX`, `MDT`, `ABT`, `SYK`, `BSX`, `BAX`, `ZBH`, `EW`, `GEHC`, `STE` (`HOLX` verified delisted/taken private) | `data/peers_2026-11-27.json` |
| **BDX 2-Year Daily Price History** | 2024-11-27 to 2026-11-30 | Close, High, Low, Volume; 52W range `$139.29–$222.78` | `data/bdx_history.csv` |
| **S&P 500 (`^GSPC`) 2-Year History** | 2024-11-27 to 2026-11-30 | Benchmark relative return & 5Y weekly beta (`n=261`) | `data/sp500_history.csv` |
| **10-Year U.S. Treasury (`^TNX`)** | 2026-11-27 Close | Risk-Free Rate = `4.936%` | `data/yfinance_market_peers.json` |

---

## 3. Key Accounting & Perimeter Notes

- **Continuing Operations Perimeter ("New BD"):** Effective February 9, 2026, BD completed the tax-free Reverse Morris Trust spin-off and merger of its former Biosciences & Diagnostic Solutions (Life Sciences) segment with Waters Corporation (`NYSE: WAT`). All historical financial statements (`FY2024A–FY2026A`) are recast on a **Continuing Operations** basis per the FY2026 Form 10-K (filed November 24, 2026).
- **4-Segment Reporting Structure:** Effective October 1, 2025 (and following elimination of Life Sciences post-RMT), New BD reports four segments: **Medical Essentials**, **Connected Care**, **BioPharma Systems**, and **Interventional**.
- **GAAP vs. Non-GAAP Discipline:** Stock-Based Compensation (`$252M` FY2026A) is strictly expensed in GAAP EBIT, Non-GAAP Adjusted EBIT, and DCF Unlevered Free Cash Flow. Acquisition intangible amortization (`$1,487M` FY2026A, declining to `$959M` by FY2031E per Note 13) sits in GAAP COGS and is explicitly reconciled to Adjusted Gross Margin and Adjusted Diluted EPS.
