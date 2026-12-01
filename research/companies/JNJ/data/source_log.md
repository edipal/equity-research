# Johnson & Johnson (NYSE: JNJ | CIK 0000200406) — Primary Data Source Log

**Report Date:** 2026-11-30 | **Market Close Reference:** 2026-11-27  
**Status:** `DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)`

## 1. SEC EDGAR Primary Filings (CIK `0000200406`)
| Filing | Period End | Filing Date | Accession Number | Local File | SEC EDGAR URL |
|---|---|---|---|---|---|
| XBRL Company Facts | Through Q3 2026 | 2026-11-30 pull | CIK0000200406 | `data/sec_companyfacts.json` | https://data.sec.gov/api/xbrl/companyfacts/CIK0000200406.json |
| Submissions Index | Through Q3 2026 | 2026-11-30 pull | CIK0000200406 | `data/sec_submissions.json` | https://data.sec.gov/submissions/CIK0000200406.json |
| Form 10-Q (Q3 2026) | 2026-09-27 | 2026-10-21 | 0000200406-26-000197 | `data/q3_2026_10q.htm` | https://www.sec.gov/Archives/edgar/data/200406/000020040626000197/jnj-20260927.htm |
| Form 8-K (Q3 2026 Earnings) | 2026-10-13 | 2026-10-13 | 0000200406-26-000189 | `data/q3_2026_er_a2026q3exhibit991.htm`, `992.htm` | https://www.sec.gov/Archives/edgar/data/200406/000020040626000189/a2026q3exhibit991.htm |
| Form 8-K (Ovarian Talc Resolution) | 2026-07-27 | 2026-07-28 | 0000200406-26-000155 | `data/8k_talc_exhibit991.htm` | https://www.sec.gov/Archives/edgar/data/200406/000020040626000155/exhibit991.htm |
| Form DEF 14A (2026 Proxy) | 2026-03-11 | 2026-03-11 | 0000200406-26-000063 | `data/def14a_2026.htm` | https://www.sec.gov/Archives/edgar/data/200406/000020040626000063/jnj-20260309.htm |
| Form 10-K (FY2025 Annual Report) | 2025-12-28 | 2026-02-11 | 0000200406-26-000016 | `data/fy2025_10k.htm` | https://www.sec.gov/Archives/edgar/data/200406/000020040626000016/jnj-20251228.htm |
| Form 8-K (Q4 & FY2025 Earnings) | 2026-01-21 | 2026-01-21 | 0000200406-26-000002 | `data/q4_2025_er_a2025q4exhibit991.htm`, `992.htm` | https://www.sec.gov/Archives/edgar/data/200406/000020040626000002/a2025q4exhibit991.htm |
| Form 10-K (FY2023 Annual Report) | 2023-12-31 | 2024-02-16 | 0000200406-24-000013 | `data/fy2023_10k.htm` | https://www.sec.gov/Archives/edgar/data/200406/000020040624000013/jnj-20231231.htm |

## 2. Market, Benchmark & Peer Data (`yfinance`, Close as of 2026-11-27)
- **Target:** `JNJ` — Close `$275.51`, 52W Range `$199.91–$290.25`, Basic Shares `2,407.31M` (Q3 2026 10-Q cover as of 2026-10-15), Indicated Annual Dividend `$5.36/sh` (`$1.34/qtr`, 64th consecutive annual increase announced 2026-04-14).
- **Rates & Benchmarks:** `^TNX` (US 10Y Treasury Yield = `4.936%`), `^GSPC` (`7,297.49`), `XLV` (`184.20`).
- **Hybrid Peer Group (10 Peers):**
  - *Large-Cap Biopharma (6):* `LLY`, `ABBV`, `MRK`, `BMY`, `PFE`, `AMGN`
  - *Large-Cap MedTech (4):* `ABT`, `SYK`, `BSX`, `MDT`
- Stored locally in `data/yfinance_summary.json` and 5-year daily CSVs `data/hist_<TICKER>.csv`.

## 3. Official Company Press Releases & Credit Agency Verification
- Johnson & Johnson Investor Relations — Q3 2026 Earnings Release & Presentation (2026-10-13): https://www.investor.jnj.com/investor-news/news-details/2026/Johnson--Johnson-reports-Q3-2026-results-raises-2026-guidance/default.aspx
- Johnson & Johnson — Proposed Resolution of Ovarian Talc Litigation (2026-07-27): SEC Form 8-K Ex. 99.1 (2026-07-28)
- Johnson & Johnson — 64th Consecutive Year of Dividend Increase (`$1.34/qtr`, 2026-04-14): https://www.investor.jnj.com/investor-news/news-details/2026/Johnson--Johnson-Announces-64th-Consecutive-Year-of-Dividend-Increase-Raises-Quarterly-Dividend-by-3-1/default.aspx
- Johnson & Johnson — Intent to Separate Orthopaedics Business (DePuy Synthes) (2025-10-14): https://www.investor.jnj.com/investor-news/news-details/2025/Johnson--Johnson-Announces-Intent-to-Separate-Its-Orthopaedics-Business/default.aspx
- Johnson & Johnson — Closes Intra-Cellular Therapies Acquisition (`$14.6B` equity / `$14.5B` net cash, 2025-04-02): https://www.investor.jnj.com/investor-news/news-details/2025/Johnson--Johnson-Closes-Landmark-Intra-Cellular-Therapies-Inc--Acquisition-to-Solidify-Neuroscience-Leadership/default.aspx
- Johnson & Johnson — Tom Cavanaugh Appointed EVP, Worldwide Chairman Innovative Medicine (2026-08-04, effective Sept 1, 2026): https://www.jnj.com/leadership/tom-cavanaugh
- Credit Ratings: S&P Global `AAA` / Moody's `Aaa` (one of only two U.S. publicly traded corporations holding dual AAA/Aaa ratings alongside Microsoft, verified Oct–Nov 2026).
