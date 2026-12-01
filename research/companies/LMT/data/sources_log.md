# Data Sources & Extraction Log — Lockheed Martin Corporation (NYSE: LMT)

- **CIK:** `0000936468`
- **Report Date:** `2026-11-30` (Market Data Close: `2026-11-27`)
- **SEC EDGAR User-Agent:** `EquityResearchHarness research@example.com`

## Local Primary Data Files (`research/companies/LMT/data/`)
1. `sec_companyfacts.json` — SEC EDGAR XBRL Company Facts API (`CIK0000936468.json`, pulled 2026-11-30)
2. `sec_submissions.json` — SEC EDGAR Submissions Metadata (`CIK0000936468.json`, pulled 2026-11-30)
3. `fy2025_10k.htm` / `.txt` — FY2025 Form 10-K (period ended 2025-12-31, filed 2026-01-29, acc `0001628280-26-004195`)
4. `q1_2026_10q.htm` / `.txt` — Q1 2026 Form 10-Q (period ended 2026-03-29, filed 2026-04-23)
5. `q2_2026_10q.htm` / `.txt` — Q2 2026 Form 10-Q (period ended 2026-06-28, filed 2026-07-23)
6. `q3_2026_10q.htm` / `.txt` — Q3 2026 Form 10-Q (period ended 2026-09-27, filed 2026-10-22, acc `0001628280-26-066928`)
7. `q3_2026_8k.htm` / `.txt` & `q3_2026_er.htm` / `.txt` — Q3 2026 Form 8-K & Exhibit 99.1 Earnings Release (filed 2026-10-22)
8. `q4_2025_8k.htm` / `.txt` & `q4_2025_er.htm` / `.txt` — Q4/FY2025 Form 8-K & Exhibit 99.1 Earnings Release (filed 2026-01-29)
9. `fy2026_def14a.htm` / `.txt` — FY2026 Definitive Proxy Statement (filed 2026-03-26, meeting 2026-05-12)
10. `lmt_price_history.csv`, `sp500_price_history.csv`, `ita_price_history.csv`, `tnx_history.csv` — 5-year daily market series from Yahoo Finance (`yfinance`, through 2026-11-27 close)
11. `yfinance_peers.json` & `yfinance_peers_detailed.json` — Market quotes & forward consensus for `LMT`, `NOC`, `GD`, `RTX`, `LHX`, `HII`, `LDOS`, `BAESY`, `BA` (as of 2026-11-27 close)
