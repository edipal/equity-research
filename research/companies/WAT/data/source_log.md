# Waters Corporation (`NYSE: WAT`, CIK `0001000697`) — Primary Data Source Log

**Report Date:** `2026-11-30` | **Market Data Close Date:** `2026-11-27`

## 1. Primary SEC EDGAR Filings (Downloaded & Verified via `SEC_EDGAR_USER_AGENT`)
- `sec_submissions.json` — SEC EDGAR Submissions Feed (`https://data.sec.gov/submissions/CIK0001000697.json`), fetched `2026-11-30`.
- `sec_companyfacts.json` — SEC EDGAR XBRL Company Facts (`https://data.sec.gov/api/xbrl/companyfacts/CIK0001000697.json`), fetched `2026-11-30` (4.94 MB; verified live against SEC EDGAR via `verify_coverage.py`).
- `q3_2026_10q.html` — Form 10-Q for Q3 2026 ended October 3, 2026 (filed `2026-11-10`, Accession `0001193125-26-455594`): post-BDS 3 reportable segments (`A&MS`, `Biosciences`, `Advanced Diagnostics`), Note 4 BDS Reverse Morris Trust purchase price allocation (`38.542M` shares issued, `$12,899M` consideration, `$4,000M` assumed debt), Note 5 5-year intangibles amortization schedule (`$954M–$1,078M`), Note 6 `$3.5B` March 2026 Senior Notes & `$5,133M` total gross debt, Note 1 `$108M` MOBILion Systems cash acquisition (Nov 2, 2026), and cover-page basic share count (`98,285,634` as of Nov 6, 2026).
- `q3_2026_ex99_1.html` — Form 8-K Exhibit 99.1 Q3 2026 Earnings Release (filed `2026-11-03`, Accession `0001193125-26-444400`): raised FY2026 revenue guidance (`$6,479M–$6,497M`), Adjusted EPS guidance (`$14.60–$14.70`), Non-GAAP reconciliations (SBC strictly expensed).
- `feb09_2026_8k_a.html` & `feb09_2026_8k_b.html` — Form 8-K BDS RMT Closing, SpinCo Term Loan Credit Agreement, and Q4/FY2025 Earnings Release (filed `2026-02-09`).
- `fy2025_10k.html` — FY2025 Form 10-K (filed `2026-02-23`, Accession `0001193125-26-062604`): FY2023–FY2025 audited GAAP statements, revenue by customer class/geography/division, Note 8 legacy debt, Note 13 stock options (`0.606M` @ `$303.53` WAEP) & unvested RSUs (`0.270M`), executive officer bios.
- `def14a_2026.html` — 2026 Definitive Proxy Statement (filed `2026-04-09`, Accession `0001193125-26-149657`): Board of Directors (11 members incl. Chair Dr. Flemming Ørnskov & Dr. Claire M. Fraser), NEO compensation, and beneficial ownership as of March 24, 2026.
- FY2023 Form 10-K (filed `2024-02-27`, Accession `0001193125-24-047491`): FY2021–FY2022 historical CapEx, segment, end-market, and geographic disaggregation.

## 2. Market & Peer Comparables Data (`yfinance`, Close `2026-11-27`)
- `wat_history.csv` & `sp500_history.csv` — Daily historical closes (`2024-01-01` through `2026-11-27`); `WAT` close = `$460.88`, 52W range = `$282.77–$483.33`, US 10Y Treasury (`^TNX`) = `4.94%` (`0.04936`), 5Y monthly beta = `1.148`.
- `yfinance_market_peers.json` & `peers_2026-11-27.json` — Verified closing prices and LTM/NTM fundamentals for 8 Life Sciences Tools peers (`A`, `TMO`, `DHR`, `MTD`, `BRKR`, `RVTY`, `BIO`, `ILMN`).
- `audited_model_summary.json` — Complete snapshot of LibreOffice-recalculated outputs across Bear (`Case=1`), Base (`Case=2`), and Bull (`Case=3`) scenarios from `WAT_Financial_Model_2026-11-30.xlsx`.
