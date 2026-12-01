# Data Source & Verification Log — TC Energy Corporation (`NYSE: TRP` | `TSX: TRP.TO`)

- **Report Date:** 2026-11-30
- **Valuation / Market Close Date:** 2026-11-27
- **SEC CIK:** `0001232384` (MJDS Form 40-F / Form 6-K Filer; US GAAP in CAD)

## 1. Primary SEC EDGAR Filings Downloaded (`research/companies/TRP/data/`)
| File | Filing Type | Filing Date | Accession Number | Description |
|---|---|---|---|---|
| `sec_submissions.json` | EDGAR API | 2026-11-30 | CIK 0001232384 | Complete SEC filing history through Nov 16, 2026 |
| `sec_companyfacts.json` | EDGAR XBRL | 2026-11-30 | CIK 0001232384 | 538 US GAAP CAD XBRL concepts (verified live) |
| `fy2025_aif.txt` | Form 40-F | 2026-02-13 | `0001232384-26-000015` | FY2025 Annual Information Form (officers, ratings, employees, assets) |
| `fy2025_mda.txt` | Form 40-F | 2026-02-13 | `0001232384-26-000015` | FY2025 MD&A (segment Comparable EBITDA, operations, risks) |
| `fy2025_fs.txt` | Form 40-F | 2026-02-13 | `0001232384-26-000015` | FY2025 Audited US GAAP Consolidated Financial Statements & Notes |
| `fy2025_er.txt` | Form 6-K | 2026-02-13 | `0001232384-26-000014` | Q4 / FY2025 Earnings News Release |
| `proxy_2026.txt` | Form 6-K | 2026-03-20 | `0001232384-26-000023` | 2026 Management Information Circular (governance, comp, ownership) |
| `q1_2026_er.txt` | Form 6-K | 2026-05-01 | `0001232384-26-000029` | Q1 2026 Earnings Release |
| `q2_2026_er.txt` | Form 6-K | 2026-07-30 | `0001232384-26-000045` | Q2 2026 Earnings Release |
| `q3_2026_er.txt` | Form 6-K | 2026-11-05 | `0001232384-26-000060` | Q3 2026 Earnings Release (2026/2027/2031 outlook, debt/EBITDA recon) |
| `q3_2026_fs.txt` | Form 6-K | 2026-11-05 | `0001232384-26-000060` | Q3 2026 Unaudited Condensed Consolidated US GAAP Financial Statements |
| `q3_2026_mda.txt` | Form 6-K | 2026-11-05 | `0001232384-26-000060` | Q3 2026 MD&A (C$24.7B secured capital program, rate cases, projects) |
| `sep22_2026_6k.txt` | Form 6-K | 2026-09-22 | `0001232384-26-000047` | Sale of Guadalajara-Manzanillo Pipeline (C$560M / US$400M) |
| `sep29_2026_6k.txt` | Form 6-K | 2026-09-29 | `0001232384-26-000050` | Coastal GasLink Phase 2 FID (LNG Canada Execution Manager) |
| `oct13_2026_6k.txt` | Form 6-K | 2026-10-13 | `0001232384-26-000055` | Indigenous Investment in Coastal GasLink (5 First Nations) |
| `nov16_2026_6k.txt` | Form 6-K | 2026-11-16 | `0001232384-26-000064` | NGTL System Growth & Proposed 370-km Alberta Growth Connector |

## 2. Market, FX, Macro & Peer Data (`research/companies/TRP/data/`)
- `trp_usd_history.csv`, `trp_cad_history.csv`, `usdcad_history.csv`, `sp500_history.csv`, `tsx_history.csv`, `amlp_history.csv`, `tnx_history.csv`: 5-year daily market series through `2026-11-27` via `yfinance`.
- `yfinance_market_peers.json` & `peer_details.json`: Verified closing prices, market caps, balance sheet items, betas, multiples, and dividends as of `2026-11-27` for `TRP`, `TRP.TO`, `ENB`, `ENB.TO`, `WMB`, `KMI`, `EPD`, `OKE`, `TRGP`, `PBA`, `PPL.TO`, `SOBO`.
- Canada 10-Year GoC Benchmark Yield: `3.65%` (Bank of Canada / YCharts as of Nov 25–27, 2026).
- `model_snapshot.json` & `coverage_manifest.json`: Cached Excel model snapshot and declarative coverage manifest.
