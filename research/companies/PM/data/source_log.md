# Philip Morris International Inc. (NYSE: PM) — Data Source & Provenance Log

**Prepared:** 2026-11-30 | **SEC CIK:** 0001413329 | **Market Close As-Of Date:** 2026-11-27

## 1. Primary SEC EDGAR Filings (Downloaded & Verified Locally)
- `sec_companyfacts.json` — SEC EDGAR XBRL Company Facts (`https://data.sec.gov/api/xbrl/companyfacts/CIK0001413329.json`), fetched 2026-11-30 (`4,647,138` bytes).
- `sec_submissions.json` — SEC EDGAR Submissions Index (`https://data.sec.gov/submissions/CIK0001413329.json`), fetched 2026-11-30 (`174,628` bytes).
- `fy25_10k.htm` / `fy25_10k.txt` — FY2025 Form 10-K (period ended 2025-12-31, filed 2026-02-06, acc `0001628280-26-005939`).
- `q3_26_10q.htm` / `q3_26_10q.txt` — Q3 2026 Form 10-Q (period ended 2026-09-30, filed 2026-10-23, acc `0001628280-26-066976`).
- `q3_26_earnings_release.htm` / `q3_26_earnings_release.txt` — Q3 2026 Form 8-K Exhibit 99.1 Earnings Release (filed 2026-10-21, acc `0001628280-26-066596`).
- `def14a_2026.htm` / `def14a_2026.txt` — FY2026 Definitive Proxy Statement (filed 2026-03-26, acc `0001628280-26-021169`).
- `fy23_10k.txt` — FY2023 Form 10-K (filed 2024-02-08, acc `0001413329-24-000013`) used for FY2021A–FY2022A statements and segment reconciliations.
- Form 8-K (filed 2026-05-20, acc `0001628280-26-036721`, Exhibit `a2026-05x20release.htm`) — Appointment of Massimo Andolina as Group CFO effective August 1, 2026.

## 2. Market Data & Peer Comps Sources (`2026-11-27` Close)
- `market_data.json`, `pm_price_history.csv`, `sp500_price_history.csv` — Yahoo Finance historical prices for `PM` ($187.80 close; 52W intraday range $146.35–$214.35), `^GSPC` (7,297.49), `^TNX` (4.936%), `GBPUSD=X` (1.3082), `JPY=X` (159.683), and peer tickers (`MO` $76.89, `BTI` $60.40, `IMBBY` $45.92, `JAPAY` $18.04, `KO` $97.40, `PEP` $144.60, `MDLZ` $67.77).
- `peers_sec.json` — Primary SEC EDGAR `companyfacts` for `MO` (CIK 0000764180), `KO` (CIK 0000021344), `PEP` (CIK 0000077476), `MDLZ` (CIK 0001103982), and `BTI` (CIK 0001303523); Imperial Brands FY2026 RNS (2026-11-17); Japan Tobacco FY2025/H1 2026 releases (2026-07-30).
- `model_snapshot.json` — Programmatically exported cached values from verified `PM_Financial_Model_2026-11-30.xlsx` (single source of truth across all reports and charts).
