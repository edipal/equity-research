# Air Products and Chemicals, Inc. (NYSE: APD) — Primary Data Sources Log

- **Ticker / Exchange:** NYSE: APD | **SEC CIK:** 0000002969 | **FYE:** September 30
- **Report Date:** 2026-11-30 | **Market Data Cut-Off:** 2026-11-27 Close

## Primary SEC EDGAR Filings (Saved in `research/companies/APD/data/`)
1. **FY2026 Form 10-K** (filed `2026-11-19`, Acc `0000002969-26-000050`): `fy2026_10k.htm` / `fy2026_10k.txt` — https://www.sec.gov/Archives/edgar/data/2969/000000296926000050/apd-20260930.htm
2. **Q4 FY2026 Earnings Release (Form 8-K EX-99.1)** (filed `2026-11-05`, Acc `0000002969-26-000043`): `q4_fy26_8k_exhibit99130sep26.htm` — https://www.sec.gov/Archives/edgar/data/2969/000000296926000043/exhibit99130sep26.htm
3. **Board Nomination Form 8-K (Carol Williams)** (filed `2026-11-18`, Acc `0001193125-26-467126`): `nov18_8k_d136262dex991.htm` — https://www.sec.gov/Archives/edgar/data/2969/000119312526467126/d136262dex991.htm
4. **LCEC Project Exit & Yara NEOM Agreement Form 8-K** (filed `2026-06-30`, Acc `0001193125-26-289427`): `jun30_8k_d97956dex991.htm` — https://www.sec.gov/Archives/edgar/data/2969/000119312526289427/d97956dex991.htm
5. **2026 Definitive Proxy Statement (DEF 14A)** (filed `2025-12-11`, Acc `0001308179-25-000643`): `fy2026_def14a.htm` / `fy2026_def14a.txt` — https://www.sec.gov/Archives/edgar/data/2969/000130817925000643/apd-20251210.htm
6. **FY2024 Form 10-K** (filed `2024-11-21`, Acc `0000002969-24-000056`): `fy2024_10k.txt` — https://www.sec.gov/Archives/edgar/data/2969/000000296924000056/apd-20240930.htm
7. **SEC XBRL Structured Feeds:** `sec_companyfacts.json` & `sec_submissions.json` (pulled `2026-11-30` with `SEC_EDGAR_USER_AGENT`)

## Market & Peer Data (Saved in `research/companies/APD/data/`)
- `apd_price_history.csv`, `spx_price_history.csv`, `xlb_price_history.csv`, `tnx_history.csv` (Yahoo Finance 5-year daily closes through `2026-11-27`)
- `yfinance_market_peers.json` & `yfinance_peers_detailed.json` (`APD`, `LIN`, `AI.PA`, `4091.T`, `ECL`, `SHW`, `PPG`, `DD`, `EMN`, `^GSPC`, `XLB`, `^TNX`, `EURUSD=X`, `JPY=X` as of `2026-11-27`)
- `model_summary.json` (programmatically extracted from LibreOffice-recalculated `APD_Financial_Model_2026-11-30.xlsx`)
