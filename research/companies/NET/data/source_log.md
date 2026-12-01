# Data Source Log — Cloudflare, Inc. (NYSE: NET, CIK 0001477333)
**Report Date:** 2026-11-30 | **Market Close Date:** 2026-11-27

## 1. Primary SEC EDGAR Filings (`SEC_EDGAR_USER_AGENT="EquityResearchHarness research@example.com"`)
- `sec_companyfacts.json` — Full XBRL company facts JSON (CIK `0001477333`, pulled 2026-11-30)
- `sec_submissions.json` — Full SEC submissions index (CIK `0001477333`, pulled 2026-11-30)
- `q3_2026_10q.htm` / `.txt` — Form 10-Q for Q3 2026 (period ended 2026-09-30, filed 2026-11-05, acc `0001477333-26-000061`)
- `q3_2026_8k.htm` / `q3_2026_ex99.txt` — Form 8-K & Exhibit 99.1 Q3 2026 Earnings Release (filed 2026-11-05, acc `0001477333-26-000060`)
- `aug2026_8k.htm` / `.txt` — Form 8-K 0% Convertible Senior Notes due 2031 & Capped Calls (filed 2026-08-13, acc `0000950103-26-012340`)
- `q2_2026_8k.htm` / `q2_2026_ex99.txt` — Form 8-K & Exhibit 99.1 Q2 2026 Earnings Release (filed 2026-08-06, acc `0001477333-26-000053`)
- `jun2026_8k.htm` / `.txt` — Form 8-K 2026 Annual Meeting Vote Results (Class C Split & Series FF Preferred Exchange, filed 2026-06-30, acc `0001477333-26-000042`)
- `def14a_2026.htm` / `.txt` — 2026 Definitive Proxy Statement (filed 2026-06-09, acc `0001193125-26-263809`)
- `q1_2026_8k.htm` / `q1_2026_ex99.txt` — Form 8-K & Exhibit 99.1 Q1 2026 Earnings Release & Restructuring Plan (filed 2026-05-07, acc `0001477333-26-000033`)
- `fy2025_10k.htm` / `.txt` — Form 10-K for FY2025 (year ended 2025-12-31, filed 2026-02-26, acc `0001477333-26-000016`)
- `q4_2025_8k.htm` / `q4_2025_ex99.txt` — Form 8-K & Exhibit 99.1 Q4 & FY2025 Earnings Release (filed 2026-02-10, acc `0001477333-26-000008`)
- `fy2024_10k.txt` — Form 10-K for FY2024 (year ended 2024-12-31, filed 2025-02-20, acc `0001477333-25-000043`)

## 2. Market Data & Peer Comps (`yfinance`, as of 2026-11-27 close)
- `yfinance_market_data.json` — Closing prices, 52W ranges, market caps, LTM financials, and betas for `NET`, `CRWD`, `PANW`, `ZS`, `DDOG`, `FTNT`, `AKAM`, `FSLY`, `SNOW`, `NOW`, plus `^TNX` (`4.936%`), `^GSPC`, `^IXIC`, `IGV`.
- `peer_ntm_estimates.json` — Consensus NTM revenue and EPS estimates for `NET` and 9 public peers.
- `net_price_history.csv`, `gspc_price_history.csv`, `ixic_price_history.csv`, `igv_price_history.csv`, `tnx_history.csv` — 2-year daily historical price/yield series through 2026-11-27.

## 3. Model Snapshot (Single Source of Truth)
- `model_snapshot.json` — Programmatically dumped from LibreOffice-recalculated `research/companies/NET/models/NET_Financial_Model_2026-11-30.xlsx` (`data_only=True`).
