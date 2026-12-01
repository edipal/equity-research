# AMGN Primary Data & Source Audit Log

**Ticker:** NASDAQ: AMGN | **Company:** Amgen Inc. | **SEC CIK:** 0000318154
**Report Date:** 2026-11-30 | **Market Close As-Of Date:** 2026-11-27

## 1. SEC EDGAR Primary Filings (Retrieved 2026-11-30)

| Local File | Filing Type | Period / Event Date | Filing Date | Accession Number | Direct SEC URL |
|---|---|---|---|---|---|
| `data/sec_companyfacts.json` | XBRL CompanyFacts | FY2010–Q3 2026 | Live API | CIK0000318154 | https://data.sec.gov/api/xbrl/companyfacts/CIK0000318154.json |
| `data/sec_submissions.json` | Submissions Index | Current | Live API | CIK0000318154 | https://data.sec.gov/submissions/CIK0000318154.json |
| `data/fy2025_10k.txt` | Form 10-K | FY Ended 2025-12-31 | 2026-02-13 | 0000318154-26-000010 | https://www.sec.gov/Archives/edgar/data/318154/000031815426000010/amgn-20251231.htm |
| `data/q1_2026_10q.txt` | Form 10-Q | Q1 Ended 2026-03-31 | 2026-05-01 | 0000318154-26-000057 | https://www.sec.gov/Archives/edgar/data/318154/000031815426000057/amgn-20260331.htm |
| `data/q2_2026_10q.txt` | Form 10-Q | Q2 Ended 2026-06-30 | 2026-08-05 | 0000318154-26-000126 | https://www.sec.gov/Archives/edgar/data/318154/000031815426000126/amgn-20260630.htm |
| `data/q3_2026_10q.txt` | Form 10-Q | Q3 Ended 2026-09-30 | 2026-11-04 | 0000318154-26-000155 | https://www.sec.gov/Archives/edgar/data/318154/000031815426000155/amgn-20260930.htm |
| `data/q3_2026_earnings_release.txt` | Form 8-K Ex. 99.1 | Q3 2026 Results | 2026-11-03 | 0000318154-26-000153 | https://www.sec.gov/Archives/edgar/data/318154/000031815426000153/amgn-20260930earningsrelea.htm |
| `data/def14a_2026.txt` | DEF 14A Proxy | 2026 Annual Meeting | 2026-04-07 | 0001193125-26-145588 | https://www.sec.gov/Archives/edgar/data/318154/000119312526145588/d13946ddef14a.htm |

## 2. Market Data & Peer Comps (`data/market_data.json`)

- **Provider:** Yahoo Finance (`yfinance`, retrieved 2026-11-30)
- **Subject Close (`AMGN`):** `$474.08` on `2026-11-27` (52-Week Intraday Range: `$312.39 – $483.99`; Raw 5Y Monthly Beta: `0.417`; Street Consensus Mean Target: `$440.78`, `n=30`)
- **Risk-Free Rate (`^TNX`):** `4.936%` (`4.94%`) on `2026-11-27`
- **Benchmarks:** `^GSPC` (S&P 500), `IBB` (iShares Biotechnology ETF), `XLV` (Health Care Select Sector SPDR)
- **Peer Group (9 Large-Cap Biotech & Biopharma):** `ABBV`, `GILD`, `REGN`, `VRTX`, `BIIB`, `LLY`, `MRK`, `BMY`, `PFE`

## 3. Model Snapshot & Verification Artifacts

- `data/model_snapshot.json` — Deterministic cached-value export from LibreOffice-recalculated `models/AMGN_Financial_Model_2026-11-30.xlsx` (`1,396` formulas, `0` errors, `0` uncached).
