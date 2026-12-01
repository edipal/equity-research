# Tencent Holdings Limited (OTCMKTS: TCEHY | HKEX: 0700.HK) — Primary Data & Source Log

**Status:** `DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)`  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Report Date:** `2026-11-30` | **Market Close Anchor:** `2026-11-27`

## 1. Primary HKEX & Tencent IR Filings (Downloaded to `data/`)

| File | Document | Reporting Period | Filing / Release Date | Source URL |
|---|---|---|---|---|
| `q3_2026_pr.pdf` | Tencent Announces 2026 Third Quarter Results (Press Release + Financial Tables) | 3Q2026 / 9M2026 (ended 2026-09-30) | 2026-11-18 | https://www.prnewswire.com/apac/news-releases/tencent-announces-2026-third-quarter-results-302943839.html |
| `q2_2026` (browsed PR) | Tencent Announces 2026 Second Quarter & Interim Results | 2Q2026 / 1H2026 (ended 2026-06-30) | 2026-08-12 | https://www.prnewswire.com/apac/news-releases/tencent-announces-2026-second-quarter-results-302849608.html |
| `q1_2026_hkex.pdf` | Tencent Holdings Limited 2026 First Quarter HKEX Results Announcement (46 pp.) | 1Q2026 (ended 2026-03-31) | 2026-05-13 | https://static.www.tencent.com/uploads/2026/05/13/59cf8219adbb046153f69387479350ac.pdf |
| `fy2025_annual_report.pdf` | Tencent Holdings Limited 2025 Annual Report (282 pp., Audited IFRS) | FY2025 (ended 2025-12-31) | 2026-04-09 | https://static.www.tencent.com/uploads/2026/04/09/62d786fcf3d3c8cb7e54791ee95439ac.pdf |
| `fy2025_hkex.pdf` | Tencent Holdings Limited 2025 Annual & 4Q25 HKEX Results Announcement (58 pp.) | FY2025 / 4Q2025 | 2026-03-18 | https://static.www.tencent.com/uploads/2026/03/18/f78591955e05a6db4e31e128bdaefefa.pdf |
| `fy2025_pres.pdf` | Tencent 2025 Annual Results Investor Presentation (32 slides) | FY2025 / 4Q2025 | 2026-03-18 | https://static.www.tencent.com/uploads/2026/03/18/4b66920c5c751ef76c62f8c7a3b48c9e.pdf |
| `fy2024_pr.pdf` | Tencent Announces 2024 Annual & Fourth Quarter Results (11 pp.) | FY2024 | 2025-03-19 | https://static.www.tencent.com/uploads/2025/03/19/ |
| `fy2023_hkex.pdf` | Tencent Holdings Limited 2023 Annual & 4Q23 HKEX Results Announcement (63 pp.) | FY2023 & FY2022 | 2024-03-20 | https://static.www.tencent.com/uploads/2024/03/20/24a000d9b92e5f16ce75c7df13a3aee4.pdf |

## 2. Live Market, FX, Benchmark & Sovereign Yield Feeds (`2026-11-27` Close)

| File | Feed / Benchmark | Verified Value (2026-11-27) | Notes |
|---|---|---|---|
| `yf_market_summary.json` | Yahoo Finance (`TCEHY`) | `$45.29` (52W: `$41.43–$82.47`) | OTCMKTS ADR (1:1 ordinary share parity) |
| `yf_market_summary.json` | Yahoo Finance (`0700.HK`) | `HK$352.00` (52W: `HK$333.00–HK$639.00`) | HKEX primary listing |
| `yf_market_summary.json` | Yahoo Finance FX (`CNY=X`, `HKD=X`, `HKDCNY=X`) | `6.6640` RMB/USD; `7.8365` HKD/USD; `0.850363` RMB/HKD | Spot FX applied live in model |
| `yf_market_summary.json` | Yahoo Finance US 10Y Treasury (`^TNX`) | `4.936%` (`4.94%`) | Primary USD/HKD institutional WACC Rf |
| Web / ChinaBond | China 10Y Government Bond Yield (CGB) | `1.5972%` (`1.60%`) | Contextual onshore benchmark (not used for offshore WACC) |
| `hist_*.csv` | 5Y Daily OHLCV (`TCEHY`, `0700.HK`, `^GSPC`, `^HSI`, `KWEB`) | 2021-11-27 to 2026-11-27 | Used for Chart 1 & 5Y Blume beta (`0700.HK` vs `^HSI` = `1.20`) |

## 3. Peer, Governance & Regulatory Sources

- **Peer Market Prices (`peer_prices_20261127.json`):** Live `yfinance` closing prices as of `2026-11-27` for `BABA` (`$89.68`), `NTES` (`$106.85`), `PDD` (`$88.43`), `JD` (`$27.35`), `BIDU` (`$63.49`), `META` (`$628.96`), `GOOGL` (`$274.96`), `SONY` (`$27.97`), and `NTDOY` (`$14.29`).
- **Peer Fundamentals:** Audited SEC EDGAR Form 20-F (`BABA`, `NTES`, `PDD`, `JD`, `BIDU`, `SONY`), SEC Form 10-K/10-Q (`META`, `GOOGL`), and TSE filings (`NTDOY` / `7974.T`), normalized to USD millions at `6.6640` CNY/USD and `159.281` JPY/USD.
- **Major Shareholder Update:** Prosus N.V. H1 FY2027 Results Release (`2026-11-25`) confirming `22.6%` Tencent ownership (~`$90B` value) and ongoing open-market selldown to fund its `$5B` FY2027 buyback program.
- **Geopolitical / U.S. DoD Section 1260H:** U.S. Department of Defense updated Section 1260H Chinese Military Companies list (`2026-06-08`, 188 entities), confirming Tencent remained listed with statutory DoD Entity Ban (`2026-06-30`) and Product Ban (`2027-06-30`) milestones.
