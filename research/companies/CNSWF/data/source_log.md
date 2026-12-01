# Constellation Software Inc. (`CNSWF` / `CSU.TO`) — Primary Data Source Log

**Report Date:** `2026-11-30` | **Market Close As-Of Date:** `2026-11-27`
**Issuer Classification:** Non-SEC Canadian Public Issuer (`TSX: CSU.TO` primary listing; `OTCMKTS: CNSWF` 1:1 USD common share; IFRS reporting currency in USD)

---

## 1. Primary Corporate & Regulatory Filings (Constellation Software IR / SEDAR+)

| Document | Period Covered | Filing / Release Date | Local Path | Source URL |
|---|---|---|---|---|
| Q3 2026 Interim Financial Report (MD&A + Unaudited IFRS Statements) | 3M & 9M Ended Sep 30, 2026 | `2026-11-06` | `data/Q3-2026-Shareholder-Report.pdf` | https://www.csisoftware.com/wp-content/uploads/2026/11/Q3-2026-Shareholder-Report.pdf |
| Q2 2026 Interim Financial Report | 3M & 6M Ended Jun 30, 2026 | `2026-08-11` | `data/Q2-2026-Shareholder-Report.pdf` | https://www.csisoftware.com/wp-content/uploads/2026/08/Q2-2026-Shareholder-Report.pdf |
| Q1 2026 Interim Financial Report | 3M Ended Mar 31, 2026 | `2026-05-12` | `data/Q1-2026-Shareholder-Report.pdf` | https://www.csisoftware.com/wp-content/uploads/2026/05/Q1-2026-Shareholder-Report.pdf |
| FY2025 Annual Financial Report (Audited IFRS Statements + MD&A) | FY2025 & FY2024 | `2026-03-09` (Board approved) | `data/Q4-2025-Shareholder-Report.pdf` | https://www.csisoftware.com/wp-content/uploads/2026/04/Q4-2025-Shareholder-Report.pdf |
| FY2023 Annual Financial Report (Audited IFRS Statements + MD&A) | FY2023 & FY2022 | `2024-03-04` | `data/Q4-2023-Shareholder-Report.pdf` | https://www.csisoftware.com/wp-content/uploads/2026/04/Q4-2023-Shareholder-Report.pdf |
| FY2022 Annual Financial Report (Audited IFRS Statements + MD&A) | FY2022 & FY2021 | `2023-03-03` | `data/Q4-2022-Shareholder-Report.pdf` | https://www.csisoftware.com/wp-content/uploads/2026/04/Q4-2022-Shareholder-Report.pdf |
| 2026 Management Information Circular (AGM May 15, 2026) | Governance, Board, Executive Comp | `2026-03-28` (filed `2026-04-02`) | `data/MIC-EN-2026.pdf` | https://www.csisoftware.com/wp-content/uploads/2026/04/MIC-EN-2026.pdf |
| Press Release: Mark Leonard Resignation & Mark Miller Appointment | Executive Succession | `2025-09-25` | Verified via `google:browse` | https://www.csisoftware.com/constellation-software-inc-announces-the-resignation-of-mark-leonard-and-appointment-of-mark-miller-as-president-of-constellation-software/ |
| Press Release: Mark Leonard Board Transition & PEMS Advisor Role | Governance / Strategy | `2026-03-27` | Verified via `google:browse` | https://www.csisoftware.com/constellation-software-inc-announces-mark-leonards-decision-to-not-stand-for-re-election-to-board-of-directors/ |
| Joint Press Release: Topicus.com Acquires 14.84% Treasury Shares of Asseco Poland | PEMS Strategy / Equity Associate | `2025-10-01` | Verified via `google_search` | https://www.csisoftware.com/joint-press-release-of-constellation-software-inc-and-topicus-com-inc-topicus-com-inc-completes-agreement-to-acquire-14-84-of-treasury-shares-in-the-capital-of-asseco-poland-s-a/ |
| Topicus.com Inc. Q3 2026 MD&A (129,841,818 Topicus Coop Ordinary Units) | Q3 2026 Diluted Share Count | `2026-11-05` | Verified via SEDAR+ snippet | https://topicus.com/news |

---

## 2. Live Market, FX, Benchmark & Peer Data (`yfinance`, As of `2026-11-27` Close)

| Data Series | Tickers | Local File | Key Verified Figures (`2026-11-27`) |
|---|---|---|---|
| Subject Equities & Spin-Outs | `CNSWF`, `CSU.TO`, `TOI.V`, `LMN.V` | `data/yfinance_snapshot.json`, `data/hist_*.csv` | `CNSWF`: `$2,167.82` (52W `$1,610.14–$2,519.98`, 5Y high `$3,991.26`); `CSU.TO`: `C$3,070.25` (52W `C$2,192.51–C$3,565.00`, 5Y high `C$5,286.21`); `TOI.V`: `C$93.31`; `LMN.V`: `C$27.23`; Beta `0.724` |
| FX & Risk-Free Rate | `CAD=X`, `EURUSD=X`, `SEK=X`, `^TNX` | `data/yfinance_snapshot.json` | `USD/CAD`: `1.4245`; `EUR/USD`: `1.0972`; `USD/SEK`: `10.2076`; US 10Y Treasury (`^TNX`): `4.936%` |
| Benchmarks (5Y Daily) | `^GSPC`, `^GSPTSE` | `data/hist_GSPC.csv`, `data/hist_GSPTSE.csv` | S&P 500: `7,297.49`; S&P/TSX Composite: `34,839.90` |
| Comparable Peers (9 Companies) | `ROP`, `TYL`, `DSGX`, `SSNC`, `MANH`, `LIFCO-B.ST`, `INTU`, `OTEX`, `ENGH.TO` | `data/yfinance_snapshot.json` | Full LTM Revenue, Growth, Gross Margin, EBITDA, FCF, Market Cap, EV, LTM EV/EBITDA, Forward P/E converted to USD |
