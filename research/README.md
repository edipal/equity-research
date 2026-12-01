# Research Workspace

Stage persistent equity research deliverables here (or in a separate private coverage repository mounted alongside this harness) so Antigravity agents can reference prior theses, models, comps, and sector primers across sessions.

To verify a separate coverage repository without copying files into `research/`, pass `--companies-root <path>/companies` or export `EQUITY_RESEARCH_COMPANIES_DIR=<path>/companies` when running `scripts/verify_coverage.py`.

## Layout

```text
research/
├── companies/
│   └── <TICKER>/
│       ├── thesis.md              # Living investment thesis (/thesis-tracker)
│       ├── models/                # 3-statement, DCF, comps (.xlsx + scripts)
│       ├── notes/                 # Earnings previews, post-earnings updates, channel checks
│       ├── reports/               # Initiating coverage reports (.md/.docx/.pdf) & charts
│       └── data/                  # Primary filings, transcripts, vendor/market snapshots
├── _audit/                        # Optional coverage accuracy audit snapshots (.md/.json)
├── sectors/
│   └── <sector-slug>/
│       ├── overview.md            # Industry primer (/sector-overview)
│       ├── competitive-landscape.md  # Competitor matrix & moats (/competitive-analysis)
│       ├── comps/                 # Peer trading multiples (.xlsx)
│       └── decks/                 # Optional slide decks (.pptx)
├── screens/                       # Stock screens & idea shortlists (/idea-generation)
├── morning-notes/                 # Daily morning meeting notes (YYYY-MM-DD.md)
└── catalysts.md                   # Coverage-wide catalyst calendar (created on demand by /catalyst-calendar)
```
