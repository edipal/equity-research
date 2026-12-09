#!/usr/bin/env python3
"""Deterministic financial accuracy validation engine for equity research coverage.

Audits any single covered company or the entire coverage universe under
`research/companies/` across three independent pillars:
  1. historical  - Excel model historicals vs. SEC EDGAR XBRL (US-GAAP/IFRS) or non-SEC fallback
  2. market      - Share price, 52W range, spot FX, ADR parity, splits, and Rf vs. yfinance
  3. consistency - Cross-artifact reconciliation (.xlsx, Valuation_Analysis.md, thesis.md,
                   Research_Document.md, Initiation_Report.docx) + 9 arithmetic invariants

Exit codes (aligned with scripts/recalc_xlsx.py and validate_dcf.py):
  0 - PASS (or PASS_WITH_WARNINGS unless --fail-on-warn)
  1 - FAIL or ERROR
  2 - CLI usage error, uncached Excel formulas (without --allow-unrecalculated), or UNVERIFIED (missing required ground truth)
"""

from __future__ import annotations

import argparse
import concurrent.futures
import json
import os
import sys
from pathlib import Path
from typing import Any

# Ensure scripts/ is on sys.path whether invoked directly or imported
_SCRIPTS_DIR = str(Path(__file__).resolve().parent)
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

from validators.artifact_extract import (  # noqa: E402
    ArtifactMetrics,
    extract_docx_artifact,
    extract_markdown_artifact,
)
from validators.discovery import (  # noqa: E402
    discover_all_tickers,
    discover_company_artifacts,
    select_preferred_sec_file,
)
from validators.excel_extract import WorkbookLoadError, extract_model  # noqa: E402
from validators.market_client import MarketClient  # noqa: E402
from validators.models import CheckResult, CompanyReport, RunReport, Severity  # noqa: E402
from validators.pillar_consistency import run_consistency_pillar  # noqa: E402
from validators.pillar_historical import run_historical_pillar  # noqa: E402
from validators.pillar_market import run_market_pillar  # noqa: E402
from validators.registry import get_issuer_info  # noqa: E402
from validators.reporting import (  # noqa: E402
    format_terminal_summary,
    write_json_report,
    write_markdown_report,
)
from validators.sec_client import SecClient  # noqa: E402

REPO_ROOT = Path(__file__).resolve().parent.parent
VALID_PILLARS = ("historical", "market", "consistency")


class JsonArgumentParser(argparse.ArgumentParser):
    """ArgumentParser emitting structured JSON errors and exiting with code 2."""

    def error(self, message: str) -> None:  # pragma: no cover - exercised via CLI tests
        print(json.dumps({"schema_version": "1.0", "status": "ERROR", "message": message}, indent=2))
        raise SystemExit(2)


def _parse_pillars(raw: str) -> list[str]:
    parts = [p.strip().lower() for p in raw.split(",") if p.strip()]
    if not parts:
        raise argparse.ArgumentTypeError("--pillars must specify at least one pillar.")
    invalid = [p for p in parts if p not in VALID_PILLARS]
    if invalid:
        raise argparse.ArgumentTypeError(
            f"Invalid pillar(s): {', '.join(invalid)}. Choose from: {', '.join(VALID_PILLARS)}."
        )
    # Preserve canonical order without duplicates
    return [p for p in VALID_PILLARS if p in parts]


def _positive_float(val: str) -> float:
    try:
        parsed = float(val)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(f"Expected float, got '{val}'") from exc
    if parsed <= 0 or parsed > 1.0:
        raise argparse.ArgumentTypeError(f"Tolerance must be in (0, 1], got {parsed}")
    return parsed


def _positive_int(val: str) -> int:
    try:
        parsed = int(val)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(f"Expected integer, got '{val}'") from exc
    if parsed <= 0:
        raise argparse.ArgumentTypeError(f"Expected integer > 0, got {parsed}")
    return parsed


def build_parser() -> argparse.ArgumentParser:
    parser = JsonArgumentParser(
        prog="verify_coverage.py",
        description="Deterministic financial accuracy validation across covered equity research.",
    )
    target_grp = parser.add_mutually_exclusive_group(required=True)
    target_grp.add_argument(
        "--ticker",
        action="append",
        help="Ticker folder to validate under research/companies/ (repeatable).",
    )
    target_grp.add_argument(
        "--all",
        action="store_true",
        help="Validate every company directory under research/companies/.",
    )
    parser.add_argument(
        "--company-dir",
        type=Path,
        default=None,
        help="Override company directory path (valid with a single --ticker).",
    )
    parser.add_argument(
        "--companies-root",
        type=Path,
        default=None,
        help=(
            "Override root directory containing <TICKER>/ coverage folders "
            "(defaults to $EQUITY_RESEARCH_COMPANIES_DIR or research/companies/)."
        ),
    )
    parser.add_argument(
        "--pillars",
        type=_parse_pillars,
        default=list(VALID_PILLARS),
        help="Comma-separated pillars to run: historical,market,consistency (default: all).",
    )
    parser.add_argument(
        "--offline",
        action="store_true",
        help="Never make HTTP requests; read ONLY committed files under research/companies/<TICKER>/data/ (ignores external --cache-dir unless --use-disk-cache is passed).",
    )
    parser.add_argument(
        "--use-disk-cache",
        action="store_true",
        help="Allow reading external --cache-dir even when --offline is enabled.",
    )
    parser.add_argument(
        "--refresh-cache",
        action="store_true",
        help="Bypass cached SEC/yfinance files under --cache-dir.",
    )
    parser.add_argument(
        "--cache-dir",
        type=Path,
        default=REPO_ROOT / ".cache" / "verify_coverage",
        help="Disk cache directory for SEC and yfinance lookups (default: .cache/verify_coverage).",
    )
    parser.add_argument(
        "--tolerance",
        type=_positive_float,
        default=0.01,
        help="Relative tolerance for historical SEC verification (default: 0.01 = 1.0%%).",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        dest="emit_json",
        help="Emit full structured JSON report to stdout.",
    )
    parser.add_argument(
        "--out-json",
        type=Path,
        default=None,
        help="Write full structured JSON report to PATH.",
    )
    parser.add_argument(
        "--out-md",
        type=Path,
        default=None,
        help="Write Markdown accuracy audit summary to PATH.",
    )
    parser.add_argument(
        "--fail-on-warn",
        action="store_true",
        help="Exit with code 1 when any WARN checks are emitted.",
    )
    parser.add_argument(
        "--allow-unrecalculated",
        action="store_true",
        help="Downgrade uncached Excel formulas from UNVERIFIED (exit 2) to WARN.",
    )
    sec_live_grp = parser.add_mutually_exclusive_group()
    sec_live_grp.add_argument(
        "--verify-sec-live",
        dest="verify_sec_live",
        action="store_true",
        default=None,
        help="Verify local committed SEC companyfacts against live SEC EDGAR (enabled by default when online; requires SEC_EDGAR_USER_AGENT).",
    )
    sec_live_grp.add_argument(
        "--no-verify-sec-live",
        dest="verify_sec_live",
        action="store_false",
        help="Skip live SEC EDGAR integrity verification and trust local committed SEC files (for fast local iteration only, never as the final pre-staging gate).",
    )
    parser.add_argument(
        "--workers",
        type=_positive_int,
        default=4,
        help="Worker threads for multi-company runs (default: 4).",
    )
    return parser


def verify_single_company(
    ticker: str,
    company_dir: Path,
    *,
    pillars: list[str],
    sec_client: SecClient,
    market_client: MarketClient,
    tolerance_pct: float = 0.01,
    allow_unrecalculated: bool = False,
    verify_sec_live: bool | None = None,
    repo_root: Path = REPO_ROOT,
) -> CompanyReport:
    """Validate a single company directory across selected pillars."""
    effective_verify_sec_live = (not sec_client.offline) if verify_sec_live is None else bool(verify_sec_live)
    report = CompanyReport(ticker=ticker, requested_pillars=list(pillars))
    if not company_dir.is_dir():
        report.error_message = f"Company directory not found: {company_dir}"
        report.finalize()
        return report

    artifacts = discover_company_artifacts(ticker, company_dir)
    has_local_cf = bool(artifacts.companyfacts and artifacts.companyfacts.is_file())
    issuer = get_issuer_info(
        ticker,
        manifest=artifacts.manifest,
        has_local_companyfacts=has_local_cf,
    )
    if issuer.cik:
        pref_cf = select_preferred_sec_file(artifacts.companyfacts_all, issuer.cik)
        if pref_cf is not None:
            artifacts.companyfacts = pref_cf
        pref_sub = select_preferred_sec_file(artifacts.submissions_all, issuer.cik)
        if pref_sub is not None:
            artifacts.submissions = pref_sub
    report.artifacts = artifacts.to_rel_dict(repo_root)

    if artifacts.model is None or not artifacts.model.is_file():
        report.error_message = f"No Excel financial model found under {company_dir / 'models'}."
        report.finalize()
        return report

    try:
        model = extract_model(
            artifacts.model,
            default_currency=issuer.reporting_currency,
            ticker=ticker,
            trading_currency=issuer.trading_currency,
            secondary_currency=issuer.secondary_currency,
            secondary_symbol=issuer.yf_secondary,
        )
    except WorkbookLoadError as exc:
        report.error_message = f"Failed to load model '{artifacts.model.name}': {exc}"
        report.finalize()
        return report

    report.metadata = {
        "currency": model.currency,
        "trading_currency": issuer.trading_currency,
        "unit_scale": int(model.unit_scale),
        "fiscal_year_end": issuer.default_fye_mmdd,
        "taxonomy": None,
        "valuation_date": model.valuation_date,
        "sec_filer": issuer.sec_filer,
        "total_formulas": model.total_formulas,
        "uncached_formulas": model.uncached_formulas,
    }

    # Uncached formula gate applies across all pillars so callers never trust stale/empty caches
    if model.uncached_formulas > 0:
        if not allow_unrecalculated:
            report.unverified = True
        if "consistency" not in pillars:
            report.add_check(
                CheckResult(
                    id="MODEL.UNCACHED_FORMULAS",
                    pillar="consistency",
                    severity=Severity.WARN if allow_unrecalculated else Severity.FAIL,
                    metric="Excel Cached Formula Values",
                    expected=0,
                    actual=model.uncached_formulas,
                    sources={"model": artifacts.model.name},
                    message=(
                        f"Workbook has {model.uncached_formulas} uncached formula(s); recalculate via "
                        "scripts/recalc_xlsx.py --in-place or pass --allow-unrecalculated."
                    ),
                )
            )

    # Parse narrative artifacts when needed by market or consistency pillars
    artifacts_map: dict[str, ArtifactMetrics] = {}
    if "market" in pillars or "consistency" in pillars:
        if artifacts.valuation_md and artifacts.valuation_md.is_file():
            artifacts_map["valuation_md"] = extract_markdown_artifact(artifacts.valuation_md, "valuation_md")
        if artifacts.thesis_md and artifacts.thesis_md.is_file():
            artifacts_map["thesis_md"] = extract_markdown_artifact(artifacts.thesis_md, "thesis_md")
        if artifacts.research_md and artifacts.research_md.is_file():
            artifacts_map["research_md"] = extract_markdown_artifact(artifacts.research_md, "research_md")
        if artifacts.docx and artifacts.docx.is_file():
            artifacts_map["docx"] = extract_docx_artifact(artifacts.docx)

    # Resolve trusted CIK from pinned registry / committed SEC files / SEC ticker map (never from manifest!)
    trusted_cik: str | None = None
    if issuer.sec_filer or has_local_cf:
        trusted_cik, _ = sec_client.resolve_cik(
            issuer.ticker,
            local_companyfacts=artifacts.companyfacts,
            local_submissions=artifacts.submissions,
            preferred_cik=issuer.cik,
        )

    # Pillar 1: Historical Ground Truth
    if "historical" in pillars:
        hist_checks, hist_meta = run_historical_pillar(
            issuer=issuer,
            artifacts=artifacts,
            model=model,
            sec_client=sec_client,
            market_client=market_client,
            tolerance_pct=tolerance_pct,
            verify_sec_live=effective_verify_sec_live,
        )
        for chk in hist_checks:
            report.add_check(chk)
        for reason in hist_meta.get("unverified_reasons") or []:
            report.add_unverified_reason(str(reason))
        report.metadata.update(
            {k: v for k, v in hist_meta.items() if k != "unverified_reasons" and v is not None}
        )
        if hist_meta.get("cik"):
            trusted_cik = hist_meta["cik"]

    # Pillar 2: Market Data Ground Truth
    mkt_fx_rates: dict[str, float] = {}
    if "market" in pillars:
        mkt_checks, mkt_meta = run_market_pillar(
            issuer=issuer,
            model=model,
            artifacts_map=artifacts_map,
            market_client=market_client,
            manifest=artifacts.manifest,
        )
        for chk in mkt_checks:
            report.add_check(chk)
        if mkt_meta.get("valuation_date"):
            report.metadata["valuation_date"] = mkt_meta["valuation_date"]
        if isinstance(mkt_meta.get("fx_gt_rates"), dict):
            mkt_fx_rates = dict(mkt_meta["fx_gt_rates"])

    # Pillar 3: Cross-Artifact Consistency & Accounting/Valuation Invariants
    if "consistency" in pillars:
        cons_checks, cons_unverified = run_consistency_pillar(
            issuer=issuer,
            model=model,
            artifacts_map=artifacts_map,
            allow_unrecalculated=allow_unrecalculated,
            manifest=artifacts.manifest,
            has_local_companyfacts=has_local_cf,
            trusted_cik=trusted_cik,
            expected_fx_rates=mkt_fx_rates or None,
        )
        for chk in cons_checks:
            report.add_check(chk)
        if cons_unverified:
            report.unverified = True

    report.finalize()
    return report


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.company_dir is not None and (args.all or not args.ticker or len(args.ticker) != 1):
        parser.error("--company-dir can only be used with a single --ticker.")
    if args.companies_root is not None and args.company_dir is not None:
        parser.error("--companies-root cannot be combined with --company-dir.")
    if args.verify_sec_live is True and args.offline:
        parser.error("--verify-sec-live cannot be combined with --offline.")
    effective_verify_sec_live = (not args.offline) if args.verify_sec_live is None else bool(args.verify_sec_live)

    env_companies_dir = os.environ.get("EQUITY_RESEARCH_COMPANIES_DIR", "").strip()
    if args.companies_root is not None:
        companies_root = args.companies_root.expanduser().resolve()
        display_root = companies_root.parent
    elif env_companies_dir:
        companies_root = Path(env_companies_dir).expanduser().resolve()
        display_root = companies_root.parent
    else:
        companies_root = REPO_ROOT / "research" / "companies"
        display_root = REPO_ROOT
    targets: list[tuple[str, Path]] = []
    if args.all:
        for t in discover_all_tickers(companies_root):
            targets.append((t, companies_root / t))
    else:
        for t in args.ticker:
            cdir = args.company_dir.resolve() if args.company_dir else (companies_root / t)
            targets.append((t, cdir))

    sec_client = SecClient(
        cache_dir=args.cache_dir,
        offline=args.offline,
        use_disk_cache=args.use_disk_cache,
        refresh_cache=args.refresh_cache,
    )
    market_client = MarketClient(
        cache_dir=args.cache_dir,
        offline=args.offline,
        use_disk_cache=args.use_disk_cache,
        refresh_cache=args.refresh_cache,
    )

    run_report = RunReport(
        mode={
            "offline": bool(args.offline),
            "use_disk_cache": bool(args.use_disk_cache),
            "verify_sec_live": effective_verify_sec_live,
            "cache_used": False,
            "pillars": list(args.pillars),
            "tolerance_pct": float(args.tolerance),
            "fail_on_warn": bool(args.fail_on_warn),
            "allow_unrecalculated": bool(args.allow_unrecalculated),
        }
    )

    def _run_one(item: tuple[str, Path]) -> CompanyReport:
        t, cdir = item
        try:
            return verify_single_company(
                ticker=t,
                company_dir=cdir,
                pillars=args.pillars,
                sec_client=sec_client,
                market_client=market_client,
                tolerance_pct=args.tolerance,
                allow_unrecalculated=args.allow_unrecalculated,
                verify_sec_live=effective_verify_sec_live,
                repo_root=display_root,
            )
        except Exception as exc:  # Defensive: never crash a batch audit
            rep = CompanyReport(ticker=t, error_message=f"Unhandled error: {type(exc).__name__}: {exc}")
            rep.finalize()
            return rep

    if len(targets) == 1 or args.workers <= 1:
        results = [_run_one(item) for item in targets]
    else:
        with concurrent.futures.ThreadPoolExecutor(max_workers=min(args.workers, len(targets))) as pool:
            results = list(pool.map(_run_one, targets))

    run_report.mode["cache_used"] = bool(sec_client.cache_used or market_client.cache_used)
    run_report.companies = results
    run_report.finalize()

    if args.out_json:
        write_json_report(run_report, args.out_json)
    if args.out_md:
        write_markdown_report(run_report, args.out_md)

    if args.emit_json:
        print(json.dumps(run_report.to_dict(), indent=2))
    else:
        print(format_terminal_summary(run_report))

    return run_report.exit_code(fail_on_warn=args.fail_on_warn)


if __name__ == "__main__":
    raise SystemExit(main())
