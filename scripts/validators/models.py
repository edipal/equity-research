"""Data models and JSON serialization contracts for verify_coverage."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, timezone
from enum import Enum
from typing import Any


class Severity(str, Enum):
    PASS = "PASS"
    WARN = "WARN"
    FAIL = "FAIL"
    SKIP = "SKIP"


@dataclass
class CheckResult:
    """Single deterministic validation check outcome."""

    id: str
    pillar: str  # "historical" | "market" | "consistency"
    severity: Severity
    metric: str
    expected: Any = None
    actual: Any = None
    delta_abs: float | None = None
    delta_pct: float | None = None
    tolerance: str = ""
    sources: dict[str, Any] = field(default_factory=dict)
    message: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "pillar": self.pillar,
            "severity": self.severity.value if isinstance(self.severity, Severity) else str(self.severity),
            "metric": self.metric,
            "expected": self.expected,
            "actual": self.actual,
            "delta_abs": round(self.delta_abs, 6) if isinstance(self.delta_abs, float) else self.delta_abs,
            "delta_pct": round(self.delta_pct, 6) if isinstance(self.delta_pct, float) else self.delta_pct,
            "tolerance": self.tolerance,
            "sources": self.sources,
            "message": self.message,
        }


@dataclass
class CompanyReport:
    """Validation report for a single covered company."""

    ticker: str
    status: str = "PASS"  # PASS | PASS_WITH_WARNINGS | FAIL | UNVERIFIED | ERROR
    artifacts: dict[str, str | None] = field(default_factory=dict)
    metadata: dict[str, Any] = field(default_factory=dict)
    counts: dict[str, int] = field(default_factory=lambda: {"pass": 0, "warn": 0, "fail": 0, "skip": 0})
    checks: list[CheckResult] = field(default_factory=list)
    requested_pillars: list[str] = field(default_factory=list)
    unverified: bool = False
    unverified_reasons: list[str] = field(default_factory=list)
    extra_unverified_reasons: list[str] = field(default_factory=list)
    error_message: str | None = None

    def add_check(self, check: CheckResult) -> None:
        self.checks.append(check)

    def add_unverified_reason(self, reason: str) -> None:
        if reason and reason not in self.extra_unverified_reasons:
            self.extra_unverified_reasons.append(reason)

    def finalize(self) -> None:
        counts = {"pass": 0, "warn": 0, "fail": 0, "skip": 0}
        decisive_by_pillar: dict[str, int] = {}
        non_uncached_fails = 0
        mkt_price_skipped = False
        hist_gt_missing = False

        for chk in self.checks:
            sev = chk.severity if isinstance(chk.severity, Severity) else Severity(chk.severity)
            if sev == Severity.PASS:
                counts["pass"] += 1
                decisive_by_pillar[chk.pillar] = decisive_by_pillar.get(chk.pillar, 0) + 1
            elif sev == Severity.WARN:
                counts["warn"] += 1
                decisive_by_pillar[chk.pillar] = decisive_by_pillar.get(chk.pillar, 0) + 1
            elif sev == Severity.FAIL:
                counts["fail"] += 1
                decisive_by_pillar[chk.pillar] = decisive_by_pillar.get(chk.pillar, 0) + 1
                if chk.id != "MODEL.UNCACHED_FORMULAS":
                    non_uncached_fails += 1
            elif sev == Severity.SKIP:
                counts["skip"] += 1
                if chk.id == "MKT.PRICE":
                    mkt_price_skipped = True
                if chk.id in ("HIST.SEC.GROUND_TRUTH_MISSING", "HIST.NONSEC.GROUND_TRUTH_MISSING"):
                    hist_gt_missing = True

        self.counts = counts

        reasons: list[str] = []
        if self.unverified:
            reasons.append("workbook contains uncached formulas")
        coverage_unverified = False
        for pillar in self.requested_pillars:
            dec_cnt = decisive_by_pillar.get(pillar, 0)
            if dec_cnt == 0:
                coverage_unverified = True
                reasons.append(f"pillar '{pillar}' produced 0 decisive checks")
            elif pillar == "historical" and dec_cnt < 3:
                coverage_unverified = True
                reasons.append(f"historical pillar produced only {dec_cnt} decisive check(s) (< 3 minimum)")
            elif pillar == "market" and mkt_price_skipped:
                coverage_unverified = True
                reasons.append("market pillar MKT.PRICE was SKIP (market ground truth unavailable)")
        if "historical" in self.requested_pillars and hist_gt_missing and not any("historical" in r for r in reasons):
            coverage_unverified = True
            reasons.append("historical ground truth missing")
        for extra_r in self.extra_unverified_reasons:
            coverage_unverified = True
            if extra_r not in reasons:
                reasons.append(extra_r)

        self.unverified_reasons = reasons
        if reasons:
            self.metadata["unverified_reasons"] = list(reasons)
        else:
            self.metadata.pop("unverified_reasons", None)

        if self.error_message:
            self.status = "ERROR"
        elif non_uncached_fails > 0:
            self.status = "FAIL"
        elif self.unverified or coverage_unverified:
            self.status = "UNVERIFIED"
        elif counts["fail"] > 0:
            self.status = "FAIL"
        elif counts["warn"] > 0:
            self.status = "PASS_WITH_WARNINGS"
        else:
            self.status = "PASS"

    def to_dict(self) -> dict[str, Any]:
        self.finalize()
        out: dict[str, Any] = {
            "ticker": self.ticker,
            "status": self.status,
            "artifacts": self.artifacts,
            "metadata": self.metadata,
            "counts": self.counts,
            "checks": [c.to_dict() for c in self.checks],
        }
        if self.error_message:
            out["error"] = self.error_message
        return out


@dataclass
class RunReport:
    """Top-level JSON contract emitted by scripts/verify_coverage.py."""

    schema_version: str = "1.0"
    status: str = "PASS"
    generated_at: str = field(
        default_factory=lambda: datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    )
    mode: dict[str, Any] = field(default_factory=dict)
    summary: dict[str, Any] = field(default_factory=dict)
    companies: list[CompanyReport] = field(default_factory=list)

    def finalize(self) -> None:
        total_pass = 0
        total_warn = 0
        total_fail = 0
        total_skip = 0
        company_status_counts = {
            "PASS": 0,
            "PASS_WITH_WARNINGS": 0,
            "FAIL": 0,
            "UNVERIFIED": 0,
            "ERROR": 0,
        }
        for comp in self.companies:
            comp.finalize()
            total_pass += comp.counts["pass"]
            total_warn += comp.counts["warn"]
            total_fail += comp.counts["fail"]
            total_skip += comp.counts["skip"]
            company_status_counts[comp.status] = company_status_counts.get(comp.status, 0) + 1

        self.summary = {
            "companies": len(self.companies),
            "pass": total_pass,
            "warn": total_warn,
            "fail": total_fail,
            "skip": total_skip,
            "company_statuses": company_status_counts,
        }

        if company_status_counts["ERROR"] > 0:
            self.status = "ERROR"
        elif company_status_counts["FAIL"] > 0:
            self.status = "FAIL"
        elif company_status_counts["UNVERIFIED"] > 0:
            self.status = "UNVERIFIED"
        elif company_status_counts["PASS_WITH_WARNINGS"] > 0:
            self.status = "PASS_WITH_WARNINGS"
        else:
            self.status = "PASS"

    def exit_code(self, fail_on_warn: bool = False) -> int:
        self.finalize()
        if self.status == "UNVERIFIED":
            return 2
        if self.status in ("FAIL", "ERROR"):
            return 1
        if self.status == "PASS_WITH_WARNINGS" and fail_on_warn:
            return 1
        return 0

    def to_dict(self) -> dict[str, Any]:
        self.finalize()
        return {
            "schema_version": self.schema_version,
            "status": self.status,
            "generated_at": self.generated_at,
            "mode": self.mode,
            "summary": self.summary,
            "companies": [c.to_dict() for c in self.companies],
        }
