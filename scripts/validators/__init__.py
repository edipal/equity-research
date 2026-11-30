"""Deterministic equity research coverage validation engine."""

from .models import CheckResult, CompanyReport, RunReport, Severity

__all__ = [
    "CheckResult",
    "CompanyReport",
    "RunReport",
    "Severity",
]
