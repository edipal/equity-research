"""Local cache reader and rate-limited SEC EDGAR client (<= 8 req/sec)."""

from __future__ import annotations

import json
import os
import tempfile
import threading
import time
from pathlib import Path
from typing import Any

import requests

SEC_COMPANY_TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"
SEC_COMPANYFACTS_URL = "https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
SEC_SUBMISSIONS_URL = "https://data.sec.gov/submissions/CIK{cik}.json"


class _RateLimiter:
    """Thread-safe minimum-interval rate limiter for SEC EDGAR (<= 8 req/sec)."""

    def __init__(self, max_per_second: float = 8.0) -> None:
        self._min_interval = 1.0 / max_per_second
        self._lock = threading.Lock()
        self._next_allowed = 0.0

    def wait(self) -> None:
        with self._lock:
            now = time.monotonic()
            if now < self._next_allowed:
                sleep_for = self._next_allowed - now
                time.sleep(sleep_for)
                now = time.monotonic()
            self._next_allowed = now + self._min_interval


_SEC_RATE_LIMITER = _RateLimiter(max_per_second=8.0)


def _atomic_write_json(path: Path, payload: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".sec_", suffix=".json", dir=path.parent)
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        tmp_path.write_text(json.dumps(payload), encoding="utf-8")
        os.replace(tmp_path, path)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise


def merge_companyfacts(
    primary: dict[str, Any],
    predecessors: list[dict[str, Any]],
) -> dict[str, Any]:
    """Merge predecessor SEC companyfacts JSONs into a successor primary payload without overriding newer filings.

    Preserves primary's cik and entityName. On overlapping (taxonomy, tag, unit, end, form) entries,
    predecessor facts are only appended when their filed date is strictly older than primary's newest
    filed date for that period/form (or when primary lacks that period/form entirely), ensuring the
    successor holding company's filings always win while pre-reorg historical FYs remain verifiable.
    """
    merged_facts: dict[str, dict[str, Any]] = {}
    primary_facts = primary.get("facts")
    if isinstance(primary_facts, dict):
        for tax, tags_map in primary_facts.items():
            if not isinstance(tags_map, dict):
                continue
            merged_facts[tax] = {}
            for tag, tag_obj in tags_map.items():
                if not isinstance(tag_obj, dict):
                    continue
                units_copy: dict[str, list[dict[str, Any]]] = {}
                raw_units = tag_obj.get("units")
                if isinstance(raw_units, dict):
                    for ukey, entries in raw_units.items():
                        if isinstance(entries, list):
                            units_copy[ukey] = list(entries)
                copied_tag = dict(tag_obj)
                copied_tag["units"] = units_copy
                merged_facts[tax][tag] = copied_tag

    for pred in predecessors:
        pred_facts = pred.get("facts") if isinstance(pred, dict) else None
        if not isinstance(pred_facts, dict):
            continue
        for tax, tags_map in pred_facts.items():
            if not isinstance(tags_map, dict):
                continue
            target_tax = merged_facts.setdefault(tax, {})
            for tag, tag_obj in tags_map.items():
                if not isinstance(tag_obj, dict):
                    continue
                pred_units = tag_obj.get("units")
                if not isinstance(pred_units, dict):
                    continue
                if tag not in target_tax:
                    copied_tag = dict(tag_obj)
                    copied_tag["units"] = {
                        ukey: list(entries) for ukey, entries in pred_units.items() if isinstance(entries, list)
                    }
                    target_tax[tag] = copied_tag
                    continue
                target_units = target_tax[tag].setdefault("units", {})
                for ukey, pred_entries in pred_units.items():
                    if not isinstance(pred_entries, list):
                        continue
                    existing = target_units.setdefault(ukey, [])
                    # Index primary newest filed date by (end, form, bool(start)) and exact keys to avoid duplicates
                    newest_primary_filed: dict[tuple[str, str, bool], str] = {}
                    seen_exact: set[tuple[Any, Any, Any, Any, Any]] = set()
                    for e in existing:
                        if not isinstance(e, dict):
                            continue
                        k_per = (str(e.get("end", ""))[:10], str(e.get("form", "")).upper(), bool(e.get("start")))
                        f_str = str(e.get("filed", ""))
                        if k_per not in newest_primary_filed or f_str > newest_primary_filed[k_per]:
                            newest_primary_filed[k_per] = f_str
                        seen_exact.add((e.get("start"), e.get("end"), e.get("form"), e.get("filed"), e.get("val")))
                    for pe in pred_entries:
                        if not isinstance(pe, dict):
                            continue
                        exact_k = (pe.get("start"), pe.get("end"), pe.get("form"), pe.get("filed"), pe.get("val"))
                        if exact_k in seen_exact:
                            continue
                        k_per = (str(pe.get("end", ""))[:10], str(pe.get("form", "")).upper(), bool(pe.get("start")))
                        p_filed = str(pe.get("filed", ""))
                        if k_per in newest_primary_filed and p_filed >= newest_primary_filed[k_per]:
                            # Never allow a predecessor/subsidiary filing to override a successor parent fact
                            continue
                        existing.append(pe)
                        seen_exact.add(exact_k)

    out = dict(primary)
    out["facts"] = merged_facts
    return out


class SecClient:
    """Reads local SEC companyfacts/submissions JSON caches with optional rate-limited EDGAR fallback."""

    def __init__(
        self,
        cache_dir: Path,
        *,
        offline: bool = False,
        use_disk_cache: bool = False,
        refresh_cache: bool = False,
        timeout: int = 20,
    ) -> None:
        self.cache_dir = cache_dir / "sec"
        self.offline = offline
        self.use_disk_cache = use_disk_cache
        self.refresh_cache = refresh_cache
        self.timeout = timeout
        self.cache_used = False
        self._ticker_cik_cache: dict[str, str] | None = None
        self._lock = threading.Lock()

    def _can_read_disk_cache(self) -> bool:
        return (not self.offline) or self.use_disk_cache

    def _user_agent(self) -> str | None:
        ua = os.environ.get("SEC_EDGAR_USER_AGENT", "").strip()
        return ua or None

    def _fetch_json(self, url: str) -> tuple[dict[str, Any] | None, str | None]:
        if self.offline:
            return None, "Offline mode enabled; skipping live SEC EDGAR fetch."
        ua = self._user_agent()
        if not ua:
            return (
                None,
                "SEC_EDGAR_USER_AGENT environment variable is required for live SEC EDGAR fetches.",
            )
        headers = {"User-Agent": ua, "Accept-Encoding": "gzip, deflate"}
        backoff = 0.5
        for attempt in range(4):
            _SEC_RATE_LIMITER.wait()
            try:
                resp = requests.get(url, headers=headers, timeout=self.timeout)
            except requests.RequestException as exc:
                if attempt == 3:
                    return None, f"SEC EDGAR request failed ({url}): {exc}"
                time.sleep(backoff)
                backoff *= 2
                continue
            if resp.status_code == 200:
                try:
                    return resp.json(), None
                except ValueError as exc:
                    return None, f"Invalid JSON from SEC EDGAR ({url}): {exc}"
            if resp.status_code in (429, 500, 502, 503, 504):
                if attempt == 3:
                    return None, f"SEC EDGAR returned HTTP {resp.status_code} ({url})"
                time.sleep(backoff)
                backoff *= 2
                continue
            return None, f"SEC EDGAR returned HTTP {resp.status_code} ({url})"
        return None, f"SEC EDGAR fetch exhausted retries ({url})"

    def _load_ticker_cik_map(self) -> tuple[dict[str, str], str | None]:
        with self._lock:
            if self._ticker_cik_cache is not None and not self.refresh_cache:
                return self._ticker_cik_cache, None

            cache_file = self.cache_dir / "company_tickers.json"
            raw: dict[str, Any] | None = None
            err: str | None = None
            if self._can_read_disk_cache() and cache_file.is_file() and not self.refresh_cache:
                try:
                    raw = json.loads(cache_file.read_text(encoding="utf-8"))
                    self.cache_used = True
                except (OSError, json.JSONDecodeError):
                    raw = None
            if raw is None:
                raw, err = self._fetch_json(SEC_COMPANY_TICKERS_URL)
                if raw is not None:
                    try:
                        _atomic_write_json(cache_file, raw)
                    except OSError:
                        pass

            mapping: dict[str, str] = {}
            if isinstance(raw, dict):
                for entry in raw.values():
                    if isinstance(entry, dict) and entry.get("ticker") and entry.get("cik_str") is not None:
                        t = str(entry["ticker"]).upper()
                        cik = str(entry["cik_str"]).zfill(10)
                        mapping[t] = cik
            self._ticker_cik_cache = mapping
            return mapping, err

    def resolve_cik(
        self,
        ticker: str,
        *,
        local_companyfacts: Path | None = None,
        local_submissions: Path | None = None,
        manifest: dict[str, Any] | None = None,
        preferred_cik: str | None = None,
    ) -> tuple[str | None, str | None]:
        # Security boundary: NEVER trust manifest["cik"] to select or override an issuer's CIK.
        _ = manifest
        if preferred_cik:
            return str(preferred_cik).strip().zfill(10), None
        for p in (local_submissions, local_companyfacts):
            if p and p.is_file():
                try:
                    data = json.loads(p.read_text(encoding="utf-8"))
                    cik = data.get("cik")
                    if cik is not None:
                        return str(cik).zfill(10), None
                except (OSError, json.JSONDecodeError):
                    continue
        mapping, err = self._load_ticker_cik_map()
        t_up = ticker.upper()
        if t_up in mapping:
            return mapping[t_up], None
        alt = t_up.replace(".", "-")
        if alt in mapping:
            return mapping[alt], None
        return None, err or f"Unable to resolve SEC CIK for ticker {ticker}."

    @staticmethod
    def _select_primary_path(
        local_path: Path | None,
        local_paths: list[Path] | None,
        cik: str | None,
    ) -> tuple[Path | None, list[Path]]:
        """Pick primary local SEC file matching *cik* (or local_path) and return (primary, others)."""
        candidates: list[Path] = []
        seen: set[Path] = set()
        for p in ([local_path] if local_path else []) + list(local_paths or []):
            if p and p.is_file():
                rp = p.resolve()
                if rp not in seen:
                    seen.add(rp)
                    candidates.append(p)
        if not candidates:
            return None, []
        primary: Path | None = None
        if cik:
            norm_cik = str(cik).strip().zfill(10)
            unpadded = norm_cik.lstrip("0") or "0"
            for p in candidates:
                if norm_cik in p.name or (len(unpadded) >= 5 and unpadded in p.name):
                    primary = p
                    break
            if primary is None:
                for p in candidates:
                    try:
                        d = json.loads(p.read_text(encoding="utf-8"))
                        raw_cik = d.get("cik") if isinstance(d, dict) else None
                        if raw_cik is not None and str(raw_cik).strip().zfill(10) == norm_cik:
                            primary = p
                            break
                    except (OSError, json.JSONDecodeError):
                        continue
        if primary is None:
            primary = candidates[0]
        others = [p for p in candidates if p.resolve() != primary.resolve()]
        return primary, others

    def load_companyfacts(
        self,
        ticker: str,
        *,
        local_path: Path | None = None,
        local_paths: list[Path] | None = None,
        cik: str | None = None,
    ) -> tuple[dict[str, Any] | None, str, str | None]:
        """Return (companyfacts_dict, source_label, error_message)."""
        primary_path, other_paths = self._select_primary_path(local_path, local_paths, cik)
        if primary_path and primary_path.is_file() and not self.refresh_cache:
            try:
                data = json.loads(primary_path.read_text(encoding="utf-8"))
                if isinstance(data, dict) and "facts" in data:
                    predecessors: list[dict[str, Any]] = []
                    merged_names: list[str] = []
                    for op in other_paths:
                        try:
                            odata = json.loads(op.read_text(encoding="utf-8"))
                            if isinstance(odata, dict) and "facts" in odata:
                                predecessors.append(odata)
                                merged_names.append(op.name)
                        except (OSError, json.JSONDecodeError):
                            continue
                    if predecessors:
                        data = merge_companyfacts(data, predecessors)
                        return data, f"{primary_path} (+merged: {', '.join(merged_names)})", None
                    return data, str(primary_path), None
            except (OSError, json.JSONDecodeError) as exc:
                return None, str(primary_path), f"Failed to parse local companyfacts '{primary_path}': {exc}"

        resolved_cik = cik
        if not resolved_cik:
            resolved_cik, err = self.resolve_cik(ticker, local_companyfacts=primary_path)
            if not resolved_cik:
                return None, "sec_edgar", err

        cache_file = self.cache_dir / f"CIK{resolved_cik}_companyfacts.json"
        if self._can_read_disk_cache() and cache_file.is_file() and not self.refresh_cache:
            try:
                data = json.loads(cache_file.read_text(encoding="utf-8"))
                if isinstance(data, dict) and "facts" in data:
                    with self._lock:
                        self.cache_used = True
                    return data, str(cache_file), None
            except (OSError, json.JSONDecodeError):
                pass

        url = SEC_COMPANYFACTS_URL.format(cik=resolved_cik)
        data, err = self._fetch_json(url)
        if data is not None:
            try:
                _atomic_write_json(cache_file, data)
            except OSError:
                pass
            return data, url, None
        return None, url, err

    def load_submissions(
        self,
        ticker: str,
        *,
        local_path: Path | None = None,
        local_paths: list[Path] | None = None,
        cik: str | None = None,
    ) -> tuple[dict[str, Any] | None, str, str | None]:
        """Return (submissions_dict, source_label, error_message)."""
        primary_path, _ = self._select_primary_path(local_path, local_paths, cik)
        if primary_path and primary_path.is_file() and not self.refresh_cache:
            try:
                data = json.loads(primary_path.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    return data, str(primary_path), None
            except (OSError, json.JSONDecodeError) as exc:
                return None, str(primary_path), f"Failed to parse local submissions '{primary_path}': {exc}"

        resolved_cik = cik
        if not resolved_cik:
            resolved_cik, err = self.resolve_cik(ticker, local_submissions=primary_path)
            if not resolved_cik:
                return None, "sec_edgar", err

        cache_file = self.cache_dir / f"CIK{resolved_cik}_submissions.json"
        if self._can_read_disk_cache() and cache_file.is_file() and not self.refresh_cache:
            try:
                data = json.loads(cache_file.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    with self._lock:
                        self.cache_used = True
                    return data, str(cache_file), None
            except (OSError, json.JSONDecodeError):
                pass

        url = SEC_SUBMISSIONS_URL.format(cik=resolved_cik)
        data, err = self._fetch_json(url)
        if data is not None:
            try:
                _atomic_write_json(cache_file, data)
            except OSError:
                pass
            return data, url, None
        return None, url, err
