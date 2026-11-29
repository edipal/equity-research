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
    ) -> tuple[str | None, str | None]:
        # Security boundary: NEVER trust manifest["cik"] to select or override an issuer's CIK.
        _ = manifest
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

    def load_companyfacts(
        self,
        ticker: str,
        *,
        local_path: Path | None = None,
        cik: str | None = None,
    ) -> tuple[dict[str, Any] | None, str, str | None]:
        """Return (companyfacts_dict, source_label, error_message)."""
        if local_path and local_path.is_file() and not self.refresh_cache:
            try:
                data = json.loads(local_path.read_text(encoding="utf-8"))
                if isinstance(data, dict) and "facts" in data:
                    return data, str(local_path), None
            except (OSError, json.JSONDecodeError) as exc:
                return None, str(local_path), f"Failed to parse local companyfacts '{local_path}': {exc}"

        resolved_cik = cik
        if not resolved_cik:
            resolved_cik, err = self.resolve_cik(ticker, local_companyfacts=local_path)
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
        cik: str | None = None,
    ) -> tuple[dict[str, Any] | None, str, str | None]:
        """Return (submissions_dict, source_label, error_message)."""
        if local_path and local_path.is_file() and not self.refresh_cache:
            try:
                data = json.loads(local_path.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    return data, str(local_path), None
            except (OSError, json.JSONDecodeError) as exc:
                return None, str(local_path), f"Failed to parse local submissions '{local_path}': {exc}"

        resolved_cik = cik
        if not resolved_cik:
            resolved_cik, err = self.resolve_cik(ticker, local_submissions=local_path)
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
