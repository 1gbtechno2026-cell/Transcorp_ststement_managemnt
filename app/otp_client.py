"""Fetch the login OTP from the OTP service (the SMS-forwarder system stored in MongoDB).

Flow per login: snapshot() the OTPs already stored for the mobile number, press the portal's LOGIN
button (which makes the portal send an OTP SMS), then wait_for_new() until an OTP that was not in the
snapshot shows up. Comparing against the snapshot (not a clock) means PC/server clock differences can
never make us pick up an old OTP.

Uses only the standard library. The OTP value is never logged.
"""
from __future__ import annotations

import json
import os
import re
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from typing import Callable

# Cloudflare in front of the service may reject Python's default User-Agent.
USER_AGENT = "TranscorpStatement/1.0"


# All login windows share ONE request pace, so N windows never hit the service N times at once.
MIN_GAP_SEC = 3.0          # ~20 requests/min in total, whatever the number of windows
BUSY_COOLDOWN_SEC = 45.0   # on a 429 ALL windows stop asking for this long
_gate_lock = threading.Lock()
_next_slot = [0.0]


def _cooldown(sec: float) -> None:
    """Push the shared slot forward so every window pauses (not just the one that got the 429)."""
    with _gate_lock:
        _next_slot[0] = max(_next_slot[0], time.time() + sec)


def _wait_slot(gap: float = 0.0) -> None:
    with _gate_lock:
        now = time.time()
        start = max(now, _next_slot[0])
        _next_slot[0] = start + (gap or MIN_GAP_SEC)
    if start > now:
        time.sleep(start - now)


class OtpServiceError(RuntimeError):
    pass


class _NoBulk(Exception):
    """The service has no /api/otps/recent endpoint (older deployment)."""


class _Busy(Exception):
    """Service asked us to slow down (429) or is briefly unavailable."""

    def __init__(self, code: int, retry_after: float = 0.0):
        super().__init__(code)
        self.code, self.retry_after = code, retry_after


class OtpClient:
    def __init__(self, base_url: str, api_key: str, sender_regex: str = "", timeout_sec: int = 90,
                 poll_sec: float = 2.5, lookback_min: int = 15):
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key
        self.sender = re.compile(sender_regex, re.I) if sender_regex else None
        self.timeout_sec = timeout_sec
        self.poll_sec = poll_sec
        self.lookback = timedelta(minutes=lookback_min)

    @classmethod
    def from_config(cls, cfg: dict) -> "OtpClient | None":
        """None when the OTP service is not configured (the app then falls back to manual OTP entry)."""
        url = (cfg.get("otp_service_url") or "").strip()
        key = (os.environ.get("TRANSCORP_OTP_API_KEY") or cfg.get("otp_api_key") or "").strip()
        if not url or not key:
            return None
        return cls(url, key, cfg.get("otp_sender_regex", ""), int(cfg.get("otp_wait_sec", 90)))

    # ---- HTTP ----
    def _fetch(self, mobile: str) -> list[dict]:
        """One lookup. A busy service (429 / 502 / 503 / 504) is retried with growing waits, not treated as failure."""
        for attempt in range(8):
            try:
                return self._fetch_once(mobile)
            except _Busy as b:
                _cooldown(max(b.retry_after, BUSY_COOLDOWN_SEC if b.code else 5.0))
                if attempt == 7 or (b.code == 0 and attempt == 3):  # network trouble: give up sooner
                    raise OtpServiceError(
                        "OTP service busy (429); try again in a minute" if b.code else
                        "OTP service not reachable (timed out)") from None
        return []

    def _get(self, path: str, params: dict, gap: float = 0.0) -> dict:
        _wait_slot(gap)
        since = (datetime.now(timezone.utc) - self.lookback).strftime("%Y-%m-%dT%H:%M:%SZ")
        qs = urllib.parse.urlencode({**params, "since": since})
        req = urllib.request.Request(f"{self.base_url}{path}?{qs}",
                                     headers={"x-api-key": self.api_key, "User-Agent": USER_AGENT,
                                              "Accept": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=15) as r:
                data = json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            if e.code in (429, 502, 503, 504):
                try:
                    wait = float(e.headers.get("Retry-After", "") or 0)
                except ValueError:
                    wait = 0.0
                raise _Busy(e.code, wait) from None
            if e.code == 404:
                raise _NoBulk() from None
            if e.code in (401, 403):
                raise OtpServiceError("OTP service rejected the API key (check otp_api_key)") from None
            raise OtpServiceError(f"OTP service error {e.code}") from None
        except (urllib.error.URLError, TimeoutError, OSError) as e:
            reason = str(getattr(e, "reason", e))
            if re.search(r"timed out|handshake|reset|temporar", reason, re.I):
                raise _Busy(0) from None  # slow/overloaded service: retried by _fetch
            raise OtpServiceError(f"OTP service not reachable ({reason})") from None
        except ValueError:
            raise OtpServiceError("OTP service returned an unreadable reply") from None
        return data

    def _fetch_once(self, mobile: str) -> list[dict]:
        data = self._get("/api/otps", {"phone": mobile, "limit": 20})
        rows = data.get("otps") or []
        if self.sender:
            rows = [r for r in rows if self.sender.search(r.get("sender") or "")]
        return rows

    # ---- ONE shared poller for all windows (bulk endpoint) ----
    _bulk_ok: "bool | None" = None      # None = not tried yet
    _cache: list = []
    _cache_at = 0.0
    _cache_lock = threading.Lock()

    def _retry(self, fn):
        for attempt in range(8):
            try:
                return fn()
            except _Busy as b:
                _cooldown(max(b.retry_after, BUSY_COOLDOWN_SEC if b.code else 5.0))
                if attempt == 7 or (b.code == 0 and attempt == 3):
                    raise OtpServiceError(
                        "OTP service busy (429); try again in a minute" if b.code else
                        "OTP service not reachable (timed out)") from None

    def _bulk_rows(self, max_age: float) -> "list[dict] | None":
        """All recent OTPs (every number). Windows asking within max_age seconds share one request. None = no bulk endpoint."""
        cls = OtpClient
        if cls._bulk_ok is False:
            return None
        with cls._cache_lock:
            if time.time() - cls._cache_at >= max_age:
                try:
                    data = self._retry(lambda: self._get("/api/otps/recent", {"limit": 500}, gap=1.0))
                except _NoBulk:
                    cls._bulk_ok = False
                    return None
                cls._bulk_ok = True
                cls._cache = data.get("otps") or []
                cls._cache_at = time.time()
            return cls._cache

    def _rows_for(self, mobile: str, max_age: float) -> list[dict]:
        rows = self._bulk_rows(max_age)
        if rows is None:  # older service: per-number lookup
            return self._fetch(mobile)
        tail = re.sub(r"\D", "", mobile)[-10:]
        out = [r for r in rows if re.sub(r"\D", "", r.get("phone") or "")[-10:] == tail]
        if self.sender:
            out = [r for r in out if self.sender.search(r.get("sender") or "")]
        return out

    @staticmethod
    def _key(row: dict) -> tuple:
        return (row.get("otp"), row.get("received_at"))

    # ---- public ----
    def snapshot(self, mobile: str) -> set[tuple]:
        """OTPs already stored for this mobile. Call BEFORE the portal is asked to send a new one."""
        return {self._key(r) for r in self._rows_for(mobile, 1.0)}

    def wait_for_new(self, mobile: str, before: set[tuple], cancelled: Callable[[], bool] = lambda: False) -> str:
        """Block until an OTP that is not in `before` arrives; return it (a string, leading zeros kept)."""
        deadline = time.time() + self.timeout_sec
        time.sleep(2.0)  # the SMS never arrives instantly
        while time.time() < deadline:
            if cancelled():
                raise OtpServiceError("Stopped while waiting for the OTP")
            fresh = [r for r in self._rows_for(mobile, self.poll_sec) if self._key(r) not in before and r.get("otp")]
            if fresh:
                return str(max(fresh, key=lambda r: r.get("received_at") or "")["otp"])
            time.sleep(self.poll_sec)
        raise OtpServiceError(f"OTP SMS did not arrive within {self.timeout_sec}s")
