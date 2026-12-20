#!/usr/bin/env python3
"""
Letterboxd Watchlist -> Native Streaming Platform Sorter (via TMDB / JustWatch API)

Reads a Letterboxd watchlist CSV export, looks up each film (or TV miniseries/series)
on TMDB, fetches region-specific Watch Providers (powered by JustWatch), filters out
paid third-party add-on channels (e.g., Amazon Channels, Apple TV Channels, Roku
Premium Channels), and compiles a formatted Excel workbook (.xlsx) sorted by native
streaming platform.

Usage:
    pip install requests openpyxl
    # PowerShell:
    $env:TMDB_TOKEN = "your_tmdb_read_access_token"
    python letterboxd_streaming_sorter.py watchlist.csv

    # Bash / WSL:
    export TMDB_TOKEN="your_tmdb_read_access_token"
    python3 letterboxd_streaming_sorter.py watchlist.csv --region US --output streaming_watchlist.xlsx

You can also pass --api-key (TMDB v3 API key) or --token (TMDB v4 Read Access Token).
Get a free token at: https://www.themoviedb.org/settings/api
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import math
import os
import re
import sys
import threading
import time
import unicodedata
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from difflib import SequenceMatcher
from email.utils import parsedate_to_datetime
from functools import lru_cache
from pathlib import Path
from typing import Any

try:
    import requests
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError as exc:
    raise SystemExit(
        f"Missing required dependency: {exc.name}. Install with: pip install requests openpyxl"
    ) from exc

TMDB_BASE_URL = "https://api.themoviedb.org/3"
CACHE_SCHEMA_VERSION = 2

# Pre-compiled regexes for hot normalization paths
_WS_RE = re.compile(r"\s+")
_ADS_SUFFIX_RE = re.compile(r"\s+(?:standard|basic|essential|premium)?\s*with ads$", re.IGNORECASE)
_NON_WORD_RE = re.compile(r"(?:[^\w]|_)+", re.UNICODE)
_SUBTITLE_SPLIT_RE = re.compile(r":|\s+[-–—]\s+")
_INVALID_SHEET_RE = re.compile(r"[\\/*?:\[\]]")

_MEDIA_FIELDS = {
    "movie": ("title", "original_title", "release_date"),
    "tv": ("name", "original_name", "first_air_date"),
}

ORDERED_CATEGORIES: tuple[str, ...] = (
    "Native Subscription",
    "Free / Ad-Supported",
    "Cable / Live TV Only",
    "Rent / Buy Only",
    "Upcoming / Unreleased",
    "Unavailable / Not Listed",
    "Not Found on TMDB",
    "Lookup Error",
)

MASTER_COLUMNS: tuple[str, ...] = (
    "Title",
    "Year",
    "Media Type",
    "Primary Category",
    "Native Subscription Platforms",
    "Free / Ad-Supported",
    "Cable / Live TV",
    "Rent / Buy Available",
    "Excluded Add-On Channels",
    "TMDB Matched Title",
    "TMDB Year",
    "Match Score",
    "Date Added",
    "Letterboxd URI",
    "JustWatch / TMDB Link",
)

# Free / library platforms that also receive dedicated worksheet tabs under --platform-tabs.
# Each entry maps (canonical platform name in free_ads, Excel tab title).
EXTRA_FREE_PLATFORM_TABS: tuple[tuple[str, str], ...] = (
    ("Kanopy (Library)", "Kanopy"),
    ("Tubi", "Tubi"),
    ("Hoopla (Library)", "Hoopla"),
    ("Fandango at Home (Free)", "Fandango at Home"),
    ("Plex", "Plex"),
    ("YouTube (Free)", "YouTube"),
)

# ---------------------------------------------------------------------------
# Provider filtering & normalization rules
# ---------------------------------------------------------------------------

# Substrings that identify paid add-on channels hosted inside another app.
# Standalone native services whose names happen to include "Channel" are
# protected by STANDALONE_CHANNEL_ALLOWLIST below.
ADDON_CHANNEL_PATTERNS: tuple[str, ...] = (
    "amazon channel",
    "amzon channel",  # Observed TMDB typo (e.g. "Outside TV Features Amzon Channel")
    "apple tv channel",
    "roku premium channel",
    "youtube channel",
    "youtube primetime",
    "hulu channel",
    "prime video channel",
    "paramount+ channel",
    " on hulu",
    " on amazon",
    " on roku",
    "add-on",
    "addon",
    " via ",
)

STANDALONE_CHANNEL_ALLOWLIST: frozenset[str] = frozenset(
    {
        "the criterion channel",
        "criterion channel",
        "the roku channel",
        "channel 4",
        "all 4",
        "hallmark movies now",
        "history vault",
        "smithsonian channel",
        "national geographic",
    }
)

# Cable / live-TV-bundle / TV-everywhere apps (separated from pure SVOD apps)
CABLE_LIVE_TV_PROVIDERS: frozenset[str] = frozenset(
    {
        "fubotv",
        "spectrum on demand",
        "directv",
        "directv stream",
        "sling tv",
        "sling tv orange and blue",
        "youtube tv",
        "philo",
        "tnt",
        "tbs",
        "trutv",
        "tru tv",
        "usa network",
        "fxnow",
        "amc",
        "nbc",
        "cbs",
        "abc",
        "fox",
        "syfy",
        "bravo",
        "e!",
        "oxygen",
        "tcm",
        "freeform",
        "lifetime",
        "a&e",
        "history",
        "comedy central",
        "mtv",
        "vh1",
        "bet",
        "paramount network",
        "showtime anytime",
        "adult swim",
        "cartoon network",
        "disneynow",
        "hulu live tv",
    }
)

# Library services (free with a library card — grouped under Free / Library)
LIBRARY_FREE_PROVIDERS: frozenset[str] = frozenset({"kanopy", "hoopla"})

# Canonical display names to merge duplicate tiers (ad-tier suffixes are stripped first)
PROVIDER_CANONICAL_MAP: dict[str, str] = {
    "netflix": "Netflix",
    "amazon prime video": "Amazon Prime Video",
    "prime video": "Amazon Prime Video",
    "max": "HBO Max",
    "hbo max": "HBO Max",
    "disney plus": "Disney+",
    "disney+": "Disney+",
    "hulu": "Hulu",
    "apple tv plus": "Apple TV+",
    "apple tv+": "Apple TV+",
    "peacock": "Peacock",
    "peacock premium": "Peacock",
    "peacock premium plus": "Peacock",
    "paramount plus": "Paramount+",
    "paramount+": "Paramount+",
    "paramount plus essential": "Paramount+",
    "paramount+ essential": "Paramount+",
    "paramount plus premium": "Paramount+",
    "paramount+ premium": "Paramount+",
    "paramount plus with showtime": "Paramount+",
    "paramount+ with showtime": "Paramount+",
    "mgm plus": "MGM+",
    "mgm+": "MGM+",
    "amc plus": "AMC+",
    "amc+": "AMC+",
    "starz": "STARZ",
    "crunchyroll": "Crunchyroll",
    "criterion channel": "The Criterion Channel",
    "the criterion channel": "The Criterion Channel",
    "mubi": "MUBI",
    "shudder": "Shudder",
    "tubi tv": "Tubi",
    "pluto tv": "Pluto TV",
    "the roku channel": "The Roku Channel",
    "plex": "Plex",
    "fandango at home free": "Fandango at Home (Free)",
    "vudu free": "Fandango at Home (Free)",
    "youtube free": "YouTube (Free)",
    "freevee": "Amazon Freevee",
    "amazon freevee": "Amazon Freevee",
    "kanopy": "Kanopy (Library)",
    "hoopla": "Hoopla (Library)",
    "viki": "Rakuten Viki",
    "rakuten viki": "Rakuten Viki",
    "iqiyi": "iQIYI",
    "kocowa": "KOCOWA+",
    "kocowa+": "KOCOWA+",
    "hidive": "HIDIVE",
    "britbox": "BritBox",
    "acorn tv": "Acorn TV",
    "pbs": "PBS",
    "pbs masterpiece": "PBS",
}


def is_addon_channel(provider_name: str) -> bool:
    """Return True if a TMDB provider name represents a paid third-party channel add-on."""
    low = _WS_RE.sub(" ", provider_name.strip()).lower()
    if low in STANDALONE_CHANNEL_ALLOWLIST:
        return False
    return any(pat in low for pat in ADDON_CHANNEL_PATTERNS)


def normalize_provider_name(provider_name: str) -> str:
    """Merge ad-tier / premium-tier duplicates into a single clean platform name."""
    cleaned = _WS_RE.sub(" ", provider_name.strip())
    stripped = _ADS_SUFFIX_RE.sub("", cleaned).strip()
    return PROVIDER_CANONICAL_MAP.get(stripped.lower(), stripped)


@lru_cache(maxsize=4096)
def normalize_title(title: str) -> str:
    """Normalize Unicode, punctuation, and case for robust title matching."""
    nfkd = unicodedata.normalize("NFKD", title or "")
    stripped = "".join(c for c in nfkd if not unicodedata.combining(c))
    stripped = unicodedata.normalize("NFC", stripped).lower()
    return _NON_WORD_RE.sub(" ", stripped).strip()


def parse_year(val: Any) -> int | None:
    if val is None:
        return None
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return None
    try:
        return int(float(s))
    except ValueError:
        return None


def extract_tmdb_year(date_str: str | None) -> int | None:
    if not date_str or len(date_str) < 4:
        return None
    try:
        return int(date_str[:4])
    except ValueError:
        return None


def _is_upcoming(release_date: str | None, csv_year: int | None) -> bool:
    today = dt.date.today()
    if csv_year is not None and csv_year > today.year:
        return True
    if release_date:
        try:
            return dt.date.fromisoformat(release_date) > today
        except ValueError:
            pass
    return False


def _empty_result(
    primary_category: str, media_type: str = "Unknown", *, versioned: bool = False
) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "media_type": media_type,
        "tmdb_id": None,
        "tmdb_title": "",
        "tmdb_year": None,
        "tmdb_release_date": "",
        "match_score": 0.0,
        "native_subs": [],
        "free_ads": [],
        "cable_live": [],
        "excluded_addons": [],
        "has_rent_buy": False,
        "primary_category": primary_category,
        "justwatch_link": "",
    }
    if versioned:
        payload["_cache_version"] = CACHE_SCHEMA_VERSION
    return payload


def _cache_key(region: str, entry: dict[str, Any]) -> str:
    return f"{region.upper()}::{entry['name']}::{entry['year']}"


def _is_valid_cache_hit(cached: Any) -> bool:
    return isinstance(cached, dict) and cached.get("_cache_version") == CACHE_SCHEMA_VERSION


# ---------------------------------------------------------------------------
# TMDB API Client
# ---------------------------------------------------------------------------


class TMDBAuthError(RuntimeError):
    """Raised when TMDB rejects the configured token or API key."""


def _parse_retry_after(header_val: str | None, default: float) -> float:
    if not header_val:
        return default
    try:
        return max(0.0, float(header_val))
    except ValueError:
        pass
    try:
        target = parsedate_to_datetime(header_val)
        if target.tzinfo is None:
            target = target.replace(tzinfo=dt.timezone.utc)
        delay = (target - dt.datetime.now(dt.timezone.utc)).total_seconds()
        return max(0.0, min(delay, 30.0))
    except (TypeError, ValueError):
        return default


class TMDBClient:
    def __init__(self, token: str | None = None, api_key: str | None = None, timeout: int = 15):
        if not token and not api_key:
            raise ValueError("Provide either a TMDB v4 Read Access Token or a v3 API key.")
        self.token = token
        self.api_key = api_key
        self.timeout = timeout
        self._local = threading.local()
        self._sessions: list[requests.Session] = []
        self._sessions_lock = threading.Lock()

    def __enter__(self) -> TMDBClient:
        return self

    def __exit__(self, *_: Any) -> None:
        self.close()

    def _get_session(self) -> requests.Session:
        sess = getattr(self._local, "session", None)
        if sess is None:
            sess = requests.Session()
            sess.headers["Accept"] = "application/json"
            if self.token:
                sess.headers["Authorization"] = f"Bearer {self.token}"
            self._local.session = sess
            with self._sessions_lock:
                self._sessions.append(sess)
        return sess

    def close(self) -> None:
        with self._sessions_lock:
            for sess in self._sessions:
                try:
                    sess.close()
                except Exception:
                    pass
            self._sessions.clear()

    def verify_credentials(self) -> None:
        """Fail fast before processing the full watchlist if TMDB credentials are invalid."""
        self._get("/authentication", max_retries=2)

    def _get(self, path: str, params: dict[str, Any] | None = None, max_retries: int = 4) -> dict[str, Any]:
        url = f"{TMDB_BASE_URL}{path}"
        query = dict(params or {})
        if not self.token and self.api_key:
            query["api_key"] = self.api_key

        session = self._get_session()
        attempts = max(1, max_retries)
        backoff = 1.0

        for attempt in range(attempts):
            is_last = attempt == attempts - 1
            try:
                resp = session.get(url, params=query, timeout=self.timeout)
            except requests.RequestException as exc:
                if is_last:
                    raise RuntimeError(f"Network error on TMDB request {path}: {exc}") from exc
                time.sleep(backoff)
                backoff = min(backoff * 2, 10.0)
                continue

            status = resp.status_code
            if status == 200:
                return resp.json()
            if status == 401:
                raise TMDBAuthError(
                    "TMDB rejected your credentials (HTTP 401 Unauthorized). "
                    "Verify your TMDB_TOKEN (v4 Read Access Token) or TMDB_API_KEY (v3 API Key)."
                )
            if status == 429:
                if is_last:
                    raise RuntimeError(f"TMDB rate limit exceeded (HTTP 429) after {attempts} attempts: {path}")
                delay = max(_parse_retry_after(resp.headers.get("Retry-After"), backoff), backoff)
                time.sleep(delay)
                backoff = min(backoff * 2, 10.0)
                continue
            if status in (500, 502, 503, 504) and not is_last:
                time.sleep(backoff)
                backoff = min(backoff * 2, 10.0)
                continue
            resp.raise_for_status()

        raise AssertionError("Unreachable")

    @staticmethod
    def _has_strong_exact_match(
        results: list[dict[str, Any]], norm_query: str, year: int, media_type: str
    ) -> bool:
        if not norm_query:
            return False
        title_key, orig_key, date_key = _MEDIA_FIELDS[media_type]
        for r in results:
            if (
                normalize_title(r.get(title_key, "")) != norm_query
                and normalize_title(r.get(orig_key, "")) != norm_query
            ):
                continue
            cand_year = extract_tmdb_year(r.get(date_key))
            if cand_year is not None and abs(cand_year - year) <= 1:
                if int(r.get("vote_count") or 0) >= 50 or float(r.get("popularity") or 0.0) >= 10.0:
                    return True
        return False

    def _search_media(
        self, title: str, year: int | None, media_type: str
    ) -> list[tuple[float, str, dict[str, Any]]]:
        endpoint = "/search/movie" if media_type == "movie" else "/search/tv"
        year_param = "year" if media_type == "movie" else "first_air_date_year"
        norm_q = normalize_title(title)

        results: list[dict[str, Any]] = []
        if year is not None:
            data = self._get(endpoint, {"query": title, year_param: year, "include_adult": "false"})
            results.extend(data.get("results", []))

        # Also query without a year filter when results are empty or lack a well-established
        # exact match within +/-1 year (handles festival-vs-theatrical year gaps, 0-vote stubs,
        # and subtitle variants like "Wake Up Dead Man: A Knives Out Mystery").
        if not results or (year is not None and not self._has_strong_exact_match(results, norm_q, year, media_type)):
            data = self._get(endpoint, {"query": title, "include_adult": "false"})
            seen_ids = {r["id"] for r in results}
            results.extend(r for r in data.get("results", []) if r["id"] not in seen_ids)

        return [(self._score_candidate(title, year, r, media_type), media_type, r) for r in results]

    def search_best_match(self, title: str, year: int | None) -> dict[str, Any] | None:
        """
        Search TMDB movies first, then fall back to TV series (for miniseries,
        K-dramas, anime series, or shorts tracked on Letterboxd).
        """
        candidates = self._search_media(title, year, "movie")
        if candidates:
            best_score, _, best_item = max(candidates, key=lambda c: c[0])
            best_votes = int(best_item.get("vote_count") or 0)
        else:
            best_score, best_votes = 0.0, 0

        if best_score < 0.98 or best_votes < 20:
            candidates.extend(self._search_media(title, year, "tv"))

        if not candidates:
            return None

        top_score, top_media_type, top_item = max(candidates, key=lambda c: c[0])
        if top_score < 0.45:
            return None

        return {**top_item, "_media_type": top_media_type, "_match_score": round(top_score, 3)}

    @staticmethod
    def _title_similarity(query_title: str, cand_title: str) -> float:
        norm_q = normalize_title(query_title)
        norm_c = normalize_title(cand_title)
        if not norm_q or not norm_c:
            return 0.0
        if norm_q == norm_c:
            return 1.0

        sim = SequenceMatcher(None, norm_q, norm_c).ratio()

        # Handle subtitle differences without splitting hyphenated words (e.g. "Kick-Ass"):
        # Letterboxd "Wake Up Dead Man" vs. TMDB "Wake Up Dead Man: A Knives Out Mystery".
        cand_prefix = _SUBTITLE_SPLIT_RE.split(cand_title, maxsplit=1)[0]
        if cand_prefix != cand_title and normalize_title(cand_prefix) == norm_q:
            sim = max(sim, 0.95)
        query_prefix = _SUBTITLE_SPLIT_RE.split(query_title, maxsplit=1)[0]
        if query_prefix != query_title and normalize_title(query_prefix) == norm_c:
            sim = max(sim, 0.92)

        return sim

    @classmethod
    def _score_candidate(
        cls, query_title: str, query_year: int | None, item: dict[str, Any], media_type: str
    ) -> float:
        title_key, orig_key, date_key = _MEDIA_FIELDS[media_type]
        cand_title = item.get(title_key) or ""
        orig_title = item.get(orig_key) or ""

        title_sim = cls._title_similarity(query_title, cand_title)
        if orig_title and orig_title != cand_title:
            title_sim = max(title_sim, cls._title_similarity(query_title, orig_title))

        cand_year = extract_tmdb_year(item.get(date_key))
        if query_year is None:
            year_score = 0.05
        elif cand_year is None:
            year_score = -0.15  # Penalize undated TMDB stubs when watchlist year is known
        else:
            diff = abs(query_year - cand_year)
            year_score = 0.25 if diff == 0 else 0.18 if diff == 1 else 0.0 if diff == 2 else -0.35

        media_bonus = 0.02 if media_type == "movie" else 0.0

        # Log-scaled vote count & popularity so mainstream releases with a 1-year
        # festival/theatrical gap beat obscure 0-vote stubs with the same title.
        votes = max(0, int(item.get("vote_count") or 0))
        pop = max(0.0, float(item.get("popularity") or 0.0))
        vote_bonus = min(math.log10(votes + 1) * 0.036, 0.16)
        pop_bonus = min(math.log10(pop + 1) * 0.02, 0.05)

        return title_sim * 0.75 + year_score + media_bonus + vote_bonus + pop_bonus

    def get_watch_providers(self, media_type: str, tmdb_id: int, region: str) -> dict[str, Any]:
        data = self._get(f"/{media_type}/{tmdb_id}/watch/providers")
        return data.get("results", {}).get(region.upper(), {})


# ---------------------------------------------------------------------------
# Categorization logic
# ---------------------------------------------------------------------------


def classify_providers(
    region_data: dict[str, Any], release_date: str | None, csv_year: int | None
) -> dict[str, Any]:
    """
    Separate TMDB watch providers into:
      - native_subs: True native SVOD platforms (excluding paid add-on channels & cable TV)
      - free_ads: Free / ad-supported / library streaming
      - cable_live: Cable login / live TV bundle services
      - excluded_addons: Filtered-out third-party add-on channels (for transparency)
      - has_rent_buy: Whether digital rent/buy exists
      - primary_category: Highest-priority availability bucket
    """
    native_subs: list[str] = []
    free_ads: list[str] = []
    cable_live: list[str] = []
    excluded_addons: list[str] = []

    def _add_unique(target: list[str], name: str) -> None:
        if name not in target:
            target.append(name)

    for bucket in ("flatrate", "free", "ads"):
        for p in region_data.get(bucket, []):
            raw_name = _WS_RE.sub(" ", (p.get("provider_name") or "").strip())
            if not raw_name:
                continue
            if is_addon_channel(raw_name):
                _add_unique(excluded_addons, raw_name)
                continue
            norm = normalize_provider_name(raw_name)
            if bucket == "flatrate":
                low = raw_name.lower()
                if low in CABLE_LIVE_TV_PROVIDERS or norm.lower() in CABLE_LIVE_TV_PROVIDERS:
                    _add_unique(cable_live, norm)
                elif low in LIBRARY_FREE_PROVIDERS:
                    _add_unique(free_ads, norm)
                else:
                    _add_unique(native_subs, norm)
            else:
                _add_unique(free_ads, norm)

    has_rent_buy = bool(region_data.get("rent") or region_data.get("buy"))

    if native_subs:
        primary_category = "Native Subscription"
    elif free_ads:
        primary_category = "Free / Ad-Supported"
    elif cable_live:
        primary_category = "Cable / Live TV Only"
    elif has_rent_buy:
        primary_category = "Rent / Buy Only"
    elif _is_upcoming(release_date, csv_year):
        primary_category = "Upcoming / Unreleased"
    else:
        primary_category = "Unavailable / Not Listed"

    return {
        "native_subs": native_subs,
        "free_ads": free_ads,
        "cable_live": cable_live,
        "excluded_addons": excluded_addons,
        "has_rent_buy": has_rent_buy,
        "primary_category": primary_category,
        "justwatch_link": region_data.get("link", ""),
    }


# ---------------------------------------------------------------------------
# Main processing pipeline
# ---------------------------------------------------------------------------


def load_watchlist_csv(csv_path: Path) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        fieldnames = reader.fieldnames or []
        if "Name" not in fieldnames:
            raise ValueError(
                f"Invalid Letterboxd CSV '{csv_path.name}': missing required 'Name' column "
                f"(found columns: {fieldnames})."
            )
        for row in reader:
            name = (row.get("Name") or "").strip()
            if not name:
                continue
            rows.append(
                {
                    "row_index": len(rows),
                    "date_added": (row.get("Date") or "").strip(),
                    "name": name,
                    "year": parse_year(row.get("Year")),
                    "letterboxd_uri": (row.get("Letterboxd URI") or "").strip(),
                }
            )
    return rows


def process_entry(
    entry: dict[str, Any],
    client: TMDBClient,
    region: str,
    cache: dict[str, Any],
    cache_lock: threading.Lock,
    refresh: bool = False,
) -> dict[str, Any]:
    key = _cache_key(region, entry)
    if not refresh:
        with cache_lock:
            cached = cache.get(key)
        if _is_valid_cache_hit(cached):
            return {**entry, **cached}

    match = client.search_best_match(entry["name"], entry["year"])
    if not match:
        cat = "Upcoming / Unreleased" if _is_upcoming(None, entry["year"]) else "Not Found on TMDB"
        result_payload = _empty_result(cat, versioned=True)
    else:
        media_type = match["_media_type"]
        title_key, _, date_key = _MEDIA_FIELDS[media_type]
        tmdb_id = match["id"]
        release_date = match.get(date_key) or ""
        region_data = client.get_watch_providers(media_type, tmdb_id, region)
        result_payload = {
            "_cache_version": CACHE_SCHEMA_VERSION,
            "media_type": "Movie" if media_type == "movie" else "TV Series",
            "tmdb_id": tmdb_id,
            "tmdb_title": match.get(title_key) or "",
            "tmdb_year": extract_tmdb_year(release_date),
            "tmdb_release_date": release_date,
            "match_score": match.get("_match_score", 0.0),
            **classify_providers(region_data, release_date, entry["year"]),
        }

    with cache_lock:
        cache[key] = result_payload
    return {**entry, **result_payload}


# ---------------------------------------------------------------------------
# Excel Workbook & CSV Export
# ---------------------------------------------------------------------------


def _safe_excel_text(value: str) -> str:
    """Prevent Excel from interpreting titles starting with '=' as formulas."""
    return f"'{value}" if value.startswith("=") else value


def _master_row_values(item: dict[str, Any], *, escape_excel: bool = False) -> list[Any]:
    fmt = _safe_excel_text if escape_excel else (lambda s: s)
    return [
        fmt(item["name"]),
        item["year"] if item["year"] is not None else "",
        item["media_type"],
        item["primary_category"],
        ", ".join(item["native_subs"]),
        ", ".join(item["free_ads"]),
        ", ".join(item["cable_live"]),
        "Yes" if item["has_rent_buy"] else "No",
        ", ".join(item["excluded_addons"]),
        fmt(item["tmdb_title"]),
        item["tmdb_year"] if item["tmdb_year"] is not None else "",
        item["match_score"],
        item["date_added"],
        item["letterboxd_uri"],
        item["justwatch_link"],
    ]


def _other_streaming_platforms(item: dict[str, Any], current_platform: str) -> str:
    all_plats = dict.fromkeys(item["native_subs"] + item["free_ads"])
    return ", ".join(p for p in all_plats if p != current_platform)


def _unique_sheet_name(label: str, used_names: set[str]) -> str:
    base = _INVALID_SHEET_RE.sub("", label).strip(" '")[:31].strip(" '") or "Platform"
    candidate = base
    suffix_num = 2
    while candidate.lower() in used_names:
        suffix = f"_{suffix_num}"
        candidate = base[: 31 - len(suffix)].rstrip(" '") + suffix
        suffix_num += 1
    used_names.add(candidate.lower())
    return candidate


def build_excel_workbook(
    results: list[dict[str, Any]],
    output_path: Path,
    region: str,
    include_platform_tabs: bool = False,
) -> None:
    wb = Workbook()

    # Palette (slate / navy muted theme)
    header_fill = PatternFill("solid", fgColor="1F3864")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    subhdr_font = Font(name="Calibri", size=11, bold=True, color="1F3864")
    zebra_fill = PatternFill("solid", fgColor="F7F9FC")
    base_font = Font(name="Calibri", size=10, color="1A1A1A")
    bold_font = Font(name="Calibri", size=10, bold=True, color="1A1A1A")
    link_font = Font(name="Calibri", size=10, color="1155CC", underline="single")

    cat_fills = {
        "Native Subscription": PatternFill("solid", fgColor="E2EFDA"),
        "Free / Ad-Supported": PatternFill("solid", fgColor="DDEBF7"),
        "Cable / Live TV Only": PatternFill("solid", fgColor="FFF2CC"),
        "Rent / Buy Only": PatternFill("solid", fgColor="FCE4D6"),
        "Upcoming / Unreleased": PatternFill("solid", fgColor="EDEDED"),
        "Unavailable / Not Listed": PatternFill("solid", fgColor="F2F2F2"),
        "Not Found on TMDB": PatternFill("solid", fgColor="F8CBAD"),
        "Lookup Error": PatternFill("solid", fgColor="F4CCCC"),
    }

    thin_side = Side(style="thin", color="D9D9D9")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def style_header_row(ws: Any, row_idx: int, col_count: int) -> None:
        ws.row_dimensions[row_idx].height = 24
        for col in range(1, col_count + 1):
            c = ws.cell(row=row_idx, column=col)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            c.border = border

    def auto_fit_columns(ws: Any, max_widths: dict[int, int] | None = None) -> None:
        caps = max_widths or {}
        for col in ws.columns:
            col_idx = col[0].column
            longest = max((len(str(cell.value or "")) for cell in col), default=0)
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(longest + 3, 12), caps.get(col_idx, 42))

    def style_data_row(
        ws: Any,
        row_idx: int,
        col_count: int,
        *,
        bold_cols: tuple[int, ...] = (),
        fill_overrides: dict[int, PatternFill] | None = None,
        link_cols: tuple[int, ...] = (),
    ) -> None:
        overrides = fill_overrides or {}
        for col in range(1, col_count + 1):
            c = ws.cell(row=row_idx, column=col)
            c.border = border
            if col in overrides:
                c.fill = overrides[col]
            elif row_idx % 2 == 0:
                c.fill = zebra_fill
            if col in link_cols and c.value:
                c.hyperlink = str(c.value)
                c.font = link_font
            else:
                c.font = bold_font if col in bold_cols else base_font

    def finalize_table_sheet(ws: Any, col_count: int, max_widths: dict[int, int]) -> None:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(col_count)}{ws.max_row}"
        auto_fit_columns(ws, max_widths)

    def write_platform_tab(
        used_names: set[str], tab_title: str, platform_key: str, items: list[dict[str, Any]]
    ) -> None:
        ws_p = wb.create_sheet(_unique_sheet_name(tab_title, used_names))
        cols = ["Title", "Year", "Media Type", "Also On", "Date Added", "Letterboxd Link"]
        ws_p.append(cols)
        style_header_row(ws_p, 1, len(cols))
        for item in sorted(items, key=lambda x: (x["name"].lower(), x["year"] or 0)):
            ws_p.append(
                [
                    _safe_excel_text(item["name"]),
                    item["year"] if item["year"] is not None else "",
                    item["media_type"],
                    _other_streaming_platforms(item, platform_key),
                    item["date_added"],
                    item["letterboxd_uri"],
                ]
            )
            style_data_row(ws_p, ws_p.max_row, len(cols), link_cols=(6,))
        finalize_table_sheet(ws_p, len(cols), {1: 42, 4: 30, 6: 28})

    # Compute platform groupings
    native_by_platform: dict[str, list[dict[str, Any]]] = defaultdict(list)
    free_by_platform: dict[str, list[dict[str, Any]]] = defaultdict(list)
    fallback_buckets: dict[str, list[dict[str, Any]]] = defaultdict(list)
    category_counts: Counter[str] = Counter()

    for r in results:
        cat = r["primary_category"]
        category_counts[cat] += 1
        for plat in r["native_subs"]:
            native_by_platform[plat].append(r)
        for plat in r["free_ads"]:
            free_by_platform[plat].append(r)
        if not r["native_subs"] and not r["free_ads"]:
            fallback_buckets[cat].append(r)

    sorted_native_platforms = sorted(native_by_platform, key=lambda p: (-len(native_by_platform[p]), p.lower()))
    sorted_free_platforms = sorted(free_by_platform, key=lambda p: (-len(free_by_platform[p]), p.lower()))

    # -----------------------------------------------------------------------
    # Sheet 1: Summary
    # -----------------------------------------------------------------------
    ws_sum = wb.active
    ws_sum.title = "Summary"

    ws_sum["A1"] = f"Letterboxd Watchlist — Native Streaming Summary ({region.upper()})"
    ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F3864")
    ws_sum["A2"] = (
        f"Generated {dt.datetime.now().strftime('%Y-%m-%d %H:%M')} | "
        f"Total Watchlist Titles: {len(results)} | Data: TMDB / JustWatch (paid add-on channels excluded)"
    )
    ws_sum["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    # Overview table
    ws_sum["A4"] = "Availability Breakdown"
    ws_sum["A4"].font = subhdr_font
    for i, h in enumerate(("Category", "Film Count", "% of Watchlist"), start=1):
        ws_sum.cell(row=5, column=i, value=h)
    style_header_row(ws_sum, 5, 3)

    row_ptr = 6
    total_count = max(len(results), 1)
    for cat in ORDERED_CATEGORIES:
        cnt = category_counts.get(cat, 0)
        if cat == "Lookup Error" and cnt == 0:
            continue
        ws_sum.cell(row=row_ptr, column=1, value=cat).fill = cat_fills.get(cat, zebra_fill)
        ws_sum.cell(row=row_ptr, column=1).font = bold_font
        ws_sum.cell(row=row_ptr, column=2, value=cnt).font = base_font
        pct_cell = ws_sum.cell(row=row_ptr, column=3, value=cnt / total_count)
        pct_cell.number_format = "0.0%"
        pct_cell.font = base_font
        for col in range(1, 4):
            ws_sum.cell(row=row_ptr, column=col).border = border
        row_ptr += 1

    # Platform Leaderboard
    row_ptr += 1
    ws_sum.cell(
        row=row_ptr, column=1, value="Streaming Platforms (Native Subscriptions & Free / Library)"
    ).font = subhdr_font
    row_ptr += 1
    for i, h in enumerate(("Platform", "Type", "Available Titles"), start=1):
        ws_sum.cell(row=row_ptr, column=i, value=h)
    style_header_row(ws_sum, row_ptr, 3)
    row_ptr += 1

    for idx, plat in enumerate(sorted_native_platforms):
        ws_sum.cell(row=row_ptr, column=1, value=plat).font = bold_font
        ws_sum.cell(row=row_ptr, column=2, value="Native Subscription").font = base_font
        ws_sum.cell(row=row_ptr, column=3, value=len(native_by_platform[plat])).font = base_font
        for col in range(1, 4):
            c = ws_sum.cell(row=row_ptr, column=col)
            c.border = border
            if idx % 2 == 1:
                c.fill = zebra_fill
        row_ptr += 1

    free_fill = cat_fills["Free / Ad-Supported"]
    for plat in sorted_free_platforms:
        ws_sum.cell(row=row_ptr, column=1, value=plat).font = bold_font
        ws_sum.cell(row=row_ptr, column=2, value="Free / Ad-Supported").font = base_font
        ws_sum.cell(row=row_ptr, column=3, value=len(free_by_platform[plat])).font = base_font
        for col in range(1, 4):
            c = ws_sum.cell(row=row_ptr, column=col)
            c.border = border
            c.fill = free_fill
        row_ptr += 1

    auto_fit_columns(ws_sum, {1: 42, 2: 24, 3: 18})

    # -----------------------------------------------------------------------
    # Sheet 2: Sorted by Platform
    # -----------------------------------------------------------------------
    ws_plat = wb.create_sheet("Sorted by Platform")
    plat_cols = [
        "Streaming Platform",
        "Tier / Category",
        "Title",
        "Year",
        "Media Type",
        "Also Available On",
        "Letterboxd Link",
        "JustWatch / TMDB Link",
    ]
    ws_plat.append(plat_cols)
    style_header_row(ws_plat, 1, len(plat_cols))

    def write_platform_rows(platform_label: str, tier_label: str, items: list[dict[str, Any]]) -> None:
        tier_fill = cat_fills.get(tier_label)
        overrides = {2: tier_fill} if tier_fill else None
        for item in sorted(items, key=lambda x: (x["name"].lower(), x["year"] or 0)):
            ws_plat.append(
                [
                    platform_label,
                    tier_label,
                    _safe_excel_text(item["name"]),
                    item["year"] if item["year"] is not None else "",
                    item["media_type"],
                    _other_streaming_platforms(item, platform_label),
                    item["letterboxd_uri"],
                    item["justwatch_link"],
                ]
            )
            style_data_row(
                ws_plat,
                ws_plat.max_row,
                len(plat_cols),
                bold_cols=(1,),
                fill_overrides=overrides,
                link_cols=(7, 8),
            )

    for plat in sorted_native_platforms:
        write_platform_rows(plat, "Native Subscription", native_by_platform[plat])
    for plat in sorted_free_platforms:
        write_platform_rows(plat, "Free / Ad-Supported", free_by_platform[plat])
    for cat in ORDERED_CATEGORIES[2:]:
        if fallback_buckets.get(cat):
            write_platform_rows(f"— {cat} —", cat, fallback_buckets[cat])

    finalize_table_sheet(ws_plat, len(plat_cols), {1: 28, 2: 24, 3: 44, 4: 10, 5: 14, 6: 32, 7: 26, 8: 32})

    # -----------------------------------------------------------------------
    # Sheet 3: All Films (Master 1-Row-Per-Film Table)
    # -----------------------------------------------------------------------
    ws_all = wb.create_sheet("All Films (Master)")
    ws_all.append(list(MASTER_COLUMNS))
    style_header_row(ws_all, 1, len(MASTER_COLUMNS))

    cat_rank = {c: i for i, c in enumerate(ORDERED_CATEGORIES)}
    sorted_master = sorted(
        results,
        key=lambda r: (
            cat_rank.get(r["primary_category"], 99),
            r["native_subs"][0].lower() if r["native_subs"] else "zzz",
            r["name"].lower(),
        ),
    )

    for item in sorted_master:
        ws_all.append(_master_row_values(item, escape_excel=True))
        cat_fill = cat_fills.get(item["primary_category"])
        style_data_row(
            ws_all,
            ws_all.max_row,
            len(MASTER_COLUMNS),
            bold_cols=(4,) if cat_fill else (),
            fill_overrides={4: cat_fill} if cat_fill else None,
            link_cols=(14, 15),
        )

    finalize_table_sheet(
        ws_all, len(MASTER_COLUMNS), {1: 42, 4: 24, 5: 34, 6: 26, 7: 22, 9: 34, 10: 36, 14: 26, 15: 32}
    )

    # -----------------------------------------------------------------------
    # Optional: Separate worksheet tab per native platform + selected free tabs
    # -----------------------------------------------------------------------
    if include_platform_tabs:
        used_names = {ws.title.lower() for ws in wb.worksheets}
        for plat in sorted_native_platforms:
            write_platform_tab(used_names, plat, plat, native_by_platform[plat])

        extra_tabs = [
            (plat_key, tab_title, free_by_platform[plat_key])
            for plat_key, tab_title in EXTRA_FREE_PLATFORM_TABS
            if free_by_platform.get(plat_key)
        ]
        extra_tabs.sort(key=lambda t: (-len(t[2]), t[1].lower()))
        for plat_key, tab_title, items in extra_tabs:
            write_platform_tab(used_names, tab_title, plat_key, items)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def _save_cache_atomic(cache_path: Path, cache: dict[str, Any]) -> None:
    cache_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = cache_path.with_suffix(cache_path.suffix + ".tmp")
    tmp_path.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp_path, cache_path)


def export_csv(results: list[dict[str, Any]], csv_output_path: Path) -> None:
    csv_output_path.parent.mkdir(parents=True, exist_ok=True)
    with csv_output_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(MASTER_COLUMNS)
        for r in results:
            writer.writerow(_master_row_values(r))


def main() -> int:
    # Avoid UnicodeEncodeError when printing non-CP1252 titles on Windows terminals
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(errors="replace")
            except Exception:
                pass

    parser = argparse.ArgumentParser(
        description="Sort a Letterboxd watchlist CSV by native streaming platforms using TMDB (JustWatch data)."
    )
    parser.add_argument("csv_file", type=Path, help="Path to your exported Letterboxd watchlist CSV.")
    parser.add_argument(
        "--region",
        default="US",
        help="ISO 3166-1 alpha-2 country code for streaming catalogs (default: US).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("letterboxd_streaming_sorted.xlsx"),
        help="Output Excel workbook path (default: letterboxd_streaming_sorted.xlsx).",
    )
    parser.add_argument(
        "--csv-out",
        type=Path,
        default=None,
        help="Optional path to also export a flat CSV copy.",
    )
    parser.add_argument(
        "--platform-tabs",
        action="store_true",
        help=(
            "Also create an individual worksheet tab for each native streaming platform "
            "plus Kanopy, Tubi, Hoopla, Fandango at Home, Plex, and YouTube."
        ),
    )
    parser.add_argument(
        "--token",
        default=os.environ.get("TMDB_TOKEN"),
        help="TMDB v4 API Read Access Token (or set TMDB_TOKEN env var).",
    )
    parser.add_argument(
        "--api-key",
        default=os.environ.get("TMDB_API_KEY"),
        help="TMDB v3 API Key (alternative to --token; or set TMDB_API_KEY env var).",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=6,
        help="Concurrent worker threads for TMDB queries (default: 6).",
    )
    parser.add_argument(
        "--cache",
        type=Path,
        default=Path("tmdb_watch_cache.json"),
        help="Local JSON cache file to avoid redundant lookups on re-runs.",
    )
    parser.add_argument(
        "--refresh",
        action="store_true",
        help="Ignore existing cache and fetch fresh streaming data from TMDB.",
    )
    args = parser.parse_args()

    region = args.region.strip().upper()
    if len(region) != 2 or not region.isalpha():
        print(
            f"Error: Invalid --region '{args.region}'. "
            "Use a 2-letter ISO 3166-1 alpha-2 country code (e.g., US, GB, CA, AU).",
            file=sys.stderr,
        )
        return 1

    if not args.csv_file.exists():
        print(f"Error: CSV file not found: {args.csv_file}", file=sys.stderr)
        return 1

    try:
        entries = load_watchlist_csv(args.csv_file)
    except ValueError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print(f"Loaded {len(entries)} titles from {args.csv_file.name} (Region: {region})")

    cache: dict[str, Any] = {}
    if args.cache.exists():
        try:
            loaded = json.loads(args.cache.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                cache = loaded
        except Exception:
            cache = {}

    results_by_idx: dict[int, dict[str, Any]] = {}
    pending_entries: list[dict[str, Any]] = []
    for entry in entries:
        cached = None if args.refresh else cache.get(_cache_key(region, entry))
        if _is_valid_cache_hit(cached):
            results_by_idx[entry["row_index"]] = {**entry, **cached}
        else:
            pending_entries.append(entry)

    errors = 0
    if pending_entries:
        if not args.token and not args.api_key:
            print(
                "Error: Missing TMDB credentials.\n"
                "Set TMDB_TOKEN (recommended v4 Read Access Token) or TMDB_API_KEY, or pass --token / --api-key.\n"
                "Get a free key at: https://www.themoviedb.org/settings/api",
                file=sys.stderr,
            )
            return 1

        with TMDBClient(token=args.token, api_key=args.api_key) as client:
            try:
                client.verify_credentials()
            except TMDBAuthError as exc:
                print(f"Error: {exc}", file=sys.stderr)
                return 1
            except Exception as exc:
                print(f"Error: Could not reach TMDB API: {exc}", file=sys.stderr)
                return 1

            start = time.time()
            completed = len(results_by_idx)
            cache_lock = threading.Lock()

            try:
                with ThreadPoolExecutor(max_workers=max(1, args.workers)) as pool:
                    future_map = {
                        pool.submit(process_entry, entry, client, region, cache, cache_lock, args.refresh): entry
                        for entry in pending_entries
                    }
                    for future in as_completed(future_map):
                        entry = future_map[future]
                        try:
                            results_by_idx[entry["row_index"]] = future.result()
                        except TMDBAuthError as exc:
                            print(f"\nError: {exc}", file=sys.stderr)
                            return 1
                        except Exception as exc:
                            errors += 1
                            results_by_idx[entry["row_index"]] = {
                                **entry,
                                **_empty_result("Lookup Error", media_type="Error"),
                            }
                            print(f"\n[WARN] Failed '{entry['name']}' ({entry['year']}): {exc}", file=sys.stderr)
                        completed += 1
                        if completed % 15 == 0 or completed == len(entries):
                            elapsed = time.time() - start
                            print(
                                f"\rProcessed {completed}/{len(entries)} titles ({elapsed:.1f}s)...",
                                end="",
                                flush=True,
                            )
            except KeyboardInterrupt:
                print("\nInterrupted! Saving partial cache so your next run resumes quickly...", file=sys.stderr)
                with cache_lock:
                    _save_cache_atomic(args.cache, cache)
                return 130

            print()
            with cache_lock:
                _save_cache_atomic(args.cache, cache)
    else:
        print(f"Using cached data for all {len(entries)} titles (pass --refresh to re-query TMDB).")

    results = [results_by_idx[i] for i in range(len(entries))]

    build_excel_workbook(
        results,
        output_path=args.output,
        region=region,
        include_platform_tabs=args.platform_tabs,
    )
    print(f"Saved Excel workbook: {args.output.resolve()}")

    if args.csv_out:
        export_csv(results, args.csv_out)
        print(f"Saved CSV export:     {args.csv_out.resolve()}")

    counts = Counter(r["primary_category"] for r in results)
    print("\n--- Summary ---")
    for k, v in counts.most_common():
        print(f"  {k:<26} {v:>4}")
    if errors:
        print(f"  (Lookup errors: {errors})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
