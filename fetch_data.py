#!/usr/bin/env python3
"""
Automated Mutual Fund Data Pipeline (MFapi.in -> SQLite + CSVs).

Discovers, verifies, and fetches historical NAVs for flagship open-ended
Direct Plan - Growth equity schemes across 10 major Indian AMCs and
5 SEBI equity categories.

Outputs:
  - universe.csv          : Master metadata table of verified schemes
  - mf_data.db            : SQLite database with indexed `schemes` and `nav_history` tables
  - monthly_factsheet.csv : Pre-populated template for monthly AUM/TER/analyst notes uploads
"""

from __future__ import annotations

import logging
import re
import sqlite3
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any

import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

BASE_URL = "https://api.mfapi.in"
MAX_WORKERS = 3
REQUEST_DELAY_SEC = 0.20
REQUEST_TIMEOUT_SEC = 25
MAX_RETRIES = 4
MAX_STALE_DAYS = 10
MIN_HISTORY_YEARS_TARGET = 6  # Keep full history (>= 6Y where available)

OUTPUT_DIR = Path(__file__).resolve().parent
UNIVERSE_CSV = OUTPUT_DIR / "universe.csv"
DB_PATH = OUTPUT_DIR / "mf_data.db"
FACTSHEET_CSV = OUTPUT_DIR / "monthly_factsheet.csv"


@dataclass(frozen=True)
class AMCConfig:
    name: str
    search_prefixes: tuple[str, ...]
    fund_house_keywords: tuple[str, ...]


@dataclass(frozen=True)
class CategoryConfig:
    name: str
    sebi_category: str
    search_terms: tuple[str, ...]
    category_regex: str


TARGET_AMCS: tuple[AMCConfig, ...] = (
    AMCConfig("HDFC", ("HDFC",), ("hdfc",)),
    AMCConfig("ICICI Prudential", ("ICICI Prudential",), ("icici prudential",)),
    AMCConfig("SBI", ("SBI",), ("sbi",)),
    AMCConfig("Nippon India", ("Nippon India",), ("nippon india",)),
    AMCConfig("Kotak Mahindra", ("Kotak",), ("kotak",)),
    AMCConfig("Axis", ("Axis",), ("axis",)),
    AMCConfig("Quant", ("Quant",), ("quant",)),
    AMCConfig("Parag Parikh (PPFAS)", ("Parag Parikh",), ("ppfas", "parag parikh")),
    AMCConfig("DSP", ("DSP",), ("dsp",)),
    AMCConfig("Motilal Oswal", ("Motilal Oswal",), ("motilal oswal",)),
    AMCConfig("Invesco Mutual Fund", ("Invesco India",), ("invesco",)),
    AMCConfig("Bandhan Mutual Fund", ("Bandhan",), ("bandhan",)),
    AMCConfig("Aditya Birla Sun Life (ABSL)", ("Aditya Birla Sun Life",), ("aditya birla",)),
    AMCConfig("WhiteOak Capital", ("WhiteOak Capital",), ("whiteoak",)),
    AMCConfig("Tata Mutual Fund", ("Tata",), ("tata",)),
    AMCConfig("UTI Mutual Fund", ("UTI",), ("uti",)),
    AMCConfig("Mirae Asset", ("Mirae Asset",), ("mirae asset",)),
)

TARGET_CATEGORIES: tuple[CategoryConfig, ...] = (
    CategoryConfig(
        name="Large Cap Fund",
        sebi_category="Equity Scheme - Large Cap Fund",
        search_terms=("Large Cap",),
        category_regex=r"equity schemes?\s*-\s*large cap fund",
    ),
    CategoryConfig(
        name="Flexi Cap Fund",
        sebi_category="Equity Scheme - Flexi Cap Fund",
        search_terms=("Flexi Cap", "Flexicap"),
        category_regex=r"equity schemes?\s*-\s*flexi cap fund",
    ),
    CategoryConfig(
        name="Mid Cap Fund",
        sebi_category="Equity Scheme - Mid Cap Fund",
        search_terms=("Mid Cap", "Midcap"),
        category_regex=r"equity schemes?\s*-\s*mid cap fund",
    ),
    CategoryConfig(
        name="Small Cap Fund",
        sebi_category="Equity Scheme - Small Cap Fund",
        search_terms=("Small Cap", "Smallcap"),
        category_regex=r"equity schemes?\s*-\s*small cap fund",
    ),
    CategoryConfig(
        name="Multi Cap Fund",
        sebi_category="Equity Scheme - Multi Cap Fund",
        search_terms=("Multi Cap", "Multicap"),
        category_regex=r"equity schemes?\s*-\s*multi cap fund",
    ),
    CategoryConfig(
        name="Large & Mid Cap Fund",
        sebi_category="Equity Scheme - Large & Mid Cap Fund",
        search_terms=("Large & Mid Cap", "Large and Mid Cap", "Large & Midcap", "Large and Midcap"),
        category_regex=r"equity schemes?\s*-\s*large\s*(?:&|and)\s*mid\s*cap fund",
    ),
    CategoryConfig(
        name="Focused Fund",
        sebi_category="Equity Scheme - Focused Fund",
        search_terms=("Focused",),
        category_regex=r"equity schemes?\s*-\s*focused fund",
    ),
    CategoryConfig(
        name="Multi Asset Allocation Fund",
        sebi_category="Hybrid Scheme - Multi Asset Allocation",
        search_terms=("Multi Asset", "Multi-Asset"),
        category_regex=r"hybrid schemes?\s*-\s*multi asset allocation(?:\s+fund)?",
    ),
)

# Strictly excluded substrings (case-insensitive)
EXCLUDED_KEYWORDS: tuple[str, ...] = (
    "regular",
    "idcw",
    "dividend",
    "bonus",
    "segregated",
    "etf",
    "index",
    "nifty",
    "sensex",
    "fof",
    "fund of fund",
    "institutional",
    "payout",
    "reinvestment",
    "bse",
    "mid & small",
    "mid and small",
    "elss",
    "tax saver",
    "arbitrage",
    "global",
    "overseas",
    "retirement",
    "children",
    "close ended",
    "interval",
    "liquid",
    "passive",
    "omni",
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("mf_pipeline")


# ---------------------------------------------------------------------------
# Polite HTTP Client with Rate-Limiting & Retries
# ---------------------------------------------------------------------------

class MFAPIClient:
    """Thread-safe HTTP client for MFapi.in with polite rate-limiting and retries."""

    def __init__(
        self,
        base_url: str = BASE_URL,
        delay_sec: float = REQUEST_DELAY_SEC,
        timeout_sec: int = REQUEST_TIMEOUT_SEC,
        max_retries: int = MAX_RETRIES,
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.delay_sec = delay_sec
        self.timeout_sec = timeout_sec
        self.max_retries = max_retries
        self._lock = threading.Lock()
        self._last_request_ts = 0.0

        self._session = requests.Session()
        retry_strategy = Retry(
            total=2,
            backoff_factor=0.5,
            status_forcelist=(429, 500, 502, 503, 504),
            allowed_methods=("GET",),
        )
        adapter = HTTPAdapter(
            max_retries=retry_strategy,
            pool_connections=MAX_WORKERS + 2,
            pool_maxsize=MAX_WORKERS + 2,
        )
        self._session.mount("https://", adapter)
        self._session.mount("http://", adapter)
        self._session.headers.update({"User-Agent": "MF-Dashboard-DataPipeline/1.0"})

    def _throttle(self) -> None:
        with self._lock:
            now = time.monotonic()
            elapsed = now - self._last_request_ts
            if elapsed < self.delay_sec:
                time.sleep(self.delay_sec - elapsed)
            self._last_request_ts = time.monotonic()

    def get_json(self, path: str, params: dict[str, Any] | None = None) -> Any:
        url = f"{self.base_url}{path}"
        last_exc: Exception | None = None
        for attempt in range(1, self.max_retries + 1):
            self._throttle()
            try:
                resp = self._session.get(url, params=params, timeout=self.timeout_sec)
                resp.raise_for_status()
                return resp.json()
            except (requests.RequestException, ValueError) as exc:
                last_exc = exc
                backoff = min(2 ** (attempt - 1), 8)
                logger.warning(
                    "Request failed (%s, params=%s) attempt %d/%d: %s; retrying in %ds",
                    path,
                    params,
                    attempt,
                    self.max_retries,
                    exc,
                    backoff,
                )
                time.sleep(backoff)
        raise RuntimeError(f"Failed GET {url} after {self.max_retries} attempts: {last_exc}")

    def search(self, query: str) -> list[dict[str, Any]]:
        data = self.get_json("/mf/search", params={"q": query})
        return data if isinstance(data, list) else []

    def fetch_latest(self, scheme_code: int) -> dict[str, Any]:
        data = self.get_json(f"/mf/{scheme_code}/latest")
        return data if isinstance(data, dict) else {}

    def fetch_full_history(self, scheme_code: int) -> dict[str, Any]:
        data = self.get_json(f"/mf/{scheme_code}")
        return data if isinstance(data, dict) else {}


# ---------------------------------------------------------------------------
# Discovery & Verification Logic
# ---------------------------------------------------------------------------

def _normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip().lower()


def _is_excluded_name(scheme_name: str, category: CategoryConfig | None = None) -> bool:
    name_l = _normalize_text(scheme_name)
    for kw in EXCLUDED_KEYWORDS:
        if kw in name_l:
            return True
    if category is not None:
        if category.name != "Large & Mid Cap Fund" and (
            "large & mid" in name_l or "large and mid" in name_l
        ):
            return True
        if category.name != "Focused Fund" and "focused" in name_l:
            return True
        if category.name != "Multi Asset Allocation Fund" and "multi asset" in name_l:
            return True
    return False


def _is_explicit_direct_growth(scheme_name: str) -> bool:
    name_l = _normalize_text(scheme_name)
    return "direct" in name_l and "growth" in name_l


def _is_bare_name_candidate(scheme_name: str) -> bool:
    """
    Some AMFI entries (e.g., certain Motilal Oswal funds) omit plan/option
    labels from schemeName so all 4 variants share the exact bare scheme name.
    """
    name_l = _normalize_text(scheme_name)
    return "direct" not in name_l and "regular" not in name_l and "growth" not in name_l


def _parse_amfi_date(date_str: str) -> date | None:
    try:
        return datetime.strptime(date_str.strip(), "%d-%m-%Y").date()
    except (ValueError, AttributeError):
        return None


def _matches_amc(meta: dict[str, Any], amc: AMCConfig) -> bool:
    fund_house = _normalize_text(str(meta.get("fund_house", "")))
    return any(kw in fund_house for kw in amc.fund_house_keywords)


def _matches_category(meta: dict[str, Any], category: CategoryConfig) -> bool:
    raw_cat = _normalize_text(str(meta.get("scheme_category", "")))
    return bool(re.fullmatch(category.category_regex, raw_cat))


def _is_open_ended(meta: dict[str, Any]) -> bool:
    scheme_type = _normalize_text(str(meta.get("scheme_type", "")))
    return "open ended" in scheme_type


def _is_fresh_nav(latest_dt: date | None, today: date) -> bool:
    if latest_dt is None:
        return False
    return (today - latest_dt).days <= MAX_STALE_DAYS


def discover_candidate_codes(
    client: MFAPIClient, amc: AMCConfig, category: CategoryConfig
) -> tuple[list[tuple[int, str]], bool]:
    """
    Search MFapi.in for an (AMC, Category) pair.
    Returns (candidates, is_bare_fallback) where candidates is a list of
    (scheme_code, scheme_name).
    """
    raw_matches: dict[int, str] = {}
    for prefix in amc.search_prefixes:
        for term in category.search_terms:
            results = client.search(f"{prefix} {term}")
            for item in results:
                code = item.get("schemeCode")
                name = item.get("schemeName", "")
                if code is None or not name:
                    continue
                if _is_excluded_name(name, category):
                    continue
                raw_matches[int(code)] = name

    explicit_direct = [
        (code, name)
        for code, name in raw_matches.items()
        if _is_explicit_direct_growth(name)
    ]
    if explicit_direct:
        return explicit_direct, False

    # Fallback for AMFI bare-named schemes (e.g., Motilal Oswal Large/Mid/Multi Cap)
    bare_candidates = [
        (code, name)
        for code, name in raw_matches.items()
        if _is_bare_name_candidate(name)
    ]
    return bare_candidates, True


def verify_and_select_scheme(
    client: MFAPIClient,
    amc: AMCConfig,
    category: CategoryConfig,
    today: date,
) -> dict[str, Any] | None:
    """
    Locate, validate, and fetch full NAV history for the flagship
    Direct Plan - Growth scheme of a single (AMC, Category) pair.
    """
    candidates, is_bare_fallback = discover_candidate_codes(client, amc, category)
    if not candidates:
        return None

    valid_latest: list[dict[str, Any]] = []
    for code, _search_name in candidates:
        payload = client.fetch_latest(code)
        meta = payload.get("meta") or {}
        data = payload.get("data") or []
        if not meta or not data:
            continue

        if not _matches_amc(meta, amc):
            continue
        if not _is_open_ended(meta):
            continue
        if not _matches_category(meta, category):
            continue

        # For bare-named AMFI schemes, IDCW options carry an isin_div_reinvestment
        # while Growth options have isin_div_reinvestment == None.
        if is_bare_fallback and meta.get("isin_div_reinvestment") is not None:
            continue

        latest_entry = data[0]
        latest_dt = _parse_amfi_date(latest_entry.get("date", ""))
        if not _is_fresh_nav(latest_dt, today):
            continue

        try:
            latest_nav = float(latest_entry.get("nav"))
        except (TypeError, ValueError):
            continue
        if latest_nav <= 0:
            continue

        valid_latest.append(
            {
                "scheme_code": int(meta.get("scheme_code", code)),
                "meta": meta,
                "latest_date": latest_dt,
                "latest_nav": latest_nav,
            }
        )

    if not valid_latest:
        return None

    # Disambiguate if multiple candidates survived validation
    if is_bare_fallback:
        # Among identical-launch Regular Growth vs Direct Growth pairs,
        # Direct Plan strictly compounds to a higher NAV due to lower TER.
        valid_latest.sort(key=lambda x: x["latest_nav"], reverse=True)
        selected_candidates = [valid_latest[0]]
    else:
        selected_candidates = valid_latest

    # Fetch full NAV history for surviving candidate(s) and pick primary flagship
    verified_records: list[dict[str, Any]] = []
    for cand in selected_candidates:
        code = cand["scheme_code"]
        full_payload = client.fetch_full_history(code)
        meta = full_payload.get("meta") or cand["meta"]
        raw_navs = full_payload.get("data") or []

        nav_by_date: dict[str, float] = {}
        for row in raw_navs:
            dt = _parse_amfi_date(row.get("date", ""))
            if dt is None:
                continue
            try:
                nav_val = float(row.get("nav"))
            except (TypeError, ValueError):
                continue
            if nav_val <= 0:
                continue
            nav_by_date[dt.isoformat()] = nav_val

        if not nav_by_date:
            continue

        sorted_navs = sorted(nav_by_date.items(), key=lambda x: x[0])
        earliest_iso = sorted_navs[0][0]
        latest_iso, latest_nav = sorted_navs[-1]
        latest_dt = date.fromisoformat(latest_iso)
        earliest_dt = date.fromisoformat(earliest_iso)

        if not _is_fresh_nav(latest_dt, today):
            continue

        history_years = round((latest_dt - earliest_dt).days / 365.25, 2)
        scheme_name = str(meta.get("scheme_name", "")).strip()
        if is_bare_fallback and "direct" not in scheme_name.lower():
            scheme_name = f"{scheme_name} - Direct Plan - Growth"

        verified_records.append(
            {
                "scheme_code": code,
                "amc": amc.name,
                "fund_house": str(meta.get("fund_house", "")).strip(),
                "scheme_name": scheme_name,
                "category": category.name,
                "scheme_category_raw": str(meta.get("scheme_category", "")).strip(),
                "scheme_type": str(meta.get("scheme_type", "")).strip(),
                "isin_growth": meta.get("isin_growth"),
                "earliest_nav_date": earliest_iso,
                "latest_nav_date": latest_iso,
                "latest_nav": latest_nav,
                "total_nav_days": len(sorted_navs),
                "history_years": history_years,
                "nav_history": sorted_navs,
            }
        )

    if not verified_records:
        return None

    # Primary flagship selection: longest track record (total_nav_days), then lowest scheme_code
    verified_records.sort(key=lambda r: (-r["total_nav_days"], r["scheme_code"]))
    return verified_records[0]


# ---------------------------------------------------------------------------
# Storage Outputs (SQLite + CSVs)
# ---------------------------------------------------------------------------

def save_to_sqlite(records: list[dict[str, Any]], db_path: Path = DB_PATH) -> None:
    updated_at = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    conn = sqlite3.connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON;")
        conn.execute("PRAGMA journal_mode = DELETE;")
        with conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS schemes (
                    scheme_code         INTEGER PRIMARY KEY,
                    amc                 TEXT NOT NULL,
                    fund_house          TEXT NOT NULL,
                    scheme_name         TEXT NOT NULL,
                    category            TEXT NOT NULL,
                    scheme_category_raw TEXT NOT NULL,
                    scheme_type         TEXT NOT NULL,
                    isin_growth         TEXT,
                    earliest_nav_date   TEXT NOT NULL,
                    latest_nav_date     TEXT NOT NULL,
                    latest_nav          REAL NOT NULL,
                    total_nav_days      INTEGER NOT NULL,
                    history_years       REAL NOT NULL,
                    updated_at          TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS nav_history (
                    scheme_code INTEGER NOT NULL,
                    nav_date    TEXT NOT NULL,
                    nav         REAL NOT NULL,
                    PRIMARY KEY (scheme_code, nav_date),
                    FOREIGN KEY (scheme_code) REFERENCES schemes(scheme_code) ON DELETE CASCADE
                );

                CREATE INDEX IF NOT EXISTS idx_schemes_amc
                    ON schemes(amc);
                CREATE INDEX IF NOT EXISTS idx_schemes_category
                    ON schemes(category);
                CREATE INDEX IF NOT EXISTS idx_schemes_amc_category
                    ON schemes(amc, category);
                CREATE INDEX IF NOT EXISTS idx_nav_history_scheme_date
                    ON nav_history(scheme_code, nav_date);
                CREATE INDEX IF NOT EXISTS idx_nav_history_date
                    ON nav_history(nav_date);
                """
            )

            # Refresh tables cleanly so re-runs stay idempotent
            conn.execute("DELETE FROM nav_history;")
            conn.execute("DELETE FROM schemes;")

            scheme_rows = [
                (
                    r["scheme_code"],
                    r["amc"],
                    r["fund_house"],
                    r["scheme_name"],
                    r["category"],
                    r["scheme_category_raw"],
                    r["scheme_type"],
                    r["isin_growth"],
                    r["earliest_nav_date"],
                    r["latest_nav_date"],
                    r["latest_nav"],
                    r["total_nav_days"],
                    r["history_years"],
                    updated_at,
                )
                for r in records
            ]
            conn.executemany(
                """
                INSERT INTO schemes (
                    scheme_code, amc, fund_house, scheme_name, category,
                    scheme_category_raw, scheme_type, isin_growth,
                    earliest_nav_date, latest_nav_date, latest_nav,
                    total_nav_days, history_years, updated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                scheme_rows,
            )

            nav_rows = (
                (r["scheme_code"], nav_date, nav_val)
                for r in records
                for nav_date, nav_val in r["nav_history"]
            )
            conn.executemany(
                "INSERT INTO nav_history (scheme_code, nav_date, nav) VALUES (?, ?, ?)",
                nav_rows,
            )
    finally:
        conn.close()


def save_universe_csv(records: list[dict[str, Any]], csv_path: Path = UNIVERSE_CSV) -> None:
    df = pd.DataFrame(
        [
            {
                "scheme_code": r["scheme_code"],
                "amc": r["amc"],
                "scheme_name": r["scheme_name"],
                "category": r["category"],
                "latest_nav_date": r["latest_nav_date"],
                "latest_nav": r["latest_nav"],
                "total_nav_days": r["total_nav_days"],
            }
            for r in records
        ]
    )
    df.to_csv(csv_path, index=False)


def save_factsheet_template(
    records: list[dict[str, Any]], csv_path: Path = FACTSHEET_CSV
) -> None:
    """
    Generate monthly_factsheet.csv pre-populated with all fetched schemes.
    Preserves any previously filled user data if re-run.
    """
    existing_map: dict[int, dict[str, Any]] = {}
    if csv_path.exists():
        try:
            existing_df = pd.read_csv(csv_path, dtype={"scheme_code": int})
            for _, row in existing_df.iterrows():
                existing_map[int(row["scheme_code"])] = row.to_dict()
        except Exception:
            existing_map = {}

    rows = []
    for r in records:
        prev = existing_map.get(r["scheme_code"], {})
        rows.append(
            {
                "scheme_code": r["scheme_code"],
                "amc": r["amc"],
                "scheme_name": r["scheme_name"],
                "aum_cr": "" if pd.isna(prev.get("aum_cr", "")) else prev.get("aum_cr", ""),
                "ter_pct": "" if pd.isna(prev.get("ter_pct", "")) else prev.get("ter_pct", ""),
                "internal_tag": "" if pd.isna(prev.get("internal_tag", "")) else prev.get("internal_tag", ""),
                "analyst_notes": "" if pd.isna(prev.get("analyst_notes", "")) else prev.get("analyst_notes", ""),
            }
        )
    pd.DataFrame(rows).to_csv(csv_path, index=False)


# ---------------------------------------------------------------------------
# Summary Reporting
# ---------------------------------------------------------------------------

def print_summary(records: list[dict[str, Any]]) -> None:
    total_nav_rows = sum(r["total_nav_days"] for r in records)
    print("\n" + "=" * 110)
    print(f"MF DATA PIPELINE COMPLETE — {len(records)} schemes verified & saved ({total_nav_rows:,} daily NAV rows)")
    print("=" * 110)

    # Summary by SEBI Category
    print("\nSummary by SEBI Category:")
    cat_counts: dict[str, int] = {c.name: 0 for c in TARGET_CATEGORIES}
    for r in records:
        cat_counts[r["category"]] = cat_counts.get(r["category"], 0) + 1
    for cat_name, count in cat_counts.items():
        print(f"  - {cat_name:<18} : {count}")

    # Summary by AMC
    print("\nSummary by AMC:")
    amc_counts: dict[str, int] = {a.name: 0 for a in TARGET_AMCS}
    for r in records:
        amc_counts[r["amc"]] = amc_counts.get(r["amc"], 0) + 1
    for amc_name, count in amc_counts.items():
        print(f"  - {amc_name:<22} : {count}")

    # Full list of saved schemes
    print("\nSaved Schemes:")
    name_w = max((len(r["scheme_name"]) for r in records), default=40)
    header = (
        f"{'scheme_code':<11} | {'AMC':<20} | {'Category':<15} | "
        f"{'Scheme Name':<{name_w}} | {'Latest NAV Date':<15} | {'History Years':>13}"
    )
    print(header)
    print("-" * len(header))
    for r in records:
        print(
            f"{r['scheme_code']:<11} | {r['amc']:<20} | {r['category']:<15} | "
            f"{r['scheme_name']:<{name_w}} | {r['latest_nav_date']:<15} | {r['history_years']:>12.2f}y"
        )
    print()


# ---------------------------------------------------------------------------
# Main Entrypoint
# ---------------------------------------------------------------------------

def run_pipeline() -> list[dict[str, Any]]:
    today = date.today()
    client = MFAPIClient()
    pairs = [(amc, cat) for amc in TARGET_AMCS for cat in TARGET_CATEGORIES]

    logger.info(
        "Starting automated discovery & verification for %d AMCs x %d categories (%d pairs)...",
        len(TARGET_AMCS),
        len(TARGET_CATEGORIES),
        len(pairs),
    )

    records: list[dict[str, Any]] = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        future_map = {
            executor.submit(verify_and_select_scheme, client, amc, cat, today): (amc, cat)
            for amc, cat in pairs
        }
        for future in as_completed(future_map):
            amc, cat = future_map[future]
            try:
                result = future.result()
                if result is not None:
                    records.append(result)
                    logger.info(
                        "Verified: %-20s | %-15s | %d (%s, %.2fy)",
                        amc.name,
                        cat.name,
                        result["scheme_code"],
                        result["latest_nav_date"],
                        result["history_years"],
                    )
                else:
                    logger.info("No active flagship found: %-20s | %-15s", amc.name, cat.name)
            except Exception as exc:
                logger.error("Error processing %s | %s: %s", amc.name, cat.name, exc)

    # Sort deterministically by Category order, then AMC order
    cat_order = {c.name: idx for idx, c in enumerate(TARGET_CATEGORIES)}
    amc_order = {a.name: idx for idx, a in enumerate(TARGET_AMCS)}
    records.sort(key=lambda r: (cat_order.get(r["category"], 99), amc_order.get(r["amc"], 99)))

    save_universe_csv(records, UNIVERSE_CSV)
    save_to_sqlite(records, DB_PATH)
    save_factsheet_template(records, FACTSHEET_CSV)

    logger.info("Saved %s, %s, and %s", UNIVERSE_CSV.name, DB_PATH.name, FACTSHEET_CSV.name)
    print_summary(records)
    return records


if __name__ == "__main__":
    run_pipeline()
