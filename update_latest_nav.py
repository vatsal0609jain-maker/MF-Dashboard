#!/usr/bin/env python3
"""
Fast, Incremental Daily AMFI NAV Updater (`update_latest_nav.py`).

Primary Source (1 HTTP request for all schemes):
  - https://www.amfiindia.com/spages/NAVAll.txt
  - Automatic fallback: https://portal.amfiindia.com/spages/NAVAll.txt
  - Dynamically parses header columns (`Net Asset Value` and `Date`) or indexes
    from the right (`parts[-2]`, `parts[-1]`) so both 6-column and 8-column
    AMFI formats work cleanly.

Fallback Source (only for tracked schemes missing from AMFI or behind latest date):
  - https://api.mfapi.in/mf/{scheme_code}/latest

Updates:
  - Upserts (`INSERT OR REPLACE`) new NAV rows into `nav_history` in `mf_data.db`
  - Refreshes `schemes` summary columns (`earliest_nav_date`, `latest_nav_date`,
    `latest_nav`, `total_nav_days`, `history_years`, `updated_at`)
  - Keeps SQLite in cloud-safe `DELETE` journal mode (`VACUUM`)
  - Keeps `universe.csv` synchronized with latest NAV dates/values
  - Invokes `compute_metrics.py` so `fund_metrics`, `calendar_returns`,
    `calculation_audit`, and `metrics_summary.csv` all update together.
"""

from __future__ import annotations

import sqlite3
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import pandas as pd
import requests

import compute_metrics as cm

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "mf_data.db"
UNIVERSE_CSV = BASE_DIR / "universe.csv"

AMFI_URLS = (
    "https://www.amfiindia.com/spages/NAVAll.txt",
    "https://portal.amfiindia.com/spages/NAVAll.txt",
)
MFAPI_LATEST_URL = "https://api.mfapi.in/mf/{scheme_code}/latest"

AMFI_TIMEOUT_SEC = 25
MFAPI_TIMEOUT_SEC = 12
MFAPI_DELAY_SEC = 0.15
MAX_RETRIES = 3


def _make_session() -> requests.Session:
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
            ),
            "Accept": "text/plain, application/json, */*",
        }
    )
    return session


def parse_amfi_date(raw: str) -> str | None:
    """Parse AMFI date string (e.g. '02-Dec-2026') into 'YYYY-MM-DD'."""
    s = str(raw or "").strip()
    if not s:
        return None
    for fmt in ("%d-%b-%Y", "%d-%B-%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def parse_mfapi_date(raw: str) -> str | None:
    """Parse MFapi.in date string (e.g. '02-12-2026') into 'YYYY-MM-DD'."""
    s = str(raw or "").strip()
    if not s:
        return None
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d-%b-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def fetch_amfi_navall(
    session: requests.Session,
    target_codes: set[int],
) -> tuple[dict[int, tuple[str, float]], str | None, list[str]]:
    """
    Download AMFI NAVAll.txt in a single HTTP request and extract latest
    (nav_date, nav) for all scheme codes in `target_codes`.

    Parses dynamically by header column names (`Net Asset Value`, `Date`) with
    fallback to right-aligned indices (`parts[-2]`, `parts[-1]`) so both
    6-column and 8-column AMFI formats work seamlessly.
    """
    errors: list[str] = []
    raw_text: str | None = None
    used_url: str | None = None

    for url in AMFI_URLS:
        for attempt in range(MAX_RETRIES):
            try:
                resp = session.get(url, timeout=AMFI_TIMEOUT_SEC)
                if resp.status_code == 200 and len(resp.text) > 50_000 and ";" in resp.text[:500]:
                    raw_text = resp.text
                    used_url = url
                    break
                errors.append(f"{url} -> HTTP {resp.status_code} (attempt {attempt + 1})")
            except requests.RequestException as exc:
                errors.append(f"{url} -> {exc} (attempt {attempt + 1})")
            time.sleep(min(1.5 * (attempt + 1), 4.0))
        if raw_text is not None:
            break

    if raw_text is None:
        return {}, None, errors

    nav_idx: int | None = None
    date_idx: int | None = None
    code_idx: int = 0
    header_col_count: int | None = None
    extracted: dict[int, tuple[str, float]] = {}

    for raw_line in raw_text.splitlines():
        line = raw_line.strip()
        if not line or ";" not in line:
            continue
        parts = [p.strip() for p in line.split(";")]

        # Detect header row dynamically
        if parts[0].lower() == "scheme code":
            header_col_count = len(parts)
            lower_cols = [c.lower() for c in parts]
            for i, col in enumerate(lower_cols):
                if col == "scheme code":
                    code_idx = i
                elif "net asset value" in col:
                    nav_idx = i
                elif col == "date":
                    date_idx = i
            continue

        if len(parts) < 5:
            continue

        code_str = parts[code_idx] if code_idx < len(parts) else parts[0]
        if not code_str.isdigit():
            continue
        code = int(code_str)
        if code not in target_codes:
            continue

        # Use header-discovered indices when column count matches, else index from end
        if (
            nav_idx is not None
            and date_idx is not None
            and header_col_count is not None
            and len(parts) == header_col_count
        ):
            nav_str = parts[nav_idx]
            date_str = parts[date_idx]
        else:
            nav_str = parts[-2]
            date_str = parts[-1]

        nav_date = parse_amfi_date(date_str)
        if not nav_date:
            continue
        try:
            nav_val = float(nav_str.replace(",", ""))
        except ValueError:
            continue
        if nav_val <= 0:
            continue

        # Keep latest date if a scheme code appears more than once
        prev = extracted.get(code)
        if prev is None or nav_date >= prev[0]:
            extracted[code] = (nav_date, nav_val)

    return extracted, used_url, errors


def fetch_mfapi_latest(
    session: requests.Session,
    scheme_code: int,
) -> tuple[str, float] | None:
    """Fallback lookup for a single scheme via MFapi.in `/latest` endpoint."""
    url = MFAPI_LATEST_URL.format(scheme_code=scheme_code)
    for attempt in range(MAX_RETRIES):
        try:
            resp = session.get(url, timeout=MFAPI_TIMEOUT_SEC)
            if resp.status_code == 200:
                payload = resp.json()
                data = payload.get("data") or []
                if data:
                    nav_date = parse_mfapi_date(data[0].get("date", ""))
                    nav_val = float(str(data[0].get("nav", "0")).replace(",", ""))
                    if nav_date and nav_val > 0:
                        return (nav_date, nav_val)
                return None
            if resp.status_code in (429, 500, 502, 503, 504):
                time.sleep(min(1.5 * (attempt + 1), 4.0))
                continue
            return None
        except (requests.RequestException, ValueError, KeyError):
            time.sleep(min(1.5 * (attempt + 1), 4.0))
    return None


def _sync_universe_csv(conn: sqlite3.Connection, universe_csv: Path) -> None:
    """Keep universe.csv latest_nav_date / latest_nav / total_nav_days in sync with SQLite."""
    if not universe_csv.exists():
        return
    u_df = pd.read_csv(universe_csv)
    s_df = pd.read_sql_query(
        "SELECT scheme_code, latest_nav_date, latest_nav, total_nav_days FROM schemes",
        conn,
    )
    if s_df.empty:
        return
    s_map = s_df.set_index("scheme_code")
    for col in ("latest_nav_date", "latest_nav", "total_nav_days"):
        if col in u_df.columns:
            mapped = u_df["scheme_code"].map(s_map[col])
            u_df[col] = mapped.where(mapped.notna(), u_df[col])
    u_df.to_csv(universe_csv, index=False)


def run_daily_nav_update(
    db_path: Path = DB_PATH,
    universe_csv: Path = UNIVERSE_CSV,
    rf_rate: float = cm.DEFAULT_RF_RATE,
    run_metrics: bool = True,
) -> dict[str, Any]:
    """
    Execute incremental daily NAV update and recompute metrics.
    Returns a diagnostics dictionary suitable for CLI output and Streamlit UI feedback.
    """
    if not db_path.exists():
        raise FileNotFoundError(f"Database not found at {db_path}")

    conn = sqlite3.connect(db_path)
    conn.execute("PRAGMA journal_mode = DELETE;")
    conn.execute("PRAGMA foreign_keys = ON;")

    try:
        schemes_df = pd.read_sql_query(
            "SELECT scheme_code, amc, scheme_name, category, latest_nav_date, latest_nav "
            "FROM schemes ORDER BY scheme_code",
            conn,
        )
        if schemes_df.empty:
            raise RuntimeError("No schemes found in `schemes` table of mf_data.db.")

        db_codes = set(schemes_df["scheme_code"].astype(int).tolist())
        if universe_csv.exists():
            u_codes = set(pd.read_csv(universe_csv)["scheme_code"].astype(int).tolist())
            target_codes = db_codes | u_codes
        else:
            target_codes = db_codes

        prev_state: dict[int, tuple[str, float]] = {
            int(r["scheme_code"]): (str(r["latest_nav_date"]), float(r["latest_nav"]))
            for _, r in schemes_df.iterrows()
        }
        prev_latest_date = str(schemes_df["latest_nav_date"].max())
        prev_nav_row_count = int(conn.execute("SELECT COUNT(*) FROM nav_history").fetchone()[0])

        session = _make_session()
        amfi_data, amfi_url, fetch_warnings = fetch_amfi_navall(session, target_codes)

        # Determine target latest date published across the universe
        candidate_dates = [dt for dt, _ in amfi_data.values()]
        target_latest_date = max(candidate_dates) if candidate_dates else prev_latest_date

        # Fallback to MFapi.in /latest ONLY for schemes missing from AMFI or still behind target date
        fallback_codes = sorted(
            code
            for code in db_codes
            if (code not in amfi_data) or (amfi_data[code][0] < target_latest_date)
        )
        merged_updates: dict[int, tuple[str, float, str]] = {
            code: (dt, nav, "AMFI") for code, (dt, nav) in amfi_data.items() if code in db_codes
        }

        mfapi_used_count = 0
        mfapi_failed_codes: list[int] = []
        for code in fallback_codes:
            fb = fetch_mfapi_latest(session, code)
            time.sleep(MFAPI_DELAY_SEC)
            if fb is None:
                if code not in merged_updates:
                    mfapi_failed_codes.append(code)
                continue
            fb_date, fb_nav = fb
            cur = merged_updates.get(code)
            if cur is None or fb_date > cur[0]:
                merged_updates[code] = (fb_date, fb_nav, "MFapi.in")
                mfapi_used_count += 1

        if not merged_updates:
            detail = "; ".join(fetch_warnings) if fetch_warnings else "No NAV records returned"
            raise RuntimeError(
                f"Failed to fetch latest NAVs from both AMFI and MFapi.in. Details: {detail}"
            )

        # Upsert into nav_history
        upsert_rows = [
            (int(code), dt, float(nav))
            for code, (dt, nav, _src) in merged_updates.items()
        ]
        conn.executemany(
            "INSERT OR REPLACE INTO nav_history (scheme_code, nav_date, nav) VALUES (?, ?, ?)",
            upsert_rows,
        )

        # Recompute scheme summary columns directly from nav_history
        now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        schemes_updated_count = 0
        for code in sorted(db_codes):
            agg = conn.execute(
                "SELECT MIN(nav_date), MAX(nav_date), COUNT(*) FROM nav_history WHERE scheme_code = ?",
                (code,),
            ).fetchone()
            if not agg or not agg[1]:
                continue
            earliest_dt, latest_dt, total_days = str(agg[0]), str(agg[1]), int(agg[2])
            latest_nav_row = conn.execute(
                "SELECT nav FROM nav_history WHERE scheme_code = ? AND nav_date = ?",
                (code, latest_dt),
            ).fetchone()
            latest_nav = float(latest_nav_row[0]) if latest_nav_row else prev_state[code][1]

            d0 = datetime.strptime(earliest_dt, "%Y-%m-%d")
            d1 = datetime.strptime(latest_dt, "%Y-%m-%d")
            hist_yrs = round((d1 - d0).days / 365.25, 4)

            prev_dt, prev_nav = prev_state[code]
            if latest_dt > prev_dt or (latest_dt == prev_dt and abs(latest_nav - prev_nav) > 1e-6):
                schemes_updated_count += 1

            conn.execute(
                """
                UPDATE schemes
                SET earliest_nav_date = ?,
                    latest_nav_date   = ?,
                    latest_nav        = ?,
                    total_nav_days    = ?,
                    history_years     = ?,
                    updated_at        = ?
                WHERE scheme_code = ?
                """,
                (earliest_dt, latest_dt, latest_nav, total_days, hist_yrs, now_iso, code),
            )

        conn.commit()
        new_nav_row_count = int(conn.execute("SELECT COUNT(*) FROM nav_history").fetchone()[0])

        # Reload updated schemes for diagnostics
        updated_schemes_df = pd.read_sql_query(
            "SELECT scheme_code, amc, category, scheme_name, latest_nav_date, latest_nav "
            "FROM schemes ORDER BY amc, category",
            conn,
        )
        new_latest_date = str(updated_schemes_df["latest_nav_date"].max())
        older_df = updated_schemes_df[updated_schemes_df["latest_nav_date"] < new_latest_date]
        older_schemes = [
            {
                "scheme_code": int(r["scheme_code"]),
                "amc": str(r["amc"]),
                "category": str(r["category"]),
                "scheme_name": str(r["scheme_name"]),
                "latest_nav_date": str(r["latest_nav_date"]),
            }
            for _, r in older_df.iterrows()
        ]

        _sync_universe_csv(conn, universe_csv)

        # Keep SQLite single-file & cloud-safe (DELETE journal mode + VACUUM)
        conn.execute("PRAGMA journal_mode = DELETE;")
        conn.execute("VACUUM;")
    finally:
        conn.close()

    metrics_count = 0
    if run_metrics:
        fm_df, _ = cm.run_metrics_engine(db_path=db_path, rf_rate=rf_rate)
        metrics_count = len(fm_df)
        # Re-verify cloud-safe DELETE journal mode after metrics write
        vconn = sqlite3.connect(db_path)
        try:
            vconn.execute("PRAGMA journal_mode = DELETE;")
            vconn.execute("VACUUM;")
        finally:
            vconn.close()

    return {
        "prev_latest_date": prev_latest_date,
        "new_latest_date": new_latest_date,
        "amfi_source_url": amfi_url,
        "schemes_total": len(db_codes),
        "schemes_from_amfi": sum(1 for c in amfi_data if c in db_codes),
        "schemes_from_mfapi_fallback": mfapi_used_count,
        "schemes_updated": schemes_updated_count,
        "new_rows_inserted": new_nav_row_count - prev_nav_row_count,
        "total_nav_rows": new_nav_row_count,
        "metrics_recomputed": metrics_count,
        "older_date_schemes": older_schemes,
        "mfapi_failed_codes": mfapi_failed_codes,
        "warnings": fetch_warnings,
    }


def print_diagnostics(res: dict[str, Any]) -> None:
    print("\n================ DAILY NAV UPDATE DIAGNOSTICS ================")
    print(f"Previous latest NAV date   : {res['prev_latest_date']}")
    print(f"New latest NAV date        : {res['new_latest_date']}")
    print(f"AMFI primary source        : {res['amfi_source_url'] or 'FAILED (used MFapi.in fallback)'}")
    print(f"Tracked schemes            : {res['schemes_total']}")
    print(f"Matched in AMFI NAVAll.txt : {res['schemes_from_amfi']} / {res['schemes_total']}")
    print(f"Updated via MFapi fallback : {res['schemes_from_mfapi_fallback']}")
    print(f"Schemes updated (date/NAV) : {res['schemes_updated']}")
    print(f"New nav_history rows added : {res['new_rows_inserted']} (total: {res['total_nav_rows']:,})")
    if res["metrics_recomputed"]:
        print(f"Metrics recomputed         : {res['metrics_recomputed']} schemes (SQLite + metrics_summary.csv)")
    if res["warnings"]:
        print("Fetch warnings             :")
        for w in res["warnings"]:
            print(f"  - {w}")
    if res["mfapi_failed_codes"]:
        print(f"Unreachable scheme codes   : {res['mfapi_failed_codes']}")
    if res["older_date_schemes"]:
        print(f"\nSchemes still on an older date than {res['new_latest_date']} ({len(res['older_date_schemes'])}):")
        for item in res["older_date_schemes"]:
            print(
                f"  - {item['scheme_code']} | {item['amc']} | {item['latest_nav_date']} | {item['scheme_name']}"
            )
    else:
        print(f"\nAll {res['schemes_total']} schemes are on {res['new_latest_date']}!")
    print("==============================================================\n")


if __name__ == "__main__":
    summary = run_daily_nav_update()
    print_diagnostics(summary)
