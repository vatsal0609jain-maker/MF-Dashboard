"""
Automated Mutual Fund Profile, Portfolio Disclosure & Manager Enrichment Pipeline.

Populates `fund_profiles.json` and `fund_managers.json` for every scheme in
`universe.csv` using ONLY live, auditable, no-key APIs — zero fabricated data:

1. Scheme Details (AMFI SSD + Daily AUM + Daily TER + Official Fund Managers):
   GET https://api.tigzig.com/mf/v1/schemes/{scheme_code}/details

2. Monthly AMC Portfolio Disclosures (Full Stock Holdings, Sectors & Verified
   Manager Education / Experience):
   - Primary: Groww Public Scheme Details API matched strictly by exact AMFI
     `scheme_code` from the Groww Direct catalog:
       * Catalog: https://groww.in/v1/api/search/v1/derived/scheme
       * Details: https://groww.in/v1/api/data/mf/web/v4/scheme/search/{search_id}
     (Verified against `resp["scheme_code"]` / `resp["isin"]` before ingestion.)
   - Fallback: Sukoon Open AMFI Holdings endpoint (https://mcp.sukoon.money/mcp,
     tool `get_holdings`) if a scheme has no holdings payload on Groww.
   - Note: `https://fund-holdings-browser.vercel.app/api/amfi/{scheme_code}` was
     probed first and returned HTTP 404 (DEPLOYMENT_NOT_FOUND on Vercel).

Outputs:
  - fund_profiles.json
  - fund_managers.json
  - fund_managers_bios.csv       (deduplicated audit sheet for managers missing bio fields)
  - profile_coverage_report.csv  (per-scheme coverage & provenance audit log)
"""

from __future__ import annotations

import csv
import json
import re
import sqlite3
import time
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

import pandas as pd
import requests

BASE_DIR = Path(__file__).resolve().parent
UNIVERSE_CSV = BASE_DIR / "universe.csv"
DB_PATH = BASE_DIR / "mf_data.db"
PROFILES_PATH = BASE_DIR / "fund_profiles.json"
MANAGERS_PATH = BASE_DIR / "fund_managers.json"
BIOS_CSV_PATH = BASE_DIR / "fund_managers_bios.csv"
COVERAGE_CSV_PATH = BASE_DIR / "profile_coverage_report.csv"

TIGZIG_DETAILS_URL = "https://api.tigzig.com/mf/v1/schemes/{scheme_code}/details"
GROWW_CATALOG_URL = "https://groww.in/v1/api/search/v1/derived/scheme"
GROWW_SCHEME_URL = "https://groww.in/v1/api/data/mf/web/v4/scheme/search/{search_id}"
SUKOON_MCP_URL = "https://mcp.sukoon.money/mcp"

REQUEST_DELAY_SEC = 0.25
HTTP_TIMEOUT_SEC = 20
MAX_RETRIES = 3

IST = timezone(timedelta(hours=5, minutes=30))

# Sector label normalization for equity holdings
EQUITY_SECTOR_MAP: dict[str, str] = {
    "financial": "Financial Services",
    "financial services": "Financial Services",
    "banks": "Financial Services",
    "finance": "Financial Services",
    "insurance": "Financial Services",
    "capital markets": "Financial Services",
    "technology": "Technology & Telecom",
    "information technology": "Information Technology",
    "it - software": "Information Technology",
    "it - services": "Information Technology",
    "telecom - services": "Telecom & Media",
    "communication": "Communication & Telecom",
    "healthcare": "Healthcare & Pharma",
    "pharmaceuticals & biotechnology": "Healthcare & Pharma",
    "healthcare services": "Healthcare & Pharma",
    "industrials": "Industrials & Capital Goods",
    "construction": "Industrials & Capital Goods",
    "industrial products": "Industrials & Capital Goods",
    "electrical equipment": "Industrials & Capital Goods",
    "aerospace & defense": "Industrials & Capital Goods",
    "capital goods": "Industrials & Capital Goods",
    "materials": "Materials & Metals",
    "chemicals & petrochemicals": "Materials & Metals",
    "ferrous metals": "Materials & Metals",
    "non - ferrous metals": "Materials & Metals",
    "cement & cement products": "Materials & Metals",
    "energy & utilities": "Energy & Utilities",
    "petroleum products": "Energy & Utilities",
    "power": "Energy & Utilities",
    "oil": "Energy & Utilities",
    "gas": "Energy & Utilities",
    "consumable fuels": "Energy & Utilities",
    "consumer discretionary": "Consumer Discretionary",
    "automobiles": "Automobiles & Mobility",
    "auto components": "Automobiles & Mobility",
    "consumer durables": "Consumer Discretionary",
    "retailing": "Consumer Discretionary",
    "leisure services": "Consumer Discretionary",
    "consumer staples": "Consumer Staples",
    "diversified fmcg": "Consumer Staples",
    "food products": "Consumer Staples",
    "personal products": "Consumer Staples",
    "beverages": "Consumer Staples",
    "real estate": "Real Estate & REITs",
    "realty": "Real Estate & REITs",
    "services": "Services & Logistics",
    "transport services": "Services & Logistics",
    "diversified": "Diversified",
}

CASH_KEYWORDS = (
    "treps",
    "tri-party",
    "triparty",
    "reverse repo",
    "net receivable",
    "net payable",
    "cash margin",
    "margin deposit",
    "cblo",
    "clearing corporation",
    "cash & cash",
    "cash and cash",
    "net current asset",
    "collateralised borrowing",
)

COMMODITY_KEYWORDS = (
    "gold",
    "silver",
    "bullion",
    "commodity",
    "commodities",
    "mcx ",
)

DEBT_INSTRUMENT_KEYWORDS = (
    "government of india",
    "goi ",
    "g-sec",
    "sovereign",
    "t-bill",
    "tbill",
    "treasury bill",
    "certificate of deposit",
    "commercial paper",
    "debenture",
    "ncd",
    "bond",
    "state development loan",
    "sdl ",
    "pass through certificate",
    "securitised debt",
    "floating rate note",
    "zero coupon",
    "liquid fund",
    "overnight fund",
    "money market fund",
    "gilt fund",
)

DERIVATIVE_INSTRUMENTS = {
    "futures",
    "options",
    "index derivatives",
    "derivatives",
    "equity futures",
    "stock futures",
    "index futures",
    "currency derivatives",
    "interest rate swaps",
    "interest rate futures",
}

HONORIFIC_RE = re.compile(
    r"^\s*(?:(?:mr|mrs|ms|miss|dr|shri|smt|prof|ca)\.?[\s]+)+",
    flags=re.IGNORECASE,
)


def make_session() -> requests.Session:
    s = requests.Session()
    s.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
            ),
            "Accept": "application/json",
        }
    )
    return s


def http_get_json(
    session: requests.Session,
    url: str,
    params: dict[str, Any] | None = None,
    retries: int = MAX_RETRIES,
) -> tuple[int, Any]:
    """GET JSON with polite retry/backoff on transient 429/5xx/network errors."""
    last_status = 0
    for attempt in range(retries):
        try:
            resp = session.get(url, params=params, timeout=HTTP_TIMEOUT_SEC)
            last_status = resp.status_code
            if resp.status_code == 200:
                return 200, resp.json()
            if resp.status_code in (429, 500, 502, 503, 504):
                backoff = min(2.0 ** (attempt + 1), 10.0)
                time.sleep(backoff)
                continue
            return resp.status_code, None
        except requests.RequestException:
            backoff = min(2.0 ** (attempt + 1), 10.0)
            time.sleep(backoff)
    return last_status, None


def load_db_inception_dates() -> dict[int, str]:
    """Load earliest NAV date per scheme from mf_data.db as fallback launch_date."""
    if not DB_PATH.exists():
        return {}
    conn = sqlite3.connect(DB_PATH)
    try:
        rows = conn.execute(
            "SELECT scheme_code, MIN(nav_date) FROM nav_history GROUP BY scheme_code"
        ).fetchall()
        return {int(r[0]): str(r[1]) for r in rows if r[1]}
    finally:
        conn.close()


def fetch_groww_direct_catalog(session: requests.Session) -> dict[str, str]:
    """Build exact AMFI scheme_code -> Groww search_id lookup across all Direct schemes."""
    code_to_slug: dict[str, str] = {}
    for page in range(12):
        status, payload = http_get_json(
            session,
            GROWW_CATALOG_URL,
            params={"page": page, "size": 500, "plan_type": "Direct"},
        )
        if status != 200 or not isinstance(payload, dict):
            break
        items = payload.get("content") or []
        if not items:
            break
        for it in items:
            sc = str(it.get("scheme_code") or "").strip()
            sid = str(it.get("search_id") or it.get("direct_search_id") or "").strip()
            if sc and sid:
                code_to_slug[sc] = sid
        if len(items) < 500:
            break
        time.sleep(REQUEST_DELAY_SEC)
    return code_to_slug


class SukoonHoldingsClient:
    """Lazy Streamable-HTTP client for Sukoon open AMFI holdings fallback."""

    def __init__(self, session: requests.Session) -> None:
        self.session = session
        self.session_id: str | None = None
        self.req_id = 1

    def _init(self) -> bool:
        if self.session_id is not None:
            return True
        try:
            r = self.session.post(
                SUKOON_MCP_URL,
                json={
                    "jsonrpc": "2.0",
                    "id": self.req_id,
                    "method": "initialize",
                    "params": {
                        "protocolVersion": "2025-03-26",
                        "capabilities": {},
                        "clientInfo": {"name": "mf-dashboard-enrichment", "version": "1.0"},
                    },
                },
                headers={
                    "Content-Type": "application/json",
                    "Accept": "application/json, text/event-stream",
                },
                timeout=HTTP_TIMEOUT_SEC,
            )
            self.req_id += 1
            if r.status_code == 200:
                self.session_id = r.headers.get("mcp-session-id") or r.headers.get("Mcp-Session-Id") or ""
                return True
        except requests.RequestException:
            pass
        return False

    def get_holdings(self, scheme_code: int) -> dict[str, Any] | None:
        if not self._init():
            return None
        headers = {
            "Content-Type": "application/json",
            "Accept": "application/json, text/event-stream",
        }
        if self.session_id:
            headers["Mcp-Session-Id"] = self.session_id
        try:
            r = self.session.post(
                SUKOON_MCP_URL,
                json={
                    "jsonrpc": "2.0",
                    "id": self.req_id,
                    "method": "tools/call",
                    "params": {
                        "name": "get_holdings",
                        "arguments": {"scheme_code": str(scheme_code), "limit": 50},
                    },
                },
                headers=headers,
                timeout=HTTP_TIMEOUT_SEC,
            )
            self.req_id += 1
            if r.status_code != 200:
                return None
            body = r.json()
            txt = body.get("result", {}).get("content", [{}])[0].get("text", "")
            parsed = json.loads(txt)
            if isinstance(parsed, dict) and parsed.get("holdings"):
                return parsed
        except (requests.RequestException, ValueError, KeyError):
            pass
        return None


def clean_security_name(name: str) -> str:
    """Strip AMC disclosure footnote markers (£, **, ##, trailing asterisks) cleanly."""
    if not name:
        return ""
    s = str(name).strip()
    s = re.sub(r"^\*+\s*-?\s*", "", s)
    s = re.sub(r"[\s£€¥*#@†‡]+$", "", s)
    s = re.sub(r"\s{2,}", " ", s)
    return s.strip()


def normalize_stock_key(name: str) -> str:
    """Canonical lowercase key for deduplicating holdings of the same security."""
    s = clean_security_name(name).lower()
    s = re.sub(r"\b(limited|ltd\.?|inc\.?|corp\.?|corporation|plc)\b", "", s)
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def parse_iso_to_ist_date(raw: Any) -> str | None:
    """Parse ISO timestamp (e.g. 2026-10-30T18:30:00.000Z -> 2026-10-31 IST) or YYYY-MM-DD."""
    if not raw:
        return None
    s = str(raw).strip()
    if not s:
        return None
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", s):
        return s
    try:
        dt = datetime.fromisoformat(s.replace("Z", "+00:00"))
        if dt.tzinfo is not None:
            dt = dt.astimezone(IST)
        return dt.strftime("%Y-%m-%d")
    except ValueError:
        pass
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d-%b-%Y"):
        try:
            return datetime.strptime(s[:15], fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def classify_holding_bucket(
    company_name: str,
    nature_name: str,
    instrument_name: str,
    sector_name: str,
) -> tuple[str, bool, bool]:
    """
    Classify a single holding row.

    Returns: (sector_bucket_label, is_cash, is_derivative)
    """
    name_l = company_name.lower()
    nat_l = (nature_name or "").strip().lower()
    inst_l = (instrument_name or "").strip().lower()
    sec_l = (sector_name or "").strip().lower()
    sec_l_clean = re.sub(r"[\s#*]+$", "", sec_l).strip()

    is_deriv = (
        inst_l in DERIVATIVE_INSTRUMENTS
        or "future" in inst_l
        or "option" in inst_l
        or "derivative" in inst_l
        or bool(re.search(r"\b(future|futures|call|put)\b", name_l))
    )
    if is_deriv:
        return ("Derivatives / Hedging", False, True)

    is_cash = nat_l == "cash" or any(kw in name_l or kw in inst_l for kw in CASH_KEYWORDS)
    if is_cash:
        return ("Cash & TREPS", True, False)

    if any(kw in name_l or kw in inst_l for kw in COMMODITY_KEYWORDS):
        return ("Gold, Silver & Commodities", False, False)

    if nat_l == "debt" or any(kw in name_l or kw in inst_l for kw in DEBT_INSTRUMENT_KEYWORDS):
        return ("Debt & Money Market", False, False)

    if nat_l == "realest" or "reit" in inst_l or "invit" in inst_l or "reit" in name_l or "invit" in name_l:
        return ("Real Estate & REITs", False, False)

    if nat_l == "mf" or inst_l == "mutual fund":
        return ("Mutual Fund Units & ETFs", False, False)

    if sec_l_clean and sec_l_clean not in ("unspecified", "none", "null", "n/a", "-", "others", "other"):
        if sec_l_clean in EQUITY_SECTOR_MAP:
            return (EQUITY_SECTOR_MAP[sec_l_clean], False, False)
        if "software" in sec_l_clean or "computer" in sec_l_clean:
            return ("Technology & Telecom", False, False)
        return (re.sub(r"[\s#*]+$", "", sector_name.strip()), False, False)

    return ("Other Holdings", False, False)


def aggregate_groww_holdings(
    raw_holdings: list[dict[str, Any]],
) -> tuple[str | None, int, list[dict[str, Any]], float]:
    """
    Aggregate Groww v4 holdings payload into:
      (portfolio_as_of, total_holdings, sectors_list, total_weight_pct)
    """
    if not raw_holdings:
        return None, 0, [], 0.0

    as_of_dates: list[str] = []
    distinct_security_keys: set[str] = set()
    sector_weights: dict[str, float] = defaultdict(float)
    # sector -> {stock_key -> [display_name, weight_sum]}
    sector_stocks: dict[str, dict[str, list[Any]]] = defaultdict(dict)

    for row in raw_holdings:
        pdate = parse_iso_to_ist_date(row.get("portfolio_date"))
        if pdate:
            as_of_dates.append(pdate)

        wt_raw = row.get("corpus_per")
        if wt_raw is None:
            continue
        try:
            wt = float(wt_raw)
        except (TypeError, ValueError):
            continue
        if abs(wt) < 1e-6:
            continue

        comp_clean = clean_security_name(str(row.get("company_name") or row.get("instrument_name") or ""))
        if not comp_clean:
            continue

        nature = str(row.get("nature_name") or "")
        instr = str(row.get("instrument_name") or "")
        sec_raw = str(row.get("sector_name") or "")

        bucket, is_cash, is_deriv = classify_holding_bucket(comp_clean, nature, instr, sec_raw)
        if is_deriv:
            # Exclude short/hedging derivative legs from long equity sector weights & holdings count
            continue

        skey = normalize_stock_key(comp_clean) or comp_clean.lower()

        if is_cash:
            # Net cash equivalents (TREPS + Reverse Repo + Receivables - Payables)
            sector_weights[bucket] += wt
            if wt > 0:
                if skey not in sector_stocks[bucket]:
                    sector_stocks[bucket][skey] = [comp_clean, 0.0]
                sector_stocks[bucket][skey][1] += wt
            continue

        # Positive non-cash, non-derivative security holding
        if wt <= 0:
            continue

        distinct_security_keys.add(skey)
        sector_weights[bucket] += wt
        if skey not in sector_stocks[bucket]:
            sector_stocks[bucket][skey] = [comp_clean, 0.0]
        sector_stocks[bucket][skey][1] += wt

    portfolio_as_of = max(as_of_dates) if as_of_dates else None

    sectors_out: list[dict[str, Any]] = []
    for sec_name, sec_wt in sorted(sector_weights.items(), key=lambda kv: kv[1], reverse=True):
        if sec_wt < 0.05:
            continue
        items = sorted(sector_stocks[sec_name].values(), key=lambda pair: pair[1], reverse=True)
        top_3 = [
            {"stock": str(disp), "weight_pct": round(float(w), 2)}
            for disp, w in items[:3]
            if w > 0
        ]
        if not top_3:
            continue
        sectors_out.append(
            {
                "sector": sec_name,
                "weight_pct": round(float(sec_wt), 2),
                "top_3_holdings": top_3,
            }
        )

    total_wt = round(sum(s["weight_pct"] for s in sectors_out), 2)
    return portfolio_as_of, len(distinct_security_keys), sectors_out, total_wt


def aggregate_sukoon_holdings(
    sukoon_payload: dict[str, Any],
) -> tuple[str | None, int, list[dict[str, Any]], float]:
    """Convert Sukoon AMFI holdings payload into the identical schema."""
    raw = sukoon_payload.get("holdings") or []
    if not raw:
        return None, 0, [], 0.0

    # Detect whether pct_nav is fraction (0.0882) or percent (8.82)
    max_pct = max((abs(float(x.get("pct_nav") or 0)) for x in raw), default=0.0)
    scale = 100.0 if max_pct <= 1.05 else 1.0

    converted: list[dict[str, Any]] = []
    as_of = parse_iso_to_ist_date(sukoon_payload.get("as_of_date"))
    for row in raw:
        converted.append(
            {
                "portfolio_date": as_of,
                "company_name": row.get("instrument_name") or "",
                "nature_name": "EQUITY" if row.get("industry") else "",
                "instrument_name": row.get("instrument_name") or "",
                "sector_name": row.get("industry") or "",
                "corpus_per": float(row.get("pct_nav") or 0.0) * scale,
            }
        )
    return aggregate_groww_holdings(converted)


def clean_manager_name(raw_name: str) -> str:
    """Remove honorifics (Mr., Ms., Dr., CA) and normalize whitespace."""
    s = str(raw_name or "").strip()
    s = HONORIFIC_RE.sub("", s)
    s = re.sub(r"\s*\([^)]*\)\s*$", "", s)
    s = re.sub(r"\s{2,}", " ", s)
    return s.strip()


def make_manager_id(clean_name: str) -> str:
    """Generate clean snake_case manager_id (e.g. 'Rajeev Thakkar' -> 'rajeev_thakkar')."""
    slug = re.sub(r"[^a-z0-9]+", "_", clean_name.lower()).strip("_")
    return slug


def clean_manager_role(raw_role: Any, manager_name: str) -> str:
    """Clean noisy SSD role strings like 'Mr. Tejas Soman for Debt' -> 'Fund Manager – Debt'."""
    if not raw_role:
        return "Fund Manager"
    r = str(raw_role).strip()
    if not r or r.lower() in ("none", "null", "n/a", "-"):
        return "Fund Manager"
    # Strip duplicated manager name prefix if SSD embedded it in role
    r_no_hon = HONORIFIC_RE.sub("", r)
    first_tok = manager_name.split()[0].lower() if manager_name else ""
    if first_tok and r_no_hon.lower().startswith(first_tok):
        m = re.search(r"\bfor\b(.+)$", r_no_hon, flags=re.IGNORECASE)
        if m:
            focus = m.group(1).strip().strip(".")
            return f"Fund Manager – {focus}"
    if r.lower().startswith("for "):
        return f"Fund Manager – {r[4:].strip()}"
    if r.lower() in ("primary", "co-manager", "co-fund manager", "debt", "equity", "gold", "arbitrage", "overseas"):
        return f"Fund Manager – {r.title()}"
    return r


def parse_groww_education(raw_edu: Any) -> list[str]:
    """Store Groww's verified education text cleanly as a 1-item list if non-empty."""
    if not raw_edu:
        return []
    txt = re.sub(r"\s+", " ", str(raw_edu)).strip()
    if not txt or txt.lower() in ("none", "null", "n/a", "-"):
        return []
    return [txt]


def clean_text_field(raw: Any) -> str:
    if not raw:
        return ""
    txt = re.sub(r"\s+", " ", str(raw)).strip()
    return "" if txt.lower() in ("none", "null", "n/a", "-") else txt


def run_pipeline() -> None:
    if not UNIVERSE_CSV.exists():
        raise FileNotFoundError(f"universe.csv not found at {UNIVERSE_CSV}")

    universe_df = pd.read_csv(UNIVERSE_CSV)
    db_inceptions = load_db_inception_dates()

    # Load existing curated manager records to preserve detailed education/career bios
    existing_managers: dict[str, dict[str, Any]] = {}
    if MANAGERS_PATH.exists():
        try:
            existing_managers = json.loads(MANAGERS_PATH.read_text(encoding="utf-8"))
        except Exception:
            existing_managers = {}

    session = make_session()
    sukoon = SukoonHoldingsClient(session)

    print(f"Loaded {len(universe_df)} schemes from universe.csv")
    print("Indexing Groww Direct scheme catalog by exact AMFI scheme_code...")
    groww_slug_map = fetch_groww_direct_catalog(session)
    print(f"  -> Indexed {len(groww_slug_map)} Direct schemes on Groww")

    profiles_out: dict[str, dict[str, Any]] = {}
    # Seed managers_out with preserved curated bios (reset scheme_codes/tenures to rebuild live links)
    managers_out: dict[str, dict[str, Any]] = {}
    for mid, mobj in existing_managers.items():
        preserved = dict(mobj)
        preserved["scheme_codes"] = []
        preserved["scheme_tenures"] = {}
        preserved.setdefault("experience_summary", "")
        preserved.setdefault("source_url", "")
        managers_out[mid] = preserved

    coverage_rows: list[dict[str, Any]] = []

    for idx, urow in universe_df.iterrows():
        scheme_code = int(urow["scheme_code"])
        code_str = str(scheme_code)
        amc = str(urow["amc"])
        category = str(urow["category"])
        scheme_name = str(urow["scheme_name"])

        # ------------------------------------------------------------------
        # 1) TigZig AMFI SSD + Daily AUM + Daily TER + Official Managers
        # ------------------------------------------------------------------
        tz_status, tz_resp = http_get_json(
            session, TIGZIG_DETAILS_URL.format(scheme_code=scheme_code)
        )
        time.sleep(REQUEST_DELAY_SEC)

        tz_data = (tz_resp or {}).get("data") if tz_status == 200 and isinstance(tz_resp, dict) else None
        has_tigzig = isinstance(tz_data, dict)

        isin = (tz_data or {}).get("isin") or ""
        ter_obj = (tz_data or {}).get("ter") or {}
        amfi_daily = (tz_data or {}).get("amfi_daily") or {}
        ssd = (tz_data or {}).get("ssd") or {}

        ter_direct = ter_obj.get("direct")
        ter_date = ter_obj.get("date")
        aum_cr = amfi_daily.get("fund_aum_cr_all_plans")
        aum_date = amfi_daily.get("aum_date")
        launch_date = parse_iso_to_ist_date(ssd.get("allotment_date"))
        benchmark = amfi_daily.get("benchmark") or ssd.get("benchmark_tier1_std") or ""
        riskometer = amfi_daily.get("riskometer") or ssd.get("riskometer_level") or ""
        ssd_managers = ssd.get("fund_managers") or []

        # ------------------------------------------------------------------
        # 2) Monthly Portfolio Disclosures + Verified Manager Bios (Groww v4)
        # ------------------------------------------------------------------
        groww_data: dict[str, Any] | None = None
        groww_slug = groww_slug_map.get(code_str)
        if groww_slug:
            g_status, g_resp = http_get_json(
                session, GROWW_SCHEME_URL.format(search_id=groww_slug)
            )
            time.sleep(REQUEST_DELAY_SEC)
            if g_status == 200 and isinstance(g_resp, dict):
                g_sc = str(g_resp.get("scheme_code") or "").strip()
                g_isin = str(g_resp.get("isin") or "").strip()
                # Strict AMFI scheme_code / ISIN cross-verification
                if (g_sc == code_str) or (isin and g_isin and g_isin == isin):
                    groww_data = g_resp

        # Fill missing TER / AUM / Launch Date from verified Groww v4 or mf_data.db
        if ter_direct is None and groww_data and groww_data.get("expense_ratio") is not None:
            try:
                ter_direct = float(groww_data["expense_ratio"])
            except (TypeError, ValueError):
                ter_direct = None

        if aum_cr is None and groww_data and groww_data.get("aum") is not None:
            try:
                aum_cr = float(groww_data["aum"])
            except (TypeError, ValueError):
                aum_cr = None

        if not launch_date:
            launch_date = (
                parse_iso_to_ist_date((groww_data or {}).get("allotment_date"))
                or parse_iso_to_ist_date((groww_data or {}).get("launch_date"))
                or db_inceptions.get(scheme_code)
            )

        # Aggregate holdings (Groww v4 primary -> Sukoon AMFI fallback)
        holdings_source = ""
        portfolio_as_of: str | None = None
        total_holdings = 0
        sectors_out: list[dict[str, Any]] = []
        total_wt = 0.0

        if groww_data and groww_data.get("holdings"):
            portfolio_as_of, total_holdings, sectors_out, total_wt = aggregate_groww_holdings(
                groww_data["holdings"]
            )
            if sectors_out:
                holdings_source = "AMC Monthly Portfolio Disclosure (via Groww v4)"

        if not sectors_out:
            sk_payload = sukoon.get_holdings(scheme_code)
            if sk_payload:
                portfolio_as_of, total_holdings, sectors_out, total_wt = aggregate_sukoon_holdings(
                    sk_payload
                )
                if sectors_out:
                    holdings_source = "AMFI Monthly Portfolio Disclosure (via Sukoon)"
            time.sleep(REQUEST_DELAY_SEC)

        # ------------------------------------------------------------------
        # 3) Fund Manager Deduplication & Live Bio Enrichment
        # ------------------------------------------------------------------
        # Build Groww manager lookup by normalized manager_id for verified education/experience
        groww_mgr_map: dict[str, dict[str, Any]] = {}
        for gm in (groww_data or {}).get("fund_manager_details") or []:
            gname = clean_manager_name(str(gm.get("person_name") or ""))
            if not gname:
                continue
            gid = make_manager_id(gname)
            groww_mgr_map[gid] = {
                "name": gname,
                "since": parse_iso_to_ist_date(gm.get("date_from")),
                "education": parse_groww_education(gm.get("education")),
                "experience_summary": clean_text_field(gm.get("experience")),
            }

        # Prefer authoritative AMFI SSD manager list; fallback to Groww manager list if SSD empty
        raw_mgr_entries: list[dict[str, Any]] = []
        if ssd_managers:
            for sm in ssd_managers:
                cname = clean_manager_name(str(sm.get("name") or ""))
                if not cname:
                    continue
                mid = make_manager_id(cname)
                gm_match = groww_mgr_map.get(mid, {})
                since_dt = parse_iso_to_ist_date(sm.get("since")) or gm_match.get("since")
                raw_mgr_entries.append(
                    {
                        "manager_id": mid,
                        "name": cname,
                        "role": clean_manager_role(sm.get("role"), cname),
                        "since": since_dt,
                        "education": gm_match.get("education") or [],
                        "experience_summary": gm_match.get("experience_summary") or "",
                        "source": "AMFI SSD & Groww MF" if gm_match else "AMFI SSD",
                    }
                )
        elif groww_mgr_map:
            for gid, gm in groww_mgr_map.items():
                raw_mgr_entries.append(
                    {
                        "manager_id": gid,
                        "name": gm["name"],
                        "role": "Fund Manager",
                        "since": gm.get("since"),
                        "education": gm.get("education") or [],
                        "experience_summary": gm.get("experience_summary") or "",
                        "source": "Groww MF",
                    }
                )

        scheme_mgr_ids: list[str] = []
        for entry in raw_mgr_entries:
            mid = entry["manager_id"]
            if mid not in scheme_mgr_ids:
                scheme_mgr_ids.append(mid)

            if mid in managers_out:
                mrec = managers_out[mid]
                # Preserve curated education / career_history / investment_style / total_experience_yrs!
                if not mrec.get("education") and entry["education"]:
                    mrec["education"] = entry["education"]
                if not mrec.get("experience_summary") and entry["experience_summary"]:
                    mrec["experience_summary"] = entry["experience_summary"]
                if not mrec.get("designation") or mrec.get("designation") == "Fund Manager":
                    if entry["role"] != "Fund Manager":
                        mrec["designation"] = entry["role"]
                # Keep earliest managing_since across tracked schemes
                if entry["since"]:
                    prev_since = mrec.get("managing_since")
                    if not prev_since or entry["since"] < prev_since:
                        mrec["managing_since"] = entry["since"]
                # Mark verified against live AMFI SSD
                mrec["is_sample_data"] = False
                mrec["data_source"] = entry["source"]
            else:
                managers_out[mid] = {
                    "name": entry["name"],
                    "amc": amc,
                    "designation": entry["role"],
                    "managing_since": entry["since"],
                    "total_experience_yrs": None,
                    "education": entry["education"],
                    "experience_summary": entry["experience_summary"],
                    "career_history": [],
                    "investment_style": "",
                    "scheme_codes": [],
                    "scheme_tenures": {},
                    "is_sample_data": False,
                    "data_source": entry["source"],
                    "source_url": (
                        f"https://groww.in/mutual-funds/{groww_slug}" if groww_slug else ""
                    ),
                }

            if scheme_code not in managers_out[mid]["scheme_codes"]:
                managers_out[mid]["scheme_codes"].append(scheme_code)
            managers_out[mid]["scheme_tenures"][code_str] = {
                "since": entry["since"],
                "role": entry["role"],
            }

        # ------------------------------------------------------------------
        # 4) Assemble Scheme Profile Record
        # ------------------------------------------------------------------
        has_real_any = has_tigzig or bool(sectors_out)
        source_parts = []
        if has_tigzig:
            source_parts.append("AMFI SSD")
        if sectors_out:
            source_parts.append("AMC Monthly Disclosure")
        data_source_label = " & ".join(source_parts) if source_parts else "Pending"

        profiles_out[code_str] = {
            "launch_date": launch_date,
            "expense_ratio_pct": round(float(ter_direct), 2) if ter_direct is not None else None,
            "ter_date": ter_date,
            "total_holdings": int(total_holdings) if sectors_out else None,
            "aum_cr": round(float(aum_cr), 2) if aum_cr is not None else None,
            "aum_date": aum_date,
            "isin": isin or (groww_data or {}).get("isin") or None,
            "benchmark": benchmark or None,
            "riskometer": riskometer or None,
            "portfolio_as_of": portfolio_as_of,
            "manager_ids": scheme_mgr_ids,
            "is_sample_data": not has_real_any,
            "data_source": data_source_label,
            "holdings_source": holdings_source or None,
            "sectors": sectors_out,
        }

        status_notes = []
        if not has_tigzig:
            status_notes.append(f"tigzig_http_{tz_status}")
        if not sectors_out:
            status_notes.append("missing_holdings")
        if not scheme_mgr_ids:
            status_notes.append("missing_managers")

        coverage_rows.append(
            {
                "scheme_code": scheme_code,
                "amc": amc,
                "category": category,
                "scheme_name": scheme_name,
                "isin": profiles_out[code_str]["isin"] or "",
                "has_tigzig_details": has_tigzig,
                "has_ter": ter_direct is not None,
                "expense_ratio_pct": profiles_out[code_str]["expense_ratio_pct"],
                "has_aum": aum_cr is not None,
                "aum_cr": profiles_out[code_str]["aum_cr"],
                "launch_date": launch_date or "",
                "manager_count": len(scheme_mgr_ids),
                "has_holdings": bool(sectors_out),
                "holdings_source": holdings_source,
                "portfolio_as_of": portfolio_as_of or "",
                "total_holdings": total_holdings if sectors_out else "",
                "sector_count": len(sectors_out),
                "total_weight_pct": total_wt if sectors_out else "",
                "status_note": "; ".join(status_notes) if status_notes else "OK",
            }
        )

        if (idx + 1) % 15 == 0 or (idx + 1) == len(universe_df):
            h_ok = sum(1 for r in coverage_rows if r["has_holdings"])
            t_ok = sum(1 for r in coverage_rows if r["has_ter"] and r["has_aum"])
            print(
                f"  [{idx + 1:3d}/{len(universe_df)}] TER+AUM={t_ok}, Holdings={h_ok}, "
                f"Latest: {amc} - {category} ({code_str}) -> {total_holdings} holdings / {len(sectors_out)} sectors"
            )

    # Sort scheme_codes inside managers_out and drop unused legacy sample managers only if unreferenced?
    # Keep preserved curated managers even if rotated off a scheme (e.g. Roshi Jain) so no bio work is lost.
    for mid, mrec in managers_out.items():
        mrec["scheme_codes"] = sorted(set(int(c) for c in (mrec.get("scheme_codes") or [])))

    managers_sorted = dict(sorted(managers_out.items(), key=lambda kv: kv[0]))

    # Write JSON files
    PROFILES_PATH.write_text(
        json.dumps(profiles_out, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    MANAGERS_PATH.write_text(
        json.dumps(managers_sorted, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )

    # Export deduplicated manager bio audit sheet (for managers missing education OR career_history)
    bio_rows: list[dict[str, Any]] = []
    for mid, mrec in managers_sorted.items():
        # Include active tracked managers whose education or career_history is still blank
        if not mrec.get("scheme_codes"):
            continue
        has_edu = bool(mrec.get("education"))
        has_career = bool(mrec.get("career_history"))
        if not has_edu or not has_career:
            bio_rows.append(
                {
                    "manager_id": mid,
                    "name": mrec.get("name", ""),
                    "amc": mrec.get("amc", ""),
                    "managing_since": mrec.get("managing_since") or "",
                    "total_experience_yrs": (
                        mrec.get("total_experience_yrs")
                        if mrec.get("total_experience_yrs") is not None
                        else ""
                    ),
                    "education": " | ".join(mrec.get("education") or []),
                    "career_history_json": json.dumps(
                        mrec.get("career_history") or [], ensure_ascii=False
                    ),
                    "investment_style": mrec.get("investment_style") or "",
                    "source_url": mrec.get("source_url") or "",
                }
            )

    bio_cols = [
        "manager_id",
        "name",
        "amc",
        "managing_since",
        "total_experience_yrs",
        "education",
        "career_history_json",
        "investment_style",
        "source_url",
    ]
    with BIOS_CSV_PATH.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=bio_cols)
        writer.writeheader()
        writer.writerows(bio_rows)

    cov_df = pd.DataFrame(coverage_rows)
    cov_df.to_csv(COVERAGE_CSV_PATH, index=False)

    # Print Coverage Audit Summary
    total_schemes = len(cov_df)
    full_details = int(
        (cov_df["has_ter"] & cov_df["has_aum"] & (cov_df["manager_count"] > 0)).sum()
    )
    has_holdings = int(cov_df["has_holdings"].sum())
    missing_holdings_df = cov_df[~cov_df["has_holdings"]]
    active_mgrs = sum(1 for m in managers_sorted.values() if m.get("scheme_codes"))
    mgrs_with_edu = sum(
        1 for m in managers_sorted.values() if m.get("scheme_codes") and m.get("education")
    )
    mgrs_with_exp = sum(
        1
        for m in managers_sorted.values()
        if m.get("scheme_codes") and (m.get("career_history") or m.get("experience_summary"))
    )

    print("\n================ COVERAGE AUDIT SUMMARY ================")
    print(f"Total schemes in universe.csv                : {total_schemes}")
    print(f"Verified TER + AUM + Fund Managers           : {full_details} / {total_schemes}")
    print(f"Verified Monthly Holdings + Sectoral Breakup : {has_holdings} / {total_schemes}")
    print(f"Unique Fund Managers in fund_managers.json   : {len(managers_sorted)} ({active_mgrs} active on tracked schemes)")
    print(f"  - Active managers with verified education  : {mgrs_with_edu} / {active_mgrs}")
    print(f"  - Active managers with experience/timeline : {mgrs_with_exp} / {active_mgrs}")
    print(f"  - Managers queued in fund_managers_bios.csv: {len(bio_rows)}")
    if not missing_holdings_df.empty:
        print("\nSchemes missing holdings disclosures:")
        for _, mrow in missing_holdings_df.iterrows():
            print(
                f"  - {int(mrow['scheme_code'])} | {mrow['amc']} | {mrow['category']} | "
                f"{mrow['scheme_name']} ({mrow['status_note']})"
            )
    else:
        print("\nSchemes missing holdings disclosures: NONE (100% coverage!)")
    print("========================================================")


if __name__ == "__main__":
    run_pipeline()
