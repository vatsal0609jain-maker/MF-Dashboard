"""
Merge curated Fund Manager bio updates from `fund_managers_bios.csv` back into
`fund_managers.json` cleanly without overwriting existing verified fields unless
a non-empty value is supplied in the CSV.

Usage:
    python3 sync_manager_bios.py
"""

from __future__ import annotations

import csv
import json
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parent
MANAGERS_PATH = BASE_DIR / "fund_managers.json"
BIOS_CSV_PATH = BASE_DIR / "fund_managers_bios.csv"


def _parse_education(raw: str) -> list[str]:
    if not raw or not raw.strip():
        return []
    parts = [p.strip() for p in raw.split("|") if p.strip()]
    return parts


def _parse_career_history(raw: str) -> list[dict[str, str]]:
    if not raw or not raw.strip():
        return []
    try:
        parsed = json.loads(raw)
        if isinstance(parsed, list):
            clean_items: list[dict[str, str]] = []
            for item in parsed:
                if isinstance(item, dict) and (item.get("organization") or item.get("role")):
                    clean_items.append(
                        {
                            "period": str(item.get("period", "")).strip(),
                            "organization": str(item.get("organization", "")).strip(),
                            "role": str(item.get("role", "")).strip(),
                        }
                    )
            return clean_items
    except json.JSONDecodeError as exc:
        print(f"  [WARN] Invalid career_history_json skipped: {exc}")
    return []


def sync_bios() -> None:
    if not MANAGERS_PATH.exists():
        raise FileNotFoundError(f"fund_managers.json not found at {MANAGERS_PATH}")
    if not BIOS_CSV_PATH.exists():
        raise FileNotFoundError(f"fund_managers_bios.csv not found at {BIOS_CSV_PATH}")

    managers: dict[str, dict[str, Any]] = json.loads(MANAGERS_PATH.read_text(encoding="utf-8"))
    updated_count = 0

    with BIOS_CSV_PATH.open("r", encoding="utf-8", newline="") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            mid = (row.get("manager_id") or "").strip()
            if not mid:
                continue

            if mid not in managers:
                managers[mid] = {
                    "name": (row.get("name") or "").strip(),
                    "amc": (row.get("amc") or "").strip(),
                    "designation": "Fund Manager",
                    "managing_since": (row.get("managing_since") or "").strip() or None,
                    "total_experience_yrs": None,
                    "education": [],
                    "experience_summary": "",
                    "career_history": [],
                    "investment_style": "",
                    "scheme_codes": [],
                    "scheme_tenures": {},
                    "is_sample_data": False,
                }

            rec = managers[mid]
            changed = False

            exp_raw = (row.get("total_experience_yrs") or "").strip()
            if exp_raw:
                try:
                    exp_val = int(float(exp_raw))
                    if rec.get("total_experience_yrs") != exp_val:
                        rec["total_experience_yrs"] = exp_val
                        changed = True
                except ValueError:
                    pass

            edu_list = _parse_education(row.get("education") or "")
            if edu_list and rec.get("education") != edu_list:
                rec["education"] = edu_list
                changed = True

            career_list = _parse_career_history(row.get("career_history_json") or "")
            if career_list and rec.get("career_history") != career_list:
                rec["career_history"] = career_list
                changed = True

            style = (row.get("investment_style") or "").strip()
            if style and rec.get("investment_style") != style:
                rec["investment_style"] = style
                changed = True

            src = (row.get("source_url") or "").strip()
            if src and rec.get("source_url") != src:
                rec["source_url"] = src
                changed = True

            since = (row.get("managing_since") or "").strip()
            if since and not rec.get("managing_since"):
                rec["managing_since"] = since
                changed = True

            if changed:
                rec["is_sample_data"] = False
                updated_count += 1

    MANAGERS_PATH.write_text(
        json.dumps(dict(sorted(managers.items())), indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    print(f"Synced {updated_count} manager record(s) from {BIOS_CSV_PATH.name} into {MANAGERS_PATH.name}.")


if __name__ == "__main__":
    sync_bios()
