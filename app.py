#!/usr/bin/env python3
"""
Indian Equity Mutual Fund Analytics & Ranking Dashboard (Streamlit).

Modern wealth-management UI: Category Screener first, reactive Fund House Matrix,
side-by-side comparator, and monthly factsheet manager powered by MFapi.in +
SQLite (`mf_data.db`). All quantitative logic lives in `compute_metrics.py`
and `fetch_data.py`; this module is presentation only.
"""

from __future__ import annotations

import html
import io
import sqlite3
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

import compute_metrics as cm
import fetch_data as fd

# ---------------------------------------------------------------------------
# Page Config & Constants
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="MF Analytics | Indian Equity Fund Rankings",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="expanded",
)

APP_DIR = Path(__file__).resolve().parent
DB_PATH = APP_DIR / "mf_data.db"
FACTSHEET_PATH = APP_DIR / "monthly_factsheet.csv"

CATEGORY_ORDER = list(cm.CATEGORY_ORDER)
AMC_ORDER = [a.name for a in fd.TARGET_AMCS]
TIER_ORDER = ["Outperformer", "Core", "Laggard", "New (<3Y)"]
DEFAULT_CATEGORY = "Flexi Cap Fund"
FACTSHEET_COLS = [
    "scheme_code",
    "amc",
    "scheme_name",
    "aum_cr",
    "ter_pct",
    "internal_tag",
    "analyst_notes",
]

# Wealth palette
CANVAS = "#E9EFF6"
CARD = "#FFFFFF"
BORDER = "#CBD5E1"
TEXT = "#0F172A"
BODY = "#334155"
MUTED = "#475569"
ACCENT = "#0F4C81"
TEAL = "#0D9488"
CHART_COLORS = [ACCENT, TEAL, "#D97706", "#7C3AED"]
CHART_FONT = "Inter, -apple-system, 'Segoe UI', Roboto, sans-serif"

TIER_STYLES = {
    "Outperformer": "background-color: #ECFDF5; color: #047857; font-weight: 600;",
    "Core": "background-color: #EFF6FF; color: #0F4C81; font-weight: 500;",
    "Laggard": "background-color: #FEF2F2; color: #B91C1C; font-weight: 600;",
    "New (<3Y)": "background-color: #F1F5F9; color: #64748B;",
}

# ---------------------------------------------------------------------------
# Global Styling
# ---------------------------------------------------------------------------

CUSTOM_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

.stApp {
    background-color: #E9EFF6;
    font-family: 'Inter', -apple-system, 'Segoe UI', Roboto, sans-serif;
    color: #0F172A;
}

/* Keep content clear of Streamlit's fixed top header bar */
.block-container {
    padding-top: 4.35rem !important;
    padding-bottom: 2.75rem;
    padding-left: 2rem;
    padding-right: 2rem;
    max-width: 1440px;
}
header[data-testid="stHeader"] {
    background: rgba(233, 239, 246, 0.92);
    backdrop-filter: blur(8px);
    border-bottom: 1px solid #CBD5E1;
}

/* Hide raw dataframe hover toolbars for a cleaner table surface */
[data-testid="stElementToolbar"] { display: none !important; }

/* Main area captions & inline code: high contrast, no pale-green pills */
[data-testid="stMain"] [data-testid="stCaptionContainer"],
[data-testid="stMain"] .stCaption { color: #475569 !important; }
[data-testid="stMain"] code {
    color: #0F172A !important;
    background: #F1F5F9 !important;
    border: 1px solid #CBD5E1;
    border-radius: 4px;
    padding: 0.05rem 0.35rem;
    font-size: 0.85em;
}

/* Expander elevated card polish */
[data-testid="stExpander"] {
    background: #FFFFFF;
    border: 1px solid #CBD5E1 !important;
    border-radius: 12px !important;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
}

/* Multiselect tags (comparison picker): soft indigo chips instead of dark pills */
span[data-baseweb="tag"] {
    background-color: #EFF6FF !important;
    border: 1px solid #BFDBFE !important;
    border-radius: 6px !important;
}
span[data-baseweb="tag"] span { color: #0F4C81 !important; font-weight: 500; }
span[data-baseweb="tag"] svg { fill: #0F4C81 !important; }

/* ---------- Compact Deep-Navy Header Banner ---------- */
.app-banner {
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 1rem;
    background: linear-gradient(135deg, #0F172A 0%, #1E3A5F 100%);
    border: 1px solid #1E293B;
    border-radius: 14px;
    padding: 1.2rem 1.65rem;
    margin-bottom: 1.15rem;
    box-shadow: 0 6px 18px rgba(15, 23, 42, 0.14);
}
.app-eyebrow {
    font-size: 0.7rem;
    font-weight: 700;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    color: #38BDF8;
    margin-bottom: 0.3rem;
}
.app-title {
    font-size: 1.7rem;
    font-weight: 800;
    color: #FFFFFF;
    letter-spacing: -0.025em;
    line-height: 1.22;
    margin: 0;
}
.app-subtitle {
    font-size: 0.9rem;
    color: #CBD5E1;
    margin-top: 0.35rem;
    line-height: 1.45;
}
.header-chip {
    display: inline-flex;
    align-items: center;
    gap: 0.5rem;
    background: rgba(255, 255, 255, 0.10);
    border: 1px solid rgba(255, 255, 255, 0.22);
    border-radius: 999px;
    padding: 0.45rem 0.95rem;
    font-size: 0.8rem;
    font-weight: 600;
    color: #F8FAFC;
    white-space: nowrap;
}
.dot { width: 8px; height: 8px; border-radius: 50%; display: inline-block; flex-shrink: 0; }
.dot-green { background: #10B981; }
.dot-amber { background: #F59E0B; }

/* ---------- KPI cards ---------- */
.kpi-card {
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 12px;
    padding: 1rem 1.25rem;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
    position: relative;
    overflow: hidden;
}
.kpi-card::before {
    content: "";
    position: absolute;
    left: 0; top: 0; bottom: 0;
    width: 4px;
    background: linear-gradient(180deg, #0F4C81 0%, #0D9488 100%);
}
.kpi-label {
    font-size: 0.72rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    color: #475569;
}
.kpi-value {
    font-size: 1.65rem;
    font-weight: 800;
    color: #0F172A;
    letter-spacing: -0.02em;
    margin-top: 0.3rem;
    line-height: 1.15;
}
.kpi-sub { font-size: 0.78rem; color: #475569; margin-top: 0.3rem; }

/* ---------- Filter bar ---------- */
.st-key-filter_bar {
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 12px;
    padding: 0.9rem 1.2rem 1rem 1.2rem;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
    margin-top: 1.05rem;
    margin-bottom: 1.05rem;
}
.filter-label {
    font-size: 0.7rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.07em;
    color: #475569;
    margin-bottom: 0.35rem;
}

/* ---------- Card containers ---------- */
[class*="st-key-card_"] {
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 14px;
    padding: 1.2rem 1.35rem 1.15rem 1.35rem;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
    margin-bottom: 1.1rem;
}
.card-title {
    font-size: 1.04rem;
    font-weight: 700;
    color: #0F172A;
    letter-spacing: -0.01em;
    margin: 0 0 0.2rem 0;
}
.card-sub {
    font-size: 0.85rem;
    color: #475569;
    margin-bottom: 0.85rem;
    line-height: 1.45;
}
.section-title {
    font-size: 1.25rem;
    font-weight: 800;
    color: #0F172A;
    letter-spacing: -0.02em;
    line-height: 1.35;
    margin: 0.15rem 0 0.2rem 0;
    padding-top: 0.15rem;
    overflow: visible;
}
.section-sub {
    font-size: 0.88rem;
    color: #475569;
    margin-bottom: 0.95rem;
    line-height: 1.45;
}

/* ---------- Tabs (crisp white segmented bar; generous top clearance in panels) ---------- */
.stTabs [data-baseweb="tab-list"] {
    gap: 0.25rem;
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 12px;
    padding: 0.35rem;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
}
.stTabs [data-baseweb="tab"] {
    height: 2.45rem;
    padding: 0 1.15rem;
    border-radius: 8px;
    background: transparent;
    color: #475569;
    font-weight: 600;
    font-size: 0.88rem;
}
.stTabs [data-baseweb="tab"]:hover { color: #0F172A; background: #F1F5F9; }
.stTabs [aria-selected="true"] {
    background: #EFF6FF !important;
    color: #0F4C81 !important;
}
.stTabs [data-baseweb="tab-highlight"],
.stTabs [data-baseweb="tab-border"] { display: none !important; }
.stTabs [data-baseweb="tab-panel"] {
    padding-top: 1.25rem !important;
    overflow: visible !important;
}

/* ---------- Fund House Matrix (responsive, zero right-edge clipping) ---------- */
.matrix-wrapper {
    width: 100%;
    overflow-x: auto;
    border: 1px solid #CBD5E1;
    border-radius: 10px;
    background: #FFFFFF;
}
.matrix-table {
    width: 100%;
    table-layout: fixed;
    border-collapse: separate;
    border-spacing: 0;
    font-size: 0.85rem;
}
.matrix-table th {
    background: #F8FAFC;
    color: #334155;
    font-size: 0.71rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.05em;
    padding: 0.7rem 0.35rem;
    text-align: center;
    border-bottom: 1px solid #CBD5E1;
    white-space: normal;
    line-height: 1.25;
}
.matrix-table th:first-child { text-align: left; padding-left: 0.85rem; }
.matrix-table td {
    padding: 0.45rem 0.28rem;
    text-align: center;
    border-bottom: 1px solid #E2E8F0;
    vertical-align: middle;
}
.matrix-table tr:last-child td { border-bottom: none; }
.matrix-amc {
    text-align: left !important;
    padding-left: 0.85rem !important;
    padding-right: 0.5rem !important;
    white-space: normal;
    word-wrap: break-word;
}
.amc-name { font-weight: 700; color: #0F172A; font-size: 0.88rem; line-height: 1.25; }
.amc-meta { font-size: 0.71rem; color: #475569; margin-top: 0.15rem; line-height: 1.25; }
.matrix-scheme-cell {
    text-align: left !important;
    padding-left: 0.65rem !important;
    padding-right: 0.65rem !important;
    color: #0F172A;
    font-weight: 600;
    font-size: 0.86rem;
    line-height: 1.3;
    white-space: normal;
    word-wrap: break-word;
}
.mx-cell {
    border-radius: 8px;
    padding: 0.45rem 0.22rem;
    width: 100%;
    min-width: 0;
    box-sizing: border-box;
    line-height: 1.2;
}
.mx-main { font-size: 0.94rem; font-weight: 700; font-variant-numeric: tabular-nums; }
.mx-badge {
    display: inline-block;
    margin-top: 0.25rem;
    font-size: 0.66rem;
    font-weight: 600;
    padding: 0.1rem 0.45rem;
    border-radius: 999px;
    white-space: nowrap;
}
.mx-green { background: #ECFDF5; color: #047857; }
.mx-green .mx-badge { background: #D1FAE5; color: #065F46; }
.mx-amber { background: #FFFBEB; color: #B45309; }
.mx-amber .mx-badge { background: #FEF3C7; color: #92400E; }
.mx-red { background: #FEF2F2; color: #B91C1C; }
.mx-red .mx-badge { background: #FEE2E2; color: #991B1B; }
.mx-grey { background: #F8FAFC; color: #64748B; }
.mx-grey .mx-main { font-weight: 600; font-size: 0.86rem; }
.mx-grey .mx-badge { background: #E2E8F0; color: #475569; }

.rank-pill {
    display: inline-block;
    padding: 0.2rem 0.65rem;
    border-radius: 999px;
    background: #F1F5F9;
    color: #0F172A;
    font-weight: 700;
    font-size: 0.8rem;
    font-variant-numeric: tabular-nums;
}
.tier-pill {
    display: inline-block;
    padding: 0.22rem 0.65rem;
    border-radius: 999px;
    font-size: 0.74rem;
    font-weight: 600;
    white-space: nowrap;
}
.tier-out { background: #ECFDF5; color: #047857; }
.tier-core { background: #EFF6FF; color: #0F4C81; }
.tier-lag { background: #FEF2F2; color: #B91C1C; }
.tier-new { background: #F1F5F9; color: #475569; }

.legend-bar {
    display: flex;
    flex-wrap: wrap;
    gap: 0.9rem;
    align-items: center;
    font-size: 0.78rem;
    color: #334155;
    margin: 0.25rem 0 0 0;
}
.legend-pill { display: inline-flex; align-items: center; gap: 0.35rem; white-space: nowrap; }
.legend-dot { width: 11px; height: 11px; border-radius: 3px; display: inline-block; }

/* ---------- Methodology ---------- */
.method-card {
    background: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-radius: 12px;
    padding: 1rem 1.1rem;
    height: 100%;
}
.method-weight { font-size: 1.55rem; font-weight: 800; color: #0F4C81; letter-spacing: -0.02em; }
.method-title { font-size: 0.94rem; font-weight: 700; color: #0F172A; margin: 0.25rem 0 0.35rem 0; }
.method-desc { font-size: 0.83rem; color: #334155; line-height: 1.5; }
.method-heading { font-size: 0.98rem; font-weight: 700; color: #0F172A; margin: 1.25rem 0 0.65rem 0; }
.formula-box {
    background: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-left: 4px solid #0F4C81;
    border-radius: 10px;
    padding: 0.8rem 1rem;
    margin-bottom: 0.7rem;
}
.formula-label { font-size: 0.79rem; font-weight: 700; color: #0F172A; margin-bottom: 0.3rem; }
.formula {
    font-family: 'JetBrains Mono', 'SFMono-Regular', Menlo, Consolas, monospace;
    font-size: 0.84rem;
    color: #0F172A;
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 0.45rem 0.65rem;
    overflow-x: auto;
    white-space: nowrap;
}
.formula-note { font-size: 0.79rem; color: #334155; margin-top: 0.4rem; line-height: 1.45; }
.gov-list { margin: 0; padding-left: 1.1rem; color: #334155; font-size: 0.86rem; line-height: 1.65; }
.gov-list li { margin-bottom: 0.4rem; }
.gov-list strong { color: #0F172A; }
.gov-list a { color: #0F4C81; font-weight: 600; text-decoration: none; }

/* ---------- Dark-Navy Sidebar ---------- */
section[data-testid="stSidebar"] .block-container { padding-top: 2rem !important; }
section[data-testid="stSidebar"] [data-testid="stCaptionContainer"],
section[data-testid="stSidebar"] .stCaption { color: #94A3B8 !important; }
.sb-brand { font-size: 1.15rem; font-weight: 800; color: #FFFFFF; letter-spacing: -0.02em; }
.sb-tag { font-size: 0.78rem; color: #94A3B8; margin-top: 0.15rem; margin-bottom: 1.2rem; }
.sb-section {
    font-size: 0.69rem;
    font-weight: 700;
    letter-spacing: 0.1em;
    text-transform: uppercase;
    color: #94A3B8;
    margin: 0.5rem 0 0.6rem 0;
}
.fresh-card {
    background: #1E293B;
    border: 1px solid #334155;
    border-radius: 12px;
    padding: 0.9rem 1rem;
    font-size: 0.82rem;
    color: #E2E8F0;
}
.fresh-row { display: flex; justify-content: space-between; padding: 0.22rem 0; gap: 0.5rem; }
.fresh-row span:first-child { color: #94A3B8; }
.fresh-row span:last-child { color: #F8FAFC; font-weight: 600; text-align: right; }
.fresh-status {
    display: flex; align-items: center; gap: 0.45rem;
    font-weight: 700; color: #F8FAFC; margin-bottom: 0.45rem;
}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Formatting Helpers
# ---------------------------------------------------------------------------

def fmt_pct(val: Any) -> str:
    if val is None or pd.isna(val):
        return "—"
    return f"{float(val):.2f}%"


def fmt_ratio(val: Any) -> str:
    if val is None or pd.isna(val):
        return "—"
    return f"{float(val):.2f}"


def fmt_score(val: Any) -> str:
    if val is None or pd.isna(val):
        return "—"
    return f"{float(val):.1f}"


def fmt_rank(val: Any) -> str:
    if val is None or pd.isna(val):
        return "—"
    return f"{int(val)}"


def fmt_aum(val: Any) -> str:
    if val is None or pd.isna(val):
        return "—"
    return f"₹{float(val):,.0f} Cr"


def fmt_nav(val: Any) -> str:
    if val is None or pd.isna(val):
        return "—"
    return f"₹{float(val):,.2f}"


def fmt_text(val: Any) -> str:
    if val is None or pd.isna(val):
        return "—"
    s = str(val).strip()
    return s if s else "—"


def fmt_date(iso_str: Any) -> str:
    try:
        return datetime.strptime(str(iso_str)[:10], "%Y-%m-%d").strftime("%d %b %Y")
    except ValueError:
        return fmt_text(iso_str)


def clean_scheme_label(name: str) -> str:
    """Trim redundant '- Direct Plan - Growth' suffixes (every scheme is Direct-Growth)."""
    cleaned = str(name)
    for suffix in (
        " - Direct Plan - Growth Option",
        " -Direct Plan - Growth Option",
        " - Direct Plan - Growth",
        " (erstwhile Bluechip Fund)",
    ):
        cleaned = cleaned.replace(suffix, "")
    return cleaned.strip()


def section_header(title: str, subtitle: str) -> None:
    st.markdown(
        f'<div class="section-title">{html.escape(title)}</div>'
        f'<div class="section-sub">{subtitle}</div>',
        unsafe_allow_html=True,
    )


def card_header(title: str, subtitle: str = "") -> None:
    sub_html = f'<div class="card-sub">{subtitle}</div>' if subtitle else ""
    st.markdown(f'<div class="card-title">{html.escape(title)}</div>{sub_html}', unsafe_allow_html=True)


def table_height(n_rows: int, max_height: int = 720) -> int:
    return int(min(max(n_rows * 35 + 40, 140), max_height))


# ---------------------------------------------------------------------------
# Cached Data Loading, Dynamic Metrics & Unified Filtering
# ---------------------------------------------------------------------------

def _file_mtime(path: Path) -> float:
    return path.stat().st_mtime if path.exists() else 0.0


@st.cache_data(show_spinner=False)
def load_database(db_mtime: float) -> dict[str, pd.DataFrame]:
    """Load all 5 SQLite tables from mf_data.db (cached by file mtime)."""
    _ = db_mtime
    conn = sqlite3.connect(DB_PATH)
    try:
        schemes = pd.read_sql_query("SELECT * FROM schemes ORDER BY scheme_code", conn)
        nav_history = pd.read_sql_query(
            "SELECT scheme_code, nav_date, nav FROM nav_history ORDER BY scheme_code, nav_date",
            conn,
        )
        fund_metrics = pd.read_sql_query("SELECT * FROM fund_metrics", conn)
        calendar_returns = pd.read_sql_query("SELECT * FROM calendar_returns", conn)
        tables = {
            r[0]
            for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
        }
        if "calculation_audit" in tables:
            calculation_audit = pd.read_sql_query("SELECT * FROM calculation_audit", conn)
        else:
            calculation_audit = pd.DataFrame()
    finally:
        conn.close()

    nav_history["nav_date"] = pd.to_datetime(nav_history["nav_date"])
    nav_history["nav"] = nav_history["nav"].astype(float)
    if calculation_audit.empty and not schemes.empty:
        _, _, _, calculation_audit = cm.compute_all_metrics_with_audit(schemes, nav_history)

    return {
        "schemes": schemes,
        "nav_history": nav_history,
        "fund_metrics": fund_metrics,
        "calendar_returns": calendar_returns,
        "calculation_audit": calculation_audit,
    }


@st.cache_data(show_spinner=False)
def load_factsheet_from_disk(csv_mtime: float) -> pd.DataFrame:
    _ = csv_mtime
    if not FACTSHEET_PATH.exists():
        return pd.DataFrame(columns=FACTSHEET_COLS)
    return normalize_factsheet_df(pd.read_csv(FACTSHEET_PATH))


def normalize_factsheet_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    for col in FACTSHEET_COLS:
        if col not in out.columns:
            out[col] = np.nan
    out = out[FACTSHEET_COLS].copy()
    out["scheme_code"] = pd.to_numeric(out["scheme_code"], errors="coerce")
    out = out.dropna(subset=["scheme_code"]).copy()
    out["scheme_code"] = out["scheme_code"].astype(int)
    out["aum_cr"] = pd.to_numeric(out["aum_cr"], errors="coerce")
    out["ter_pct"] = pd.to_numeric(out["ter_pct"], errors="coerce")
    for text_col in ("amc", "scheme_name", "internal_tag", "analyst_notes"):
        out[text_col] = (
            out[text_col]
            .astype("object")
            .fillna("")
            .astype(str)
            .str.strip()
            .replace({"nan": "", "None": ""})
        )
    return out.drop_duplicates(subset=["scheme_code"], keep="last").reset_index(drop=True)


@st.cache_data(show_spinner=False)
def get_dynamic_metrics(rf_rate: float, db_mtime: float) -> pd.DataFrame:
    """
    Return fund_metrics adjusted for the active Risk-Free Rate.
    Uses precomputed SQLite values at the default Rf; otherwise re-runs the
    compute_metrics risk + scoring functions.
    """
    data = load_database(db_mtime)
    base_metrics = data["fund_metrics"].copy()
    if abs(rf_rate - cm.DEFAULT_RF_RATE) < 1e-6:
        return base_metrics

    risk_rows: list[dict[str, Any]] = []
    for scheme_code, grp in data["nav_history"].groupby("scheme_code", sort=False):
        dates = pd.DatetimeIndex(grp["nav_date"])
        navs = grp["nav"].to_numpy(dtype=float)
        risk = cm.compute_trailing_3y_risk_metrics(dates, navs, rf_rate=rf_rate)
        risk["scheme_code"] = int(scheme_code)
        risk_rows.append(risk)

    risk_df = pd.DataFrame(risk_rows)
    risk_cols = [
        "ann_return_3y_window",
        "volatility_3y",
        "downside_dev_3y",
        "sharpe_3y",
        "sortino_3y",
        "max_dd_3y",
    ]
    updated = base_metrics.drop(columns=[c for c in risk_cols if c in base_metrics.columns]).merge(
        risk_df, on="scheme_code", how="left"
    )
    updated["rf_rate_used"] = float(rf_rate)
    updated = cm.compute_category_scores_and_ranks(updated)

    cat_rank_map = {cat: idx for idx, cat in enumerate(CATEGORY_ORDER)}
    updated["_cat_ord"] = updated["category"].map(cat_rank_map).fillna(99)
    updated["_rank_sort"] = updated["category_rank"].fillna(999)
    return (
        updated.sort_values(by=["_cat_ord", "_rank_sort", "amc", "scheme_code"])
        .drop(columns=["_cat_ord", "_rank_sort"])
        .reset_index(drop=True)
    )


@st.cache_data(show_spinner=False)
def get_rolling_3y_data(db_mtime: float) -> tuple[pd.DataFrame, pd.DataFrame]:
    data = load_database(db_mtime)
    return cm.compute_rolling_3y_series(data["schemes"], data["nav_history"])


def merge_with_factsheet(metrics_df: pd.DataFrame, factsheet_df: pd.DataFrame) -> pd.DataFrame:
    fs_cols = ["scheme_code", "aum_cr", "ter_pct", "internal_tag", "analyst_notes"]
    if factsheet_df is None or factsheet_df.empty:
        out = metrics_df.copy()
        out["aum_cr"] = np.nan
        out["ter_pct"] = np.nan
        out["internal_tag"] = ""
        out["analyst_notes"] = ""
        return out
    return metrics_df.merge(factsheet_df[fs_cols], on="scheme_code", how="left")


def has_factsheet_values(df: pd.DataFrame) -> dict[str, bool]:
    def _has_text(col: str) -> bool:
        return col in df.columns and df[col].fillna("").astype(str).str.strip().ne("").any()

    return {
        "aum_cr": "aum_cr" in df.columns and df["aum_cr"].notna().any(),
        "ter_pct": "ter_pct" in df.columns and df["ter_pct"].notna().any(),
        "internal_tag": _has_text("internal_tag"),
        "analyst_notes": _has_text("analyst_notes"),
    }


def apply_filters(
    metrics_df: pd.DataFrame,
    category_choice: str,
    all_label: str,
    selected_amcs: list[str],
    selected_tiers: list[str],
    search_text: str,
    hide_new: bool,
) -> pd.DataFrame:
    """Apply all active filters uniformly across KPIs, Screener, Matrix, and Comparison."""
    view = metrics_df.copy()
    if category_choice != all_label:
        view = view[view["category"] == category_choice]
    view = view[view["amc"].isin(selected_amcs) & view["tier"].isin(selected_tiers)]
    if hide_new:
        view = view[view["rank_status"] == "Ranked"]
    if search_text.strip():
        q = search_text.strip().lower()
        view = view[
            view["scheme_name"].str.lower().str.contains(q, regex=False)
            | view["amc"].str.lower().str.contains(q, regex=False)
        ]

    cat_rank_map = {cat: idx for idx, cat in enumerate(CATEGORY_ORDER)}
    view["_cat_ord"] = view["category"].map(cat_rank_map).fillna(99)
    view["_rank_sort"] = view["category_rank"].fillna(999)
    return (
        view.sort_values(by=["_cat_ord", "_rank_sort", "history_years", "amc"], ascending=[True, True, False, True])
        .drop(columns=["_cat_ord", "_rank_sort"])
        .reset_index(drop=True)
    )


# ---------------------------------------------------------------------------
# Auditable Multi-Sheet Excel Workbook Builder (xlsxwriter + @st.cache_data)
# ---------------------------------------------------------------------------

def _factsheet_signature(factsheet_df: pd.DataFrame | None) -> str:
    """Compact deterministic cache key for factsheet edits."""
    if factsheet_df is None or factsheet_df.empty:
        return "empty"
    cols = [c for c in ("scheme_code", "aum_cr", "ter_pct", "internal_tag", "analyst_notes") if c in factsheet_df.columns]
    return str(pd.util.hash_pandas_object(factsheet_df[cols], index=False).sum())


@st.cache_data(show_spinner=False)
def build_auditable_excel_workbook(
    scheme_codes: tuple[int, ...],
    rf_rate: float,
    db_mtime: float,
    fs_sig: str,
    _factsheet_df: pd.DataFrame | None = None,
) -> bytes:
    """
    Build a 4-sheet auditable Excel workbook (.xlsx) in memory using xlsxwriter:
      1. Summary_Metrics   — full return, rolling, risk, and ranking scorecard
      2. Calculation_Audit — exact lookback dates/NAVs + live Excel verification formulas
      3. Daily_NAVs        — wide daily NAV matrix (newest to oldest) for all exported schemes
      4. Calendar_Returns  — annual returns (2021 to 2026 YTD)
    """
    _ = fs_sig  # participates in cache key
    data = load_database(db_mtime)
    metrics_full = merge_with_factsheet(get_dynamic_metrics(rf_rate, db_mtime), _factsheet_df)

    code_list = list(scheme_codes)
    metrics_df = (
        metrics_full.set_index("scheme_code")
        .reindex(code_list)
        .dropna(subset=["scheme_name"])
        .reset_index()
    )
    valid_codes = metrics_df["scheme_code"].astype(int).tolist()

    audit_df = (
        data["calculation_audit"]
        .set_index("scheme_code")
        .reindex(valid_codes)
        .reset_index()
    )
    cal_df = (
        data["calendar_returns"]
        .set_index("scheme_code")
        .reindex(valid_codes)
        .reset_index()
    )

    buffer = io.BytesIO()
    wb = xlsxwriter.Workbook(buffer, {"in_memory": True, "nan_inf_to_errors": False})

    # Shared institutional formats
    base_font = {"font_name": "Calibri", "font_size": 10, "font_color": "#0F172A"}
    border_props = {"border": 1, "border_color": "#CBD5E1"}

    fmt_header = wb.add_format(
        {
            "font_name": "Calibri",
            "font_size": 10,
            "bold": True,
            "font_color": "#FFFFFF",
            "bg_color": "#0F172A",
            "align": "center",
            "valign": "vcenter",
            "text_wrap": True,
            "border": 1,
            "border_color": "#334155",
        }
    )

    def _make_row_formats(bg: str | None) -> dict[str, Any]:
        extra = {"bg_color": bg} if bg else {}
        return {
            "text": wb.add_format({**base_font, **border_props, **extra, "align": "left", "valign": "vcenter"}),
            "center": wb.add_format({**base_font, **border_props, **extra, "align": "center", "valign": "vcenter"}),
            "int": wb.add_format({**base_font, **border_props, **extra, "align": "right", "valign": "vcenter", "num_format": "#,##0"}),
            "code": wb.add_format({**base_font, **border_props, **extra, "align": "center", "valign": "vcenter", "num_format": "0"}),
            "nav": wb.add_format({**base_font, **border_props, **extra, "align": "right", "valign": "vcenter", "num_format": "#,##0.0000"}),
            "pct": wb.add_format({**base_font, **border_props, **extra, "align": "right", "valign": "vcenter", "num_format": "0.00%"}),
            "formula_pct": wb.add_format(
                {**base_font, **border_props, "bg_color": "#F0F9FF", "font_color": "#0F4C81", "align": "right", "valign": "vcenter", "num_format": "0.00%"}
            ),
            "ratio": wb.add_format({**base_font, **border_props, **extra, "align": "right", "valign": "vcenter", "num_format": "0.00"}),
            "score": wb.add_format({**base_font, **border_props, **extra, "align": "right", "valign": "vcenter", "num_format": "0.0"}),
            "blank": wb.add_format({**base_font, **border_props, **extra, "align": "center", "valign": "vcenter"}),
        }

    row_fmts = (_make_row_formats(None), _make_row_formats("#F8FAFC"))

    tier_cell_fmts = {
        "Outperformer": (
            wb.add_format({**base_font, **border_props, "bold": True, "bg_color": "#ECFDF5", "font_color": "#047857", "align": "center", "valign": "vcenter"}),
            wb.add_format({**base_font, **border_props, "bold": True, "bg_color": "#ECFDF5", "font_color": "#047857", "align": "right", "valign": "vcenter", "num_format": "0.0"}),
        ),
        "Core": (
            wb.add_format({**base_font, **border_props, "bg_color": "#EFF6FF", "font_color": "#0F4C81", "align": "center", "valign": "vcenter"}),
            wb.add_format({**base_font, **border_props, "bg_color": "#EFF6FF", "font_color": "#0F4C81", "align": "right", "valign": "vcenter", "num_format": "0.0"}),
        ),
        "Laggard": (
            wb.add_format({**base_font, **border_props, "bold": True, "bg_color": "#FEF2F2", "font_color": "#B91C1C", "align": "center", "valign": "vcenter"}),
            wb.add_format({**base_font, **border_props, "bold": True, "bg_color": "#FEF2F2", "font_color": "#B91C1C", "align": "right", "valign": "vcenter", "num_format": "0.0"}),
        ),
        "New (<3Y)": (
            wb.add_format({**base_font, **border_props, "bg_color": "#F1F5F9", "font_color": "#64748B", "align": "center", "valign": "vcenter"}),
            wb.add_format({**base_font, **border_props, "bg_color": "#F1F5F9", "font_color": "#64748B", "align": "center", "valign": "vcenter"}),
        ),
    }

    # ------------------------------------------------------------------
    # Sheet 1: Summary_Metrics
    # ------------------------------------------------------------------
    ws_sum = wb.add_worksheet("Summary_Metrics")
    fs_flags = has_factsheet_values(metrics_df)
    summary_spec: list[tuple[str, str, str]] = [
        ("category_rank", "Rank", "code"),
        ("tier", "Tier", "tier"),
        ("amc", "AMC", "text"),
        ("scheme_name", "Scheme Name", "text"),
        ("scheme_code", "Scheme Code", "code"),
        ("category", "SEBI Category", "text"),
        ("latest_nav_date", "Latest NAV Date", "center"),
        ("latest_nav", "Latest NAV", "nav"),
        ("ret_1m", "1M (%)", "pct"),
        ("ret_3m", "3M (%)", "pct"),
        ("ret_6m", "6M (%)", "pct"),
        ("cagr_1y", "1Y CAGR (%)", "pct"),
        ("cagr_3y", "3Y CAGR (%)", "pct"),
        ("cagr_5y", "5Y CAGR (%)", "pct"),
        ("cagr_10y", "10Y CAGR (%)", "pct"),
        ("roll_3y_mean", "3Y Rolling Mean (%)", "pct"),
        ("roll_3y_beat_cat_pct", "% Beat Category", "pct"),
        ("volatility_3y", "Volatility (%)", "pct"),
        ("sharpe_3y", "Sharpe", "ratio"),
        ("sortino_3y", "Sortino", "ratio"),
        ("max_dd_3y", "Max Drawdown (%)", "pct"),
        ("composite_score", "Composite Score", "score"),
    ]
    if fs_flags["aum_cr"]:
        summary_spec.append(("aum_cr", "AUM (₹ Cr)", "int"))
    if fs_flags["ter_pct"]:
        summary_spec.append(("ter_pct", "TER (%)", "pct"))
    if fs_flags["internal_tag"]:
        summary_spec.append(("internal_tag", "Internal Tag", "center"))

    ws_sum.set_row(0, 28)
    sum_widths = [len(lbl) + 3 for _, lbl, _ in summary_spec]
    for c_idx, (_, lbl, _) in enumerate(summary_spec):
        ws_sum.write(0, c_idx, lbl, fmt_header)

    for r_offset, (_, row) in enumerate(metrics_df.iterrows(), start=1):
        ws_sum.set_row(r_offset, 20)
        fmts = row_fmts[r_offset % 2]
        tier = str(row.get("tier", ""))
        for c_idx, (col_key, _, kind) in enumerate(summary_spec):
            val = row.get(col_key)
            if kind == "tier":
                tfmt = tier_cell_fmts.get(tier, (fmts["center"], fmts["score"]))[0]
                ws_sum.write(r_offset, c_idx, tier, tfmt)
                sum_widths[c_idx] = max(sum_widths[c_idx], len(tier) + 3)
            elif kind == "score":
                sfmt = tier_cell_fmts.get(tier, (fmts["center"], fmts["score"]))[1]
                if pd.isna(val):
                    ws_sum.write_blank(r_offset, c_idx, None, sfmt)
                else:
                    ws_sum.write_number(r_offset, c_idx, float(val), sfmt)
            elif kind == "pct":
                if pd.isna(val):
                    ws_sum.write_blank(r_offset, c_idx, None, fmts["blank"])
                else:
                    ws_sum.write_number(r_offset, c_idx, float(val) / 100.0, fmts["pct"])
            elif kind in ("nav", "ratio", "int", "code"):
                if pd.isna(val):
                    ws_sum.write_blank(r_offset, c_idx, None, fmts["blank"])
                else:
                    num = int(val) if kind in ("int", "code") else float(val)
                    ws_sum.write_number(r_offset, c_idx, num, fmts[kind])
            else:
                txt = "" if pd.isna(val) else str(val).strip()
                ws_sum.write(r_offset, c_idx, txt, fmts[kind])
                sum_widths[c_idx] = max(sum_widths[c_idx], len(txt) + 3)

    for c_idx, w in enumerate(sum_widths):
        ws_sum.set_column(c_idx, c_idx, min(max(w, 11), 54))
    ws_sum.freeze_panes(1, 0)
    ws_sum.autofilter(0, 0, max(len(metrics_df), 1), len(summary_spec) - 1)

    # ------------------------------------------------------------------
    # Sheet 2: Calculation_Audit (with LIVE Excel verification formulas)
    # ------------------------------------------------------------------
    ws_aud = wb.add_worksheet("Calculation_Audit")
    horizons: tuple[tuple[str, str, bool], ...] = (
        ("1m", "1M", False),
        ("3m", "3M", False),
        ("6m", "6M", False),
        ("1y", "1Y", True),
        ("3y", "3Y", True),
        ("5y", "5Y", True),
        ("10y", "10Y", True),
    )

    aud_headers: list[str] = [
        "Scheme Code",
        "AMC",
        "Scheme Name",
        "SEBI Category",
        "Latest NAV Date",
        "Latest NAV",
    ]
    for _, h_lbl, _ in horizons:
        aud_headers.extend(
            [
                f"{h_lbl} Start Date",
                f"{h_lbl} Start NAV",
                f"{h_lbl} Days",
                f"{h_lbl} Python (%)",
                f"{h_lbl} Excel Formula",
            ]
        )
    aud_headers.extend(
        [
            "3Y DD Peak Date",
            "3Y DD Peak NAV",
            "3Y DD Trough Date",
            "3Y DD Trough NAV",
            "3Y Max DD Python (%)",
            "3Y Max DD Excel Formula",
        ]
    )

    ws_aud.set_row(0, 30)
    aud_widths = [len(h) + 3 for h in aud_headers]
    for c_idx, h in enumerate(aud_headers):
        ws_aud.write(0, c_idx, h, fmt_header)

    latest_nav_col_letter = xl_col_to_name(5)  # Column F

    for r_offset, (_, row) in enumerate(audit_df.iterrows(), start=1):
        excel_row = r_offset + 1
        ws_aud.set_row(r_offset, 20)
        fmts = row_fmts[r_offset % 2]

        code_val = int(row["scheme_code"])
        amc_txt = "" if pd.isna(row.get("amc")) else str(row["amc"])
        name_txt = "" if pd.isna(row.get("scheme_name")) else str(row["scheme_name"])
        cat_txt = "" if pd.isna(row.get("category")) else str(row["category"])
        latest_dt = "" if pd.isna(row.get("latest_nav_date")) else str(row["latest_nav_date"])
        latest_nav = row.get("latest_nav")

        ws_aud.write_number(r_offset, 0, code_val, fmts["code"])
        ws_aud.write(r_offset, 1, amc_txt, fmts["text"])
        ws_aud.write(r_offset, 2, name_txt, fmts["text"])
        ws_aud.write(r_offset, 3, cat_txt, fmts["text"])
        ws_aud.write(r_offset, 4, latest_dt, fmts["center"])
        if pd.notna(latest_nav) and float(latest_nav) > 0:
            ws_aud.write_number(r_offset, 5, float(latest_nav), fmts["nav"])
        else:
            ws_aud.write_blank(r_offset, 5, None, fmts["blank"])

        aud_widths[1] = max(aud_widths[1], len(amc_txt) + 3)
        aud_widths[2] = max(aud_widths[2], len(name_txt) + 3)
        aud_widths[3] = max(aud_widths[3], len(cat_txt) + 3)

        col_cursor = 6
        for h_key, _, is_cagr in horizons:
            s_date = row.get(f"start_date_{h_key}")
            s_nav = row.get(f"start_nav_{h_key}")
            days_val = row.get(f"actual_days_{h_key}")
            py_ret = row.get(f"return_pct_{h_key}")

            start_nav_col_letter = xl_col_to_name(col_cursor + 1)
            days_col_letter = xl_col_to_name(col_cursor + 2)

            if pd.notna(s_date) and str(s_date).strip():
                ws_aud.write(r_offset, col_cursor, str(s_date), fmts["center"])
            else:
                ws_aud.write_blank(r_offset, col_cursor, None, fmts["blank"])

            has_start_nav = pd.notna(s_nav) and float(s_nav) > 0
            if has_start_nav:
                ws_aud.write_number(r_offset, col_cursor + 1, float(s_nav), fmts["nav"])
            else:
                ws_aud.write_blank(r_offset, col_cursor + 1, None, fmts["blank"])

            has_days = pd.notna(days_val) and float(days_val) > 0
            if has_days:
                ws_aud.write_number(r_offset, col_cursor + 2, int(days_val), fmts["int"])
            else:
                ws_aud.write_blank(r_offset, col_cursor + 2, None, fmts["blank"])

            if pd.notna(py_ret):
                ws_aud.write_number(r_offset, col_cursor + 3, float(py_ret) / 100.0, fmts["pct"])
            else:
                ws_aud.write_blank(r_offset, col_cursor + 3, None, fmts["blank"])

            has_latest = pd.notna(latest_nav) and float(latest_nav) > 0
            if has_latest and has_start_nav and (not is_cagr or has_days):
                if is_cagr:
                    formula = (
                        f"=({latest_nav_col_letter}{excel_row}/{start_nav_col_letter}{excel_row})"
                        f"^(365.25/{days_col_letter}{excel_row})-1"
                    )
                else:
                    formula = f"=({latest_nav_col_letter}{excel_row}/{start_nav_col_letter}{excel_row})-1"
                cached = float(py_ret) / 100.0 if pd.notna(py_ret) else None
                ws_aud.write_formula(r_offset, col_cursor + 4, formula, fmts["formula_pct"], cached)
            else:
                ws_aud.write_blank(r_offset, col_cursor + 4, None, fmts["blank"])

            col_cursor += 5

        # 3Y Max Drawdown Peak/Trough audit + live formula
        peak_dt = row.get("dd_3y_peak_date")
        peak_nav = row.get("dd_3y_peak_nav")
        trough_dt = row.get("dd_3y_trough_date")
        trough_nav = row.get("dd_3y_trough_nav")
        py_dd = row.get("dd_3y_max_dd_pct")

        peak_col_letter = xl_col_to_name(col_cursor + 1)
        trough_col_letter = xl_col_to_name(col_cursor + 3)

        if pd.notna(peak_dt) and str(peak_dt).strip():
            ws_aud.write(r_offset, col_cursor, str(peak_dt), fmts["center"])
        else:
            ws_aud.write_blank(r_offset, col_cursor, None, fmts["blank"])

        has_peak = pd.notna(peak_nav) and float(peak_nav) > 0
        if has_peak:
            ws_aud.write_number(r_offset, col_cursor + 1, float(peak_nav), fmts["nav"])
        else:
            ws_aud.write_blank(r_offset, col_cursor + 1, None, fmts["blank"])

        if pd.notna(trough_dt) and str(trough_dt).strip():
            ws_aud.write(r_offset, col_cursor + 2, str(trough_dt), fmts["center"])
        else:
            ws_aud.write_blank(r_offset, col_cursor + 2, None, fmts["blank"])

        has_trough = pd.notna(trough_nav) and float(trough_nav) > 0
        if has_trough:
            ws_aud.write_number(r_offset, col_cursor + 3, float(trough_nav), fmts["nav"])
        else:
            ws_aud.write_blank(r_offset, col_cursor + 3, None, fmts["blank"])

        if pd.notna(py_dd):
            ws_aud.write_number(r_offset, col_cursor + 4, float(py_dd) / 100.0, fmts["pct"])
        else:
            ws_aud.write_blank(r_offset, col_cursor + 4, None, fmts["blank"])

        if has_peak and has_trough:
            dd_formula = f"=({trough_col_letter}{excel_row}/{peak_col_letter}{excel_row})-1"
            cached_dd = float(py_dd) / 100.0 if pd.notna(py_dd) else None
            ws_aud.write_formula(r_offset, col_cursor + 5, dd_formula, fmts["formula_pct"], cached_dd)
        else:
            ws_aud.write_blank(r_offset, col_cursor + 5, None, fmts["blank"])

    for c_idx, w in enumerate(aud_widths):
        ws_aud.set_column(c_idx, c_idx, min(max(w, 12), 48))
    ws_aud.freeze_panes(1, 0)
    ws_aud.autofilter(0, 0, max(len(audit_df), 1), len(aud_headers) - 1)

    # ------------------------------------------------------------------
    # Sheet 3: Daily_NAVs (wide matrix, newest to oldest)
    # ------------------------------------------------------------------
    ws_nav = wb.add_worksheet("Daily_NAVs")
    nav_sub = data["nav_history"][data["nav_history"]["scheme_code"].isin(valid_codes)].copy()

    nav_headers = ["NAV_Date"]
    code_order_present: list[int] = []
    meta_by_code = metrics_df.set_index("scheme_code").to_dict(orient="index")
    for code in valid_codes:
        m = meta_by_code[code]
        nav_headers.append(f"{m['amc']} - {m['scheme_name']} [{code}]")
        code_order_present.append(code)

    ws_nav.set_row(0, 32)
    for c_idx, h in enumerate(nav_headers):
        ws_nav.write(0, c_idx, h, fmt_header)

    if not nav_sub.empty:
        pivoted = nav_sub.pivot(index="nav_date", columns="scheme_code", values="nav")
        pivoted = pivoted.reindex(columns=code_order_present).sort_index(ascending=False)

        date_strs = pivoted.index.strftime("%Y-%m-%d").tolist()
        nav_fmt_plain = wb.add_format({"font_name": "Calibri", "font_size": 10, "font_color": "#0F172A", "num_format": "#,##0.0000", "align": "right"})
        date_fmt_plain = wb.add_format({"font_name": "Calibri", "font_size": 10, "font_color": "#0F172A", "align": "center"})

        ws_nav.write_column(1, 0, date_strs, date_fmt_plain)
        values_mat = pivoted.to_numpy(dtype=float)
        n_dates = len(date_strs)
        for c_offset in range(len(code_order_present)):
            col_vals = values_mat[:, c_offset]
            excel_col = c_offset + 1
            for r_idx in range(n_dates):
                v = col_vals[r_idx]
                if not np.isnan(v):
                    ws_nav.write_number(r_idx + 1, excel_col, float(v), nav_fmt_plain)

    ws_nav.set_column(0, 0, 14)
    for c_idx in range(1, len(nav_headers)):
        ws_nav.set_column(c_idx, c_idx, min(max(len(nav_headers[c_idx]) // 2 + 12, 22), 36))
    ws_nav.freeze_panes(1, 1)

    # ------------------------------------------------------------------
    # Sheet 4: Calendar_Returns (2021 to 2026 YTD)
    # ------------------------------------------------------------------
    ws_cal = wb.add_worksheet("Calendar_Returns")
    cal_spec: list[tuple[str, str, str]] = [
        ("scheme_code", "Scheme Code", "code"),
        ("amc", "AMC", "text"),
        ("scheme_name", "Scheme Name", "text"),
        ("category", "SEBI Category", "text"),
        ("ret_2021", "2021", "pct"),
        ("ret_2022", "2022", "pct"),
        ("ret_2023", "2023", "pct"),
        ("ret_2024", "2024", "pct"),
        ("ret_2025", "2025", "pct"),
        ("ret_2026_ytd", "2026 YTD", "pct"),
    ]

    ws_cal.set_row(0, 28)
    cal_widths = [len(lbl) + 3 for _, lbl, _ in cal_spec]
    for c_idx, (_, lbl, _) in enumerate(cal_spec):
        ws_cal.write(0, c_idx, lbl, fmt_header)

    for r_offset, (_, row) in enumerate(cal_df.iterrows(), start=1):
        ws_cal.set_row(r_offset, 20)
        fmts = row_fmts[r_offset % 2]
        for c_idx, (col_key, _, kind) in enumerate(cal_spec):
            val = row.get(col_key)
            if kind == "code":
                ws_cal.write_number(r_offset, c_idx, int(val), fmts["code"])
            elif kind == "pct":
                if pd.isna(val):
                    ws_cal.write_blank(r_offset, c_idx, None, fmts["blank"])
                else:
                    ws_cal.write_number(r_offset, c_idx, float(val) / 100.0, fmts["pct"])
            else:
                txt = "" if pd.isna(val) else str(val).strip()
                ws_cal.write(r_offset, c_idx, txt, fmts["text"])
                cal_widths[c_idx] = max(cal_widths[c_idx], len(txt) + 3)

    for c_idx, w in enumerate(cal_widths):
        ws_cal.set_column(c_idx, c_idx, min(max(w, 12), 54))
    ws_cal.freeze_panes(1, 0)
    ws_cal.autofilter(0, 0, max(len(cal_df), 1), len(cal_spec) - 1)

    wb.close()
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# Shared Table Styling
# ---------------------------------------------------------------------------

def _tier_styler(cols_to_tint: tuple[str, ...]) -> Callable[[pd.Series], list[str]]:
    def _style(row: pd.Series) -> list[str]:
        tier = row.get("Tier", "")
        css = TIER_STYLES.get(tier, "")
        return [css if c in cols_to_tint else "" for c in row.index]

    return _style


def build_screener_table(df: pd.DataFrame, include_factsheet: bool = True) -> tuple[Any, dict[str, Any]]:
    """Return a (Styler, column_config) pair for leaderboard tables."""
    fs_flags = has_factsheet_values(df) if include_factsheet else dict.fromkeys(
        ("aum_cr", "ter_pct", "internal_tag", "analyst_notes"), False
    )
    disp_cols: dict[str, str] = {
        "category_rank": "Rank",
        "tier": "Tier",
        "amc": "AMC",
        "scheme_label": "Scheme",
        "category": "SEBI Category",
        "ret_1m": "1M (%)",
        "ret_3m": "3M (%)",
        "ret_6m": "6M (%)",
        "cagr_1y": "1Y CAGR",
        "cagr_3y": "3Y CAGR",
        "cagr_5y": "5Y CAGR",
        "roll_3y_mean": "3Y Roll Mean",
        "roll_3y_beat_cat_pct": "% Beat Cat",
        "sharpe_3y": "Sharpe",
        "sortino_3y": "Sortino",
        "max_dd_3y": "Max DD 3Y",
        "composite_score": "Score",
    }
    if fs_flags["aum_cr"]:
        disp_cols["aum_cr"] = "AUM (₹ Cr)"
    if fs_flags["ter_pct"]:
        disp_cols["ter_pct"] = "TER"
    if fs_flags["internal_tag"]:
        disp_cols["internal_tag"] = "Internal Tag"

    work = df.copy()
    work["scheme_label"] = work["scheme_name"].map(clean_scheme_label)
    display_df = work[list(disp_cols.keys())].rename(columns=disp_cols)
    if "Internal Tag" in display_df.columns:
        display_df["Internal Tag"] = display_df["Internal Tag"].apply(fmt_text)

    fmt_map: dict[str, Any] = {
        "Rank": fmt_rank,
        "1M (%)": fmt_pct,
        "3M (%)": fmt_pct,
        "6M (%)": fmt_pct,
        "1Y CAGR": fmt_pct,
        "3Y CAGR": fmt_pct,
        "5Y CAGR": fmt_pct,
        "3Y Roll Mean": fmt_pct,
        "% Beat Cat": fmt_pct,
        "Sharpe": fmt_ratio,
        "Sortino": fmt_ratio,
        "Max DD 3Y": fmt_pct,
        "Score": fmt_score,
    }
    if "AUM (₹ Cr)" in display_df.columns:
        fmt_map["AUM (₹ Cr)"] = fmt_aum
    if "TER" in display_df.columns:
        fmt_map["TER"] = fmt_pct

    styler = (
        display_df.style.apply(_tier_styler(("Tier", "Score")), axis=1)
        .format(fmt_map, na_rep="—")
        .set_properties(subset=["Rank"], **{"text-align": "center", "font-weight": "600"})
    )

    col_cfg: dict[str, Any] = {
        "Rank": st.column_config.Column("Rank", width=60),
        "Tier": st.column_config.Column("Tier", width=116),
        "AMC": st.column_config.Column("AMC", width=166),
        "Scheme": st.column_config.Column("Scheme", width=290),
        "SEBI Category": st.column_config.Column("SEBI Category", width=132),
        "1M (%)": st.column_config.Column("1M (%)", width=80, help="1-Month simple absolute return"),
        "3M (%)": st.column_config.Column("3M (%)", width=80, help="3-Month simple absolute return"),
        "6M (%)": st.column_config.Column("6M (%)", width=80, help="6-Month simple absolute return"),
        "1Y CAGR": st.column_config.Column("1Y CAGR", width=86),
        "3Y CAGR": st.column_config.Column("3Y CAGR", width=86),
        "5Y CAGR": st.column_config.Column("5Y CAGR", width=86),
        "3Y Roll Mean": st.column_config.Column("3Y Roll Mean", width=108, help="Mean of daily 3Y rolling CAGR over the last 5 years"),
        "% Beat Cat": st.column_config.Column("% Beat Cat", width=94, help="% of 3Y rolling observations beating the category average"),
        "Sharpe": st.column_config.Column("Sharpe", width=72),
        "Sortino": st.column_config.Column("Sortino", width=76),
        "Max DD 3Y": st.column_config.Column("Max DD 3Y", width=96),
        "Score": st.column_config.Column("Score", width=70, help="Category-relative composite score (0–100)"),
        "AUM (₹ Cr)": st.column_config.Column("AUM (₹ Cr)", width=110),
        "TER": st.column_config.Column("TER", width=72),
        "Internal Tag": st.column_config.Column("Internal Tag", width=128),
    }
    return styler, {k: v for k, v in col_cfg.items() if k in display_df.columns}


# ---------------------------------------------------------------------------
# Filter Bar (popover checkbox menus + single category select + search)
# ---------------------------------------------------------------------------

def _set_all(keys: list[str], value: bool) -> None:
    for k in keys:
        st.session_state[k] = value


def checkbox_menu(label: str, items: list[str], key_prefix: str, noun_plural: str) -> list[str]:
    """Compact popover checkbox menu that displays a concise summary like 'All AMCs (10)'."""
    keys = [f"{key_prefix}_{i}" for i in range(len(items))]
    for k in keys:
        st.session_state.setdefault(k, True)

    selected = [item for item, k in zip(items, keys) if st.session_state[k]]
    n_sel, n_all = len(selected), len(items)
    if n_sel == n_all:
        summary = f"All {noun_plural} ({n_all})"
    elif n_sel == 0:
        summary = f"No {noun_plural} selected"
    elif n_sel == 1:
        summary = selected[0]
    else:
        summary = f"{n_sel} of {n_all} {noun_plural}"

    st.markdown(f'<div class="filter-label">{html.escape(label)}</div>', unsafe_allow_html=True)
    with st.popover(summary, width="stretch"):
        b1, b2 = st.columns(2)
        b1.button("Select all", key=f"{key_prefix}_all", on_click=_set_all, args=(keys, True), width="stretch")
        b2.button("Clear", key=f"{key_prefix}_none", on_click=_set_all, args=(keys, False), width="stretch")
        for item, k in zip(items, keys):
            st.checkbox(item, key=k)
    return selected


def render_filter_bar(available_cats: list[str], available_amcs: list[str]) -> tuple[str, list[str], list[str], str]:
    all_label = f"All Categories ({len(available_cats)})"
    cat_options = available_cats + [all_label]
    default_idx = cat_options.index(DEFAULT_CATEGORY) if DEFAULT_CATEGORY in cat_options else 0

    with st.container(key="filter_bar"):
        c1, c2, c3, c4 = st.columns([1.45, 1.15, 1.15, 1.4], gap="medium")
        with c1:
            st.markdown('<div class="filter-label">SEBI Category</div>', unsafe_allow_html=True)
            category_choice = st.selectbox(
                "SEBI Category",
                options=cat_options,
                index=default_idx,
                label_visibility="collapsed",
                key="flt_category",
            )
        with c2:
            selected_amcs = checkbox_menu("Fund Houses", available_amcs, "flt_amc", "AMCs")
        with c3:
            selected_tiers = checkbox_menu("Performance Tier", TIER_ORDER, "flt_tier", "Tiers")
        with c4:
            st.markdown('<div class="filter-label">Search Scheme</div>', unsafe_allow_html=True)
            st.text_input(
                "Search Scheme",
                placeholder="e.g. Parag Parikh, Quant, HDFC",
                label_visibility="collapsed",
                key="flt_search",
            )
    return category_choice, selected_amcs, selected_tiers, all_label


# ---------------------------------------------------------------------------
# Tab 1: Category Screener (default first tab)
# ---------------------------------------------------------------------------

def render_tab_screener(
    filtered_df: pd.DataFrame,
    full_metrics_df: pd.DataFrame,
    category_choice: str,
    all_label: str,
    rf_rate: float,
    db_mtime: float,
    active_fs: pd.DataFrame,
) -> None:
    is_all = category_choice == all_label
    title = "All Categories — Peer Leaderboard" if is_all else f"{category_choice} Leaderboard"
    section_header(
        title,
        f"{len(filtered_df)} scheme{'s' if len(filtered_df) != 1 else ''} shown · ranked within SEBI category · "
        f"Rf {rf_rate:.1f}% p.a. · all schemes are Direct Plan – Growth.",
    )

    with st.container(key="card_screener"):
        head_l, head_r = st.columns([2.4, 1.5], vertical_alignment="center")
        with head_l:
            if not filtered_df.empty and not is_all:
                ranked = filtered_df[filtered_df["rank_status"] == "Ranked"].sort_values("category_rank")
                if not ranked.empty:
                    leader = ranked.iloc[0]
                    st.markdown(
                        f'<div class="card-sub" style="margin:0;">Category leader: '
                        f'<strong style="color:#0F172A;">{html.escape(clean_scheme_label(leader["scheme_name"]))}</strong> '
                        f'· Score {fmt_score(leader["composite_score"])} · 3Y Roll Mean {fmt_pct(leader["roll_3y_mean"])}</div>',
                        unsafe_allow_html=True,
                    )
            if not any(has_factsheet_values(filtered_df).values()):
                st.caption("Optional: upload AUM, TER and internal tags in Data & Methodology to include them here.")
        with head_r:
            if not filtered_df.empty:
                filtered_codes = tuple(filtered_df["scheme_code"].astype(int).tolist())
                fs_sig = _factsheet_signature(active_fs)
                safe_slug = (
                    "all_categories"
                    if is_all
                    else category_choice.lower().replace(" ", "_")
                )
                st.download_button(
                    label="Export Filtered Funds + Full NAVs (.xlsx)",
                    data=lambda: build_auditable_excel_workbook(
                        filtered_codes, rf_rate, db_mtime, fs_sig, active_fs
                    ),
                    file_name=f"mf_audit_{safe_slug}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    icon=":material/download:",
                    width="stretch",
                )

        if filtered_df.empty:
            st.info("No schemes match the current filters. Adjust the category, fund houses, tiers or search.")
        else:
            styler, col_cfg = build_screener_table(filtered_df)
            st.dataframe(
                styler,
                hide_index=True,
                width="stretch",
                height=table_height(len(filtered_df)),
                column_config=col_cfg,
            )

    with st.expander(f"Browse Full Mutual Fund Universe ({len(full_metrics_df)} Schemes)"):
        st.caption("Complete tracked universe across all 5 SEBI categories, independent of the filters above.")
        full_styler, full_cfg = build_screener_table(full_metrics_df, include_factsheet=False)
        st.dataframe(
            full_styler,
            hide_index=True,
            width="stretch",
            height=table_height(len(full_metrics_df), 620),
            column_config=full_cfg,
        )


# ---------------------------------------------------------------------------
# Tab 2: Fund House Matrix (fully connected to all filters)
# ---------------------------------------------------------------------------

def build_amc_scorecard(filtered_df: pd.DataFrame) -> pd.DataFrame:
    if filtered_df.empty:
        return pd.DataFrame()
    present_amcs = [a for a in AMC_ORDER if a in set(filtered_df["amc"])]
    rows: list[dict[str, Any]] = []
    for amc in present_amcs:
        sub = filtered_df[filtered_df["amc"] == amc]
        ranked = sub[sub["rank_status"] == "Ranked"]
        best_cat = "—"
        best_rank = np.nan
        if not ranked.empty:
            best = ranked.sort_values(["category_rank", "composite_score"], ascending=[True, False]).iloc[0]
            best_rank = float(best["category_rank"])
            best_cat = f"{best['category']} (Rank {int(best_rank)})"
        rows.append(
            {
                "AMC": amc,
                "Avg Score": float(ranked["composite_score"].mean()) if not ranked.empty else np.nan,
                "Top Quartile": int((ranked["tier"] == "Outperformer").sum()),
                "Core": int((ranked["tier"] == "Core").sum()),
                "Laggard": int((ranked["tier"] == "Laggard").sum()),
                "New (<3Y)": int((sub["tier"] == "New (<3Y)").sum()),
                "Funds Matched": len(sub),
                "Strongest Category": best_cat,
                "_best_rank": best_rank,
            }
        )
    df = pd.DataFrame(rows)
    df = (
        df.sort_values(["Avg Score", "_best_rank", "Top Quartile"], ascending=[False, True, False], na_position="last")
        .drop(columns=["_best_rank"])
        .reset_index(drop=True)
    )
    df.insert(0, "Rank", range(1, len(df) + 1))
    return df


def _matrix_cell_style_and_text(
    row: pd.Series, metric_choice: str
) -> tuple[str, str, str, str]:
    """Return (css_class, main_text, badge_text, tooltip) for a scheme cell."""
    tier = str(row["tier"])
    rank_val = row["category_rank"]
    is_ranked = row["rank_status"] == "Ranked" and pd.notna(rank_val)
    hist = float(row["history_years"])

    if not is_ranked:
        css_cls = "mx-grey"
    elif tier == "Outperformer" or int(rank_val) <= 2:
        css_cls = "mx-green"
    elif tier == "Laggard":
        css_cls = "mx-red"
    else:
        css_cls = "mx-amber"

    if not is_ranked:
        if metric_choice == "Sharpe Ratio" and pd.notna(row["sharpe_3y"]):
            main_txt, badge_txt = fmt_ratio(row["sharpe_3y"]), f"New · {hist:.1f}y"
        else:
            main_txt, badge_txt = "New", f"{hist:.1f} yrs"
    else:
        badge_txt = f"Rank {int(rank_val)}"
        if metric_choice == "Composite Score & Rank":
            main_txt = fmt_score(row["composite_score"])
        elif metric_choice == "3Y CAGR (%)":
            main_txt = fmt_pct(row["cagr_3y"])
        elif metric_choice == "3Y Rolling Mean (%)":
            main_txt = fmt_pct(row["roll_3y_mean"])
        else:
            main_txt = fmt_ratio(row["sharpe_3y"])

    tooltip = (
        f"{clean_scheme_label(row['scheme_name'])}\n"
        f"{'Rank ' + str(int(rank_val)) if is_ranked else 'Unranked (<3Y)'} · {tier}\n"
        f"1Y {fmt_pct(row['cagr_1y'])} · 3Y {fmt_pct(row['cagr_3y'])} · 5Y {fmt_pct(row['cagr_5y'])}\n"
        f"Sharpe {fmt_ratio(row['sharpe_3y'])} · Max DD {fmt_pct(row['max_dd_3y'])}"
    )
    return css_cls, main_txt, badge_txt, tooltip


def _tier_pill_html(tier: str) -> str:
    cls_map = {
        "Outperformer": "tier-out",
        "Core": "tier-core",
        "Laggard": "tier-lag",
        "New (<3Y)": "tier-new",
    }
    return f'<span class="tier-pill {cls_map.get(tier, "tier-new")}">{html.escape(tier)}</span>'


def render_tab_matrix(
    filtered_df: pd.DataFrame,
    category_choice: str,
    all_label: str,
    rf_rate: float,
) -> None:
    is_all = category_choice == all_label
    if is_all:
        section_header(
            "Fund House Matrix — Best of Every AMC",
            f"All 5 SEBI equity categories across matching fund houses, scored against category peers (Rf {rf_rate:.1f}% p.a.).",
        )
    else:
        section_header(
            f"Fund House Matrix — {category_choice}",
            f"AMCs sorted by their rank in {category_choice} (Rf {rf_rate:.1f}% p.a.). Hover any metric cell for return & risk details.",
        )

    if filtered_df.empty:
        st.info("No schemes match the current filters. Adjust the category, fund houses, tiers or search.")
        return

    with st.container(key="card_matrix"):
        top_l, top_r = st.columns([2.1, 1.2], vertical_alignment="center")
        with top_l:
            metric_choice = st.radio(
                "Cell metric",
                options=["Composite Score & Rank", "3Y CAGR (%)", "3Y Rolling Mean (%)", "Sharpe Ratio"],
                horizontal=True,
                label_visibility="collapsed",
                key="matrix_metric",
            )
        with top_r:
            st.markdown(
                """
                <div class="legend-bar" style="justify-content:flex-end;">
                    <span class="legend-pill"><span class="legend-dot" style="background:#D1FAE5;"></span>Top quartile / Rank 1–2</span>
                    <span class="legend-pill"><span class="legend-dot" style="background:#FEF3C7;"></span>Core</span>
                    <span class="legend-pill"><span class="legend-dot" style="background:#FEE2E2;"></span>Laggard</span>
                    <span class="legend-pill"><span class="legend-dot" style="background:#E2E8F0;"></span>New / N.A.</span>
                </div>
                """,
                unsafe_allow_html=True,
            )

        scorecard_df = build_amc_scorecard(filtered_df)

        if not is_all:
            # Focused single-category mode: sort strictly by rank within THAT selected category
            cat_rows = filtered_df.copy()
            cat_rows["_rank_sort"] = cat_rows["category_rank"].fillna(999)
            cat_rows = cat_rows.sort_values(
                ["_rank_sort", "composite_score", "history_years", "amc"],
                ascending=[True, False, False, True],
            )

            parts = [
                '<div class="matrix-wrapper"><table class="matrix-table">'
                '<colgroup><col style="width:21%;"><col style="width:36%;"><col style="width:13%;">'
                '<col style="width:17%;"><col style="width:13%;"></colgroup>'
                f'<thead><tr><th>Fund House</th><th>Scheme Name</th><th>Category Rank</th>'
                f'<th>{html.escape(metric_choice)}</th><th>Tier</th></tr></thead><tbody>'
            ]
            for _, row in cat_rows.iterrows():
                css_cls, main_txt, badge_txt, tooltip = _matrix_cell_style_and_text(row, metric_choice)
                rank_val = row["category_rank"]
                is_ranked = row["rank_status"] == "Ranked" and pd.notna(rank_val)
                rank_html = (
                    f'<span class="rank-pill">Rank {int(rank_val)}</span>'
                    if is_ranked
                    else '<span class="rank-pill" style="color:#64748B;">Unranked</span>'
                )
                parts.append(
                    f'<tr>'
                    f'<td class="matrix-amc"><div class="amc-name">{html.escape(str(row["amc"]))}</div>'
                    f'<div class="amc-meta">{float(row["history_years"]):.1f} yrs track record</div></td>'
                    f'<td class="matrix-scheme-cell">{html.escape(clean_scheme_label(row["scheme_name"]))}</td>'
                    f'<td>{rank_html}</td>'
                    f'<td><div class="mx-cell {css_cls}" title="{html.escape(tooltip)}">'
                    f'<div class="mx-main">{html.escape(main_txt)}</div>'
                    f'<div class="mx-badge">{html.escape(badge_txt)}</div></div></td>'
                    f'<td>{_tier_pill_html(str(row["tier"]))}</td>'
                    f'</tr>'
                )
            parts.append("</tbody></table></div>")
            st.markdown("".join(parts), unsafe_allow_html=True)
        else:
            # All 5 categories mode: responsive fixed layout (19% AMC + 5 x 16.2% = 100%)
            sc_lookup = scorecard_df.set_index("AMC").to_dict(orient="index") if not scorecard_df.empty else {}
            ordered_amcs = scorecard_df["AMC"].tolist() if not scorecard_df.empty else []
            lookup = {(str(r["amc"]), str(r["category"])): r for _, r in filtered_df.iterrows()}

            parts = [
                '<div class="matrix-wrapper"><table class="matrix-table">'
                '<colgroup><col style="width:19%;">'
                + "".join('<col style="width:16.2%;">' for _ in CATEGORY_ORDER)
                + "</colgroup><thead><tr><th>Fund House</th>"
            ]
            parts += [f"<th>{html.escape(cat)}</th>" for cat in CATEGORY_ORDER]
            parts.append("</tr></thead><tbody>")

            for amc in ordered_amcs:
                sc = sc_lookup.get(amc, {})
                avg = sc.get("Avg Score", np.nan)
                meta = (
                    f"Avg {avg:.1f} · {sc.get('Top Quartile', 0)} top-Q"
                    if pd.notna(avg)
                    else "Unranked only"
                )
                parts.append(
                    f'<tr><td class="matrix-amc"><div class="amc-name">{html.escape(amc)}</div>'
                    f'<div class="amc-meta">{html.escape(meta)}</div></td>'
                )
                for cat in CATEGORY_ORDER:
                    row = lookup.get((amc, cat))
                    if row is None:
                        parts.append(
                            '<td><div class="mx-cell mx-grey" title="Filtered out or not offered">'
                            '<div class="mx-main">—</div><div class="mx-badge">N.A.</div></div></td>'
                        )
                        continue
                    css_cls, main_txt, badge_txt, tooltip = _matrix_cell_style_and_text(row, metric_choice)
                    parts.append(
                        f'<td><div class="mx-cell {css_cls}" title="{html.escape(tooltip)}">'
                        f'<div class="mx-main">{html.escape(main_txt)}</div>'
                        f'<div class="mx-badge">{html.escape(badge_txt)}</div></div></td>'
                    )
                parts.append("</tr>")
            parts.append("</tbody></table></div>")
            st.markdown("".join(parts), unsafe_allow_html=True)

    with st.container(key="card_scorecard"):
        sc_title = "AMC Summary Scorecard" if is_all else f"AMC Scorecard — {category_choice}"
        sc_sub = (
            "Fund houses ranked by average category-relative composite score across matched (3Y+) schemes."
            if is_all
            else f"Fund houses ordered by {category_choice} category rank and composite score."
        )
        card_header(sc_title, sc_sub)
        if scorecard_df.empty:
            st.info("No AMC data for the current selection.")
            return

        def _style_sc(row: pd.Series) -> list[str]:
            out = [""] * len(row)
            for i, col in enumerate(row.index):
                if col == "Avg Score" and pd.notna(row[col]):
                    if row[col] >= 65:
                        out[i] = TIER_STYLES["Outperformer"]
                    elif row[col] < 45:
                        out[i] = TIER_STYLES["Laggard"]
                    else:
                        out[i] = TIER_STYLES["Core"]
                if col == "Top Quartile" and row[col] > 0:
                    out[i] = "color: #047857; font-weight: 700;"
            return out

        sc_styler = (
            scorecard_df.style.apply(_style_sc, axis=1)
            .format({"Rank": fmt_rank, "Avg Score": fmt_score}, na_rep="—")
            .set_properties(subset=["Rank"], **{"text-align": "center", "font-weight": "600"})
        )
        st.dataframe(
            sc_styler,
            hide_index=True,
            width="stretch",
            height=table_height(len(scorecard_df)),
            column_config={
                "Rank": st.column_config.Column("Rank", width=62),
                "AMC": st.column_config.Column("AMC", width=190),
                "Avg Score": st.column_config.Column("Avg Score", width=96),
                "Top Quartile": st.column_config.Column("Top Quartile", width=110),
                "Core": st.column_config.Column("Core", width=70),
                "Laggard": st.column_config.Column("Laggard", width=80),
                "New (<3Y)": st.column_config.Column("New (<3Y)", width=92),
                "Funds Matched": st.column_config.Column("Funds Matched", width=116),
                "Strongest Category": st.column_config.Column("Strongest Category", width=230),
            },
        )


# ---------------------------------------------------------------------------
# Tab 3: Fund Comparison (connected to active filters)
# ---------------------------------------------------------------------------

def _chart_layout(height: int, y_title: str, **y_kwargs: Any) -> dict[str, Any]:
    return dict(
        template="plotly_white",
        height=height,
        margin=dict(l=8, r=8, t=44, b=8),
        font=dict(family=CHART_FONT, color=BODY, size=12),
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0, font=dict(size=11, color=BODY)),
        plot_bgcolor=CARD,
        paper_bgcolor=CARD,
        xaxis=dict(title="", showgrid=False, linecolor=BORDER, tickfont=dict(color=MUTED)),
        yaxis=dict(title=y_title, gridcolor="#F1F5F9", zeroline=False, tickfont=dict(color=MUTED), **y_kwargs),
    )


def render_tab_comparison(
    filtered_df: pd.DataFrame,
    nav_df: pd.DataFrame,
    calendar_df: pd.DataFrame,
    rolling_df: pd.DataFrame,
    cat_avg_df: pd.DataFrame,
    filter_sig: tuple[Any, ...],
    rf_rate: float,
) -> None:
    section_header(
        "Side-by-Side Fund Comparison",
        "Compare up to 4 schemes from your active filter selection on wealth creation, rolling consistency, calendar returns and risk.",
    )

    if filtered_df.empty:
        st.info("No schemes match the current filters. Adjust the category, fund houses, tiers or search to compare funds.")
        return

    option_rows = filtered_df.sort_values(["category", "category_rank", "amc"], na_position="last")
    available_codes = option_rows["scheme_code"].astype(int).tolist()
    code_to_label = {
        int(r["scheme_code"]): f"{clean_scheme_label(r['scheme_name'])} · {r['category']}"
        for _, r in option_rows.iterrows()
    }

    # Smart defaults from the active filtered view: prefer top 3 ranked Flexi Cap if in view, else top 3 ranked overall
    flexi_ranked = filtered_df[
        (filtered_df["category"] == DEFAULT_CATEGORY) & (filtered_df["rank_status"] == "Ranked")
    ].sort_values("category_rank")
    if not flexi_ranked.empty:
        default_codes = flexi_ranked.head(3)["scheme_code"].astype(int).tolist()
    else:
        ranked_any = filtered_df[filtered_df["rank_status"] == "Ranked"].sort_values(
            ["category_rank", "composite_score"], ascending=[True, False]
        )
        default_codes = (
            ranked_any.head(3)["scheme_code"].astype(int).tolist()
            if not ranked_any.empty
            else available_codes[:3]
        )

    # Sync comparison picker when filters change (while preserving user's manual picks across Rf slider changes)
    prev_sig = st.session_state.get("_cmp_filter_sig")
    current_picks = [c for c in st.session_state.get("compare_codes", []) if c in available_codes]
    if prev_sig != filter_sig or not current_picks:
        st.session_state["compare_codes"] = default_codes
        st.session_state["_cmp_filter_sig"] = filter_sig

    with st.container(key="card_compare_picker"):
        sel_col, tf_col = st.columns([3.2, 1.3], gap="large")
        with sel_col:
            selected_codes = st.multiselect(
                "Schemes to compare (up to 4)",
                options=available_codes,
                max_selections=4,
                format_func=lambda c: code_to_label[c],
                key="compare_codes",
            )
        with tf_col:
            timeframe = st.radio(
                "Growth timeframe",
                options=["1Y", "3Y", "5Y", "Max"],
                index=2,
                horizontal=True,
                key="compare_timeframe",
            )

    if not selected_codes:
        st.info("Select at least one scheme (2–4 recommended) to generate the comparison.")
        return

    sel_metrics = filtered_df.set_index("scheme_code").loc[selected_codes].reset_index()
    short_names = {int(r["scheme_code"]): clean_scheme_label(r["scheme_name"]) for _, r in sel_metrics.iterrows()}
    color_map = {code: CHART_COLORS[i % len(CHART_COLORS)] for i, code in enumerate(selected_codes)}

    # Chart 1 — Growth of ₹10,000
    with st.container(key="card_growth"):
        card_header("Growth of ₹10,000 Invested", f"Rebased NAV performance · {timeframe} window")
        sel_navs = nav_df[nav_df["scheme_code"].isin(selected_codes)]
        global_end = sel_navs["nav_date"].max()
        offsets = {"1Y": 1, "3Y": 3, "5Y": 5}
        if timeframe in offsets:
            start_cutoff = global_end - pd.DateOffset(years=offsets[timeframe])
        else:
            start_cutoff = sel_navs.groupby("scheme_code")["nav_date"].min().max()

        fig = go.Figure()
        partial: list[str] = []
        for code in selected_codes:
            s = sel_navs[(sel_navs["scheme_code"] == code) & (sel_navs["nav_date"] >= start_cutoff)].sort_values("nav_date")
            if s.empty:
                continue
            rebased = s["nav"] / float(s["nav"].iloc[0]) * 10_000.0
            if (s["nav_date"].iloc[0] - start_cutoff).days > 15:
                partial.append(f"{short_names[code]} (launched {s['nav_date'].iloc[0].strftime('%b %Y')})")
            fig.add_trace(
                go.Scatter(
                    x=s["nav_date"],
                    y=rebased,
                    mode="lines",
                    name=short_names[code],
                    line=dict(color=color_map[code], width=2.4),
                    customdata=(rebased / 10_000.0 - 1.0) * 100.0,
                    hovertemplate="<b>%{fullData.name}</b><br>₹%{y:,.0f} (%{customdata:+.2f}%)<extra></extra>",
                )
            )
        fig.add_hline(y=10_000, line_dash="dot", line_color="#CBD5E1", line_width=1)
        fig.update_layout(**_chart_layout(390, "Value (₹)", tickprefix="₹", tickformat=",.0f"))
        st.plotly_chart(fig, width="stretch", theme=None, config={"displayModeBar": False})
        if partial:
            st.caption(f"Rebased from launch for younger fund(s): {', '.join(partial)}.")

    c2, c3 = st.columns(2, gap="medium")
    with c2:
        with st.container(key="card_rolling"):
            card_header("3-Year Rolling Return Trajectory", "Daily 3Y rolling CAGR over the last 5 years")
            sel_roll = rolling_df[rolling_df["scheme_code"].isin(selected_codes)]
            if sel_roll.empty:
                st.info("Selected scheme(s) have under 3 years of history — no rolling trajectory yet.")
            else:
                fig_r = go.Figure()
                for code in selected_codes:
                    sr = sel_roll[sel_roll["scheme_code"] == code].sort_values("nav_date")
                    if sr.empty:
                        continue
                    fig_r.add_trace(
                        go.Scatter(
                            x=sr["nav_date"],
                            y=sr["roll_3y"],
                            mode="lines",
                            name=short_names[code],
                            line=dict(color=color_map[code], width=2),
                            hovertemplate="<b>%{fullData.name}</b><br>%{y:.2f}%<extra></extra>",
                        )
                    )
                cats = sel_metrics["category"].unique().tolist()
                if len(cats) == 1:
                    cl = cat_avg_df[(cat_avg_df["category"] == cats[0]) & (cat_avg_df["peer_count"] >= 2)].sort_values("nav_date")
                    if not cl.empty:
                        fig_r.add_trace(
                            go.Scatter(
                                x=cl["nav_date"],
                                y=cl["cat_avg_3y"],
                                mode="lines",
                                name="Category Avg",
                                line=dict(color="#94A3B8", width=1.6, dash="dash"),
                                hovertemplate="<b>Category Avg</b><br>%{y:.2f}%<extra></extra>",
                            )
                        )
                fig_r.update_layout(**_chart_layout(350, "3Y Rolling CAGR", ticksuffix="%"))
                st.plotly_chart(fig_r, width="stretch", theme=None, config={"displayModeBar": False})

    with c3:
        with st.container(key="card_calendar"):
            card_header("Calendar-Year Returns", "2021 to 2026 YTD")
            cal_cols = [
                ("ret_2021", "2021"),
                ("ret_2022", "2022"),
                ("ret_2023", "2023"),
                ("ret_2024", "2024"),
                ("ret_2025", "2025"),
                ("ret_2026_ytd", "2026 YTD"),
            ]
            sel_cal = calendar_df.set_index("scheme_code").reindex(selected_codes)
            fig_c = go.Figure()
            for code in selected_codes:
                y_vals = [
                    None if col not in sel_cal.columns or pd.isna(sel_cal.loc[code, col]) else float(sel_cal.loc[code, col])
                    for col, _ in cal_cols
                ]
                fig_c.add_trace(
                    go.Bar(
                        name=short_names[code],
                        x=[lbl for _, lbl in cal_cols],
                        y=y_vals,
                        marker=dict(color=color_map[code], cornerradius=3),
                        hovertemplate="<b>%{fullData.name}</b><br>%{x}: %{y:.2f}%<extra></extra>",
                    )
                )
            fig_c.add_hline(y=0, line_color="#CBD5E1", line_width=1)
            layout = _chart_layout(350, "Annual Return", ticksuffix="%")
            layout["hovermode"] = "closest"
            fig_c.update_layout(barmode="group", bargap=0.25, **layout)
            st.plotly_chart(fig_c, width="stretch", theme=None, config={"displayModeBar": False})

    with st.container(key="card_compare_table"):
        card_header("Metrics & Factsheet Comparison", f"Risk ratios use Rf {rf_rate:.1f}% p.a.")
        fs_flags = has_factsheet_values(sel_metrics)
        rows: list[tuple[str, Callable[[pd.Series], str]]] = [
            ("AMC", lambda r: fmt_text(r["amc"])),
            ("SEBI Category", lambda r: fmt_text(r["category"])),
            (
                "Category Rank",
                lambda r: "Unranked (<3Y)"
                if pd.isna(r["category_rank"])
                else f"{int(r['category_rank'])} of {int(r['category_peers_ranked'])}",
            ),
            ("Performance Tier", lambda r: fmt_text(r["tier"])),
            ("Composite Score (0–100)", lambda r: fmt_score(r["composite_score"])),
            ("Latest NAV", lambda r: fmt_nav(r["latest_nav"])),
            ("NAV Date", lambda r: fmt_date(r["latest_nav_date"])),
            ("Track Record", lambda r: f"{float(r['history_years']):.2f} yrs"),
            ("1M (%)", lambda r: fmt_pct(r["ret_1m"])),
            ("3M (%)", lambda r: fmt_pct(r["ret_3m"])),
            ("6M (%)", lambda r: fmt_pct(r["ret_6m"])),
            ("1Y CAGR", lambda r: fmt_pct(r["cagr_1y"])),
            ("3Y CAGR", lambda r: fmt_pct(r["cagr_3y"])),
            ("5Y CAGR", lambda r: fmt_pct(r["cagr_5y"])),
            ("10Y CAGR", lambda r: fmt_pct(r["cagr_10y"])),
            ("3Y Rolling Mean", lambda r: fmt_pct(r["roll_3y_mean"])),
            ("3Y Rolling Median", lambda r: fmt_pct(r["roll_3y_median"])),
            (
                "3Y Rolling Min / Max",
                lambda r: "—" if pd.isna(r["roll_3y_min"]) else f"{r['roll_3y_min']:.2f}% / {r['roll_3y_max']:.2f}%",
            ),
            ("% Beat Category (3Y Rolling)", lambda r: fmt_pct(r["roll_3y_beat_cat_pct"])),
            ("Volatility (3Y, ann.)", lambda r: fmt_pct(r["volatility_3y"])),
            ("Sharpe Ratio (3Y)", lambda r: fmt_ratio(r["sharpe_3y"])),
            ("Sortino Ratio (3Y)", lambda r: fmt_ratio(r["sortino_3y"])),
            ("Max Drawdown (3Y)", lambda r: fmt_pct(r["max_dd_3y"])),
        ]
        if fs_flags["aum_cr"]:
            rows.append(("AUM (₹ Cr)", lambda r: fmt_aum(r["aum_cr"])))
        if fs_flags["ter_pct"]:
            rows.append(("Expense Ratio (TER)", lambda r: fmt_pct(r["ter_pct"])))
        if fs_flags["internal_tag"]:
            rows.append(("Internal Tag", lambda r: fmt_text(r["internal_tag"])))
        if fs_flags["analyst_notes"]:
            rows.append(("Analyst Notes", lambda r: fmt_text(r["analyst_notes"])))

        comp: dict[str, list[str]] = {"Metric": [lbl for lbl, _ in rows]}
        for _, r in sel_metrics.iterrows():
            comp[short_names[int(r["scheme_code"])]] = [fn(r) for _, fn in rows]
        comp_df = pd.DataFrame(comp)

        cfg: dict[str, Any] = {"Metric": st.column_config.Column("Metric", width=230)}
        for name in comp_df.columns[1:]:
            cfg[name] = st.column_config.Column(name, width=250)
        st.dataframe(
            comp_df.style.set_properties(subset=["Metric"], **{"font-weight": "600", "color": TEXT}),
            hide_index=True,
            width="stretch",
            height=table_height(len(comp_df), 920),
            column_config=cfg,
        )


# ---------------------------------------------------------------------------
# Tab 4: Data & Methodology
# ---------------------------------------------------------------------------

def _blank_factsheet(schemes_df: pd.DataFrame) -> pd.DataFrame:
    return pd.DataFrame(
        {
            "scheme_code": schemes_df["scheme_code"].astype(int),
            "amc": schemes_df["amc"],
            "scheme_name": schemes_df["scheme_name"],
            "aum_cr": np.nan,
            "ter_pct": np.nan,
            "internal_tag": "",
            "analyst_notes": "",
        }
    )


def render_tab_data_methodology(
    schemes_df: pd.DataFrame,
    full_metrics_df: pd.DataFrame,
    active_fs: pd.DataFrame,
    rf_rate: float,
    db_mtime: float,
) -> None:
    section_header(
        "Data Management & Methodology",
        "Export the full auditable NAV workbook with live Excel formulas, refresh NAVs from MFapi.in, and inspect the scoring framework.",
    )

    # --- A. Master NAV & Audit Workbook Export ---
    with st.container(key="card_master_export"):
        card_header(
            "A. Master NAV & Audit Workbook Export",
            f"Download a self-contained 4-sheet Excel workbook covering all {len(full_metrics_df)} tracked Direct-Growth schemes, "
            f"exact lookback dates/NAVs with live Excel verification formulas, complete daily NAV history, and calendar-year returns.",
        )
        ex_l, ex_r = st.columns([2.1, 1.5], vertical_alignment="center")
        with ex_l:
            st.markdown(
                """
                <ul class="gov-list" style="margin-bottom:0;">
                    <li><strong>Summary_Metrics:</strong> Rank, Tier, 1M / 3M / 6M / 1Y–10Y returns, 3Y rolling stats, volatility, Sharpe, Sortino, Max DD &amp; score.</li>
                    <li><strong>Calculation_Audit:</strong> Exact Start Date, Start NAV, Calendar Days, Python Output &amp; <strong>live Excel formulas</strong> for every horizon and 3Y Max Drawdown.</li>
                    <li><strong>Daily_NAVs:</strong> Wide historical daily NAV matrix (newest to oldest) for independent verification.</li>
                    <li><strong>Calendar_Returns:</strong> Annual returns from 2021 through 2026 YTD.</li>
                </ul>
                """,
                unsafe_allow_html=True,
            )
        with ex_r:
            all_codes = tuple(full_metrics_df["scheme_code"].astype(int).tolist())
            fs_sig = _factsheet_signature(active_fs)
            st.download_button(
                label=f"Export Full {len(full_metrics_df)}-Fund Master NAV & Audit Workbook (.xlsx)",
                data=lambda: build_auditable_excel_workbook(
                    all_codes, rf_rate, db_mtime, fs_sig, active_fs
                ),
                file_name=f"mf_master_audit_{len(full_metrics_df)}funds_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                icon=":material/table_view:",
                width="stretch",
            )
            st.caption(f"Includes Rf = {rf_rate:.1f}% p.a. · Generated on demand and cached for instant repeat downloads.")

    # --- B. Live NAV Refresh ---
    with st.container(key="card_refresh"):
        card_header(
            "B. Live NAV Refresh",
            "Re-runs the MFapi.in discovery and NAV pipeline (fetch_data.py) and the ranking engine (compute_metrics.py). "
            "Takes about a minute because requests are politely rate-limited.",
        )
        if st.button("Refresh Latest NAVs from MFapi.in", type="secondary", icon=":material/refresh:"):
            with st.status("Refreshing NAVs and recalculating metrics…", expanded=True) as status:
                try:
                    st.write("Step 1 of 3 — Fetching latest NAV histories from MFapi.in")
                    records = fd.run_pipeline()
                    st.write(f"Verified {len(records)} active Direct-Growth schemes.")
                    st.write("Step 2 of 3 — Recomputing returns, audit trail, rolling metrics, risk ratios and ranks")
                    fm_df, _ = cm.run_metrics_engine(db_path=DB_PATH, rf_rate=cm.DEFAULT_RF_RATE)
                    st.write(f"Updated metrics & audit records for {len(fm_df)} schemes.")
                    st.write("Step 3 of 3 — Clearing cache and reloading")
                    st.cache_data.clear()
                    status.update(label="Refresh complete", state="complete", expanded=False)
                    st.rerun()
                except Exception as exc:  # noqa: BLE001
                    status.update(label="Refresh failed", state="error")
                    st.error(f"Pipeline refresh error: {exc}")

    # --- Optional: Monthly AUM / TER Factsheet Upload (tucked in expander) ---
    with st.expander("Optional: Upload Monthly AUM / TER Factsheet Data"):
        st.caption(
            "Download the pre-filled CSV template, add AUM (₹ Cr), TER (%), internal tags and analyst notes, then upload. "
            "The Category Screener, Fund Comparison, and Excel exports update automatically."
        )
        col_dl, col_up = st.columns([1, 2], gap="large")
        with col_dl:
            template_df = active_fs[FACTSHEET_COLS].copy() if not active_fs.empty else _blank_factsheet(schemes_df)
            st.download_button(
                label="Download CSV Template",
                data=template_df.to_csv(index=False).encode("utf-8"),
                file_name="monthly_factsheet.csv",
                mime="text/csv",
                icon=":material/download:",
                width="stretch",
            )
            flags = has_factsheet_values(active_fs)
            if any(flags.values()):
                aum_n = int(active_fs["aum_cr"].notna().sum())
                ter_n = int(active_fs["ter_pct"].notna().sum())
                tag_n = int(active_fs["internal_tag"].fillna("").astype(str).str.strip().ne("").sum())
                st.success(f"Loaded: {aum_n} AUM · {ter_n} TER · {tag_n} tags")
                if st.button("Clear Factsheet Data", width="stretch"):
                    blank = _blank_factsheet(schemes_df)
                    st.session_state["factsheet_df"] = normalize_factsheet_df(blank)
                    try:
                        blank.to_csv(FACTSHEET_PATH, index=False)
                    except OSError:
                        pass
                    st.cache_data.clear()
                    st.rerun()
            else:
                st.info("No factsheet data uploaded yet.")
            st.caption("Key column: scheme_code. Editable: aum_cr, ter_pct, internal_tag, analyst_notes.")

        with col_up:
            uploaded = st.file_uploader("Upload monthly factsheet CSV", type=["csv"])
            if uploaded is not None:
                sig = f"{uploaded.name}:{uploaded.size}"
                if st.session_state.get("last_uploaded_sig") != sig:
                    try:
                        raw = pd.read_csv(uploaded)
                        if "scheme_code" not in raw.columns:
                            st.error("The uploaded CSV must contain a scheme_code column.")
                        else:
                            cleaned = normalize_factsheet_df(raw)
                            matched = cleaned[cleaned["scheme_code"].isin(set(schemes_df["scheme_code"].astype(int)))]
                            base = schemes_df[["scheme_code", "amc", "scheme_name"]].copy()
                            base["scheme_code"] = base["scheme_code"].astype(int)
                            merged = normalize_factsheet_df(
                                base.merge(
                                    matched[["scheme_code", "aum_cr", "ter_pct", "internal_tag", "analyst_notes"]],
                                    on="scheme_code",
                                    how="left",
                                )
                            )
                            st.session_state["factsheet_df"] = merged
                            st.session_state["last_uploaded_sig"] = sig
                            try:
                                merged.to_csv(FACTSHEET_PATH, index=False)
                            except OSError:
                                pass
                            st.cache_data.clear()
                            st.toast(f"Merged {len(matched)} scheme rows from {uploaded.name}")
                            st.rerun()
                    except Exception as exc:  # noqa: BLE001
                        st.error(f"Could not parse the uploaded CSV: {exc}")

            if any(has_factsheet_values(active_fs).values()):
                preview = active_fs[
                    active_fs["aum_cr"].notna()
                    | active_fs["ter_pct"].notna()
                    | active_fs["internal_tag"].ne("")
                    | active_fs["analyst_notes"].ne("")
                ].copy()
                preview["scheme_name"] = preview["scheme_name"].map(clean_scheme_label)
                st.dataframe(
                    preview.drop(columns=["scheme_code"]),
                    hide_index=True,
                    width="stretch",
                    height=table_height(min(len(preview), 8)),
                    column_config={
                        "amc": st.column_config.Column("AMC", width=150),
                        "scheme_name": st.column_config.Column("Scheme", width=260),
                        "aum_cr": st.column_config.NumberColumn("AUM (₹ Cr)", format="%.0f", width=100),
                        "ter_pct": st.column_config.NumberColumn("TER (%)", format="%.2f", width=80),
                        "internal_tag": st.column_config.Column("Internal Tag", width=120),
                        "analyst_notes": st.column_config.Column("Analyst Notes", width=260),
                    },
                )

    st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

    # --- C. Scoring Methodology ---
    with st.container(key="card_method"):
        card_header(
            "C. Scoring Methodology",
            "Every scheme is scored only against peers in its own SEBI category, using 0–100 within-category percentile ranks.",
        )
        weights = [
            ("30%", "3Y Rolling Mean Return", "Average daily 3-year rolling CAGR over the trailing 5 years — compounding consistency across market cycles."),
            ("25%", "% Beat Category Average", "Share of daily 3Y rolling observations in which the scheme beat the equal-weighted SEBI category average."),
            ("25%", "3Y Sharpe Ratio", "Excess return over the risk-free rate (sidebar, default 5.9% p.a.) per unit of annualised volatility."),
            ("20%", "3Y Max Drawdown Protection", "Worst peak-to-trough fall over the trailing 3 years. Shallower drawdowns score higher."),
        ]
        cols = st.columns(4, gap="medium")
        for col, (w, t, d) in zip(cols, weights):
            col.markdown(
                f'<div class="method-card"><div class="method-weight">{w}</div>'
                f'<div class="method-title">{t}</div><div class="method-desc">{d}</div></div>',
                unsafe_allow_html=True,
            )

        f_col, g_col = st.columns([1.15, 1], gap="large")
        with f_col:
            formulas = [
                ("Short-term absolute returns (1M, 3M, 6M)",
                 "Return = ((NAV_end ÷ NAV_start) − 1) × 100",
                 "Exact 1-, 3-, and 6-month calendar look-backs matched to the nearest prior NAV within a 10-day tolerance."),
                ("Point-to-point CAGR (1Y, 3Y, 5Y, 10Y)",
                 "CAGR = ((NAV_end ÷ NAV_start) ^ (365.25 ÷ actual_days) − 1) × 100",
                 "Annualised geometric return using exact calendar days; independently verified in Calculation_Audit."),
                ("Sharpe and Sortino ratios",
                 "Sharpe = (R_3Y − Rf) ÷ σ_ann      Sortino = (R_3Y − Rf) ÷ σ_downside",
                 "Annualised volatility uses √252 daily scaling; downside deviation uses only daily returns below daily Rf."),
                ("Composite score",
                 "Score = 0.30·P(Roll Mean) + 0.25·P(% Beat) + 0.25·P(Sharpe) + 0.20·P(Max DD)",
                 "P(·) is the 0–100 percentile rank within the SEBI category. Rank 1 = highest score."),
            ]
            st.markdown('<div class="method-heading">Formulas</div>', unsafe_allow_html=True)
            for label, formula, note in formulas:
                st.markdown(
                    f'<div class="formula-box"><div class="formula-label">{html.escape(label)}</div>'
                    f'<div class="formula">{html.escape(formula)}</div>'
                    f'<div class="formula-note">{html.escape(note)}</div></div>',
                    unsafe_allow_html=True,
                )
        with g_col:
            st.markdown(
                """
                <div class="method-heading">Ranking Governance &amp; Data Provenance</div>
                <ul class="gov-list">
                    <li><strong>Minimum track record:</strong> only schemes with at least 3 years of NAV history are ranked.
                        Younger funds are labelled <strong>New (&lt;3Y)</strong> so short histories never distort rankings.</li>
                    <li><strong>Performance tiers:</strong> within each category, ranked schemes are bucketed into
                        <strong>Outperformer</strong> (top quartile), <strong>Core</strong> (middle 50%) and
                        <strong>Laggard</strong> (bottom quartile).</li>
                    <li><strong>Calendar-year returns:</strong> last trading day of the prior year to the last trading day
                        of the year; 2026 is year-to-date.</li>
                    <li><strong>Universe:</strong> each AMC's flagship active, open-ended <strong>Direct Plan – Growth</strong>
                        scheme. Regular, IDCW, ETF, index and fund-of-fund variants are excluded.</li>
                    <li><strong>Data source:</strong> official AMFI end-of-day NAVs via
                        <a href="https://www.mfapi.in/" target="_blank">MFapi.in</a>.</li>
                </ul>
                """,
                unsafe_allow_html=True,
            )


# ---------------------------------------------------------------------------
# Sidebar, Deep-Navy Header Banner & Reactive KPI Cards
# ---------------------------------------------------------------------------

def render_sidebar(schemes_df: pd.DataFrame, fund_metrics_raw: pd.DataFrame) -> tuple[float, bool]:
    with st.sidebar:
        st.markdown(
            '<div class="sb-brand">MF Analytics</div>'
            '<div class="sb-tag">Indian equity fund research desk</div>',
            unsafe_allow_html=True,
        )
        st.markdown('<div class="sb-section">Risk Settings</div>', unsafe_allow_html=True)
        rf_rate = st.slider(
            "Risk-Free Rate (% p.a.)",
            min_value=4.0,
            max_value=8.0,
            value=float(cm.DEFAULT_RF_RATE),
            step=0.1,
            format="%.1f%%",
            help="Recalculates Sharpe, Sortino, composite scores and ranks live.",
        )
        hide_new = st.toggle(
            "Hide schemes with <3Y track record",
            value=False,
            help="Removes New (<3Y) schemes across the dashboard.",
        )

        st.markdown('<div class="sb-section" style="margin-top:1.4rem;">Data Freshness</div>', unsafe_allow_html=True)
        latest_iso = str(schemes_df["latest_nav_date"].max())
        try:
            age_days = (date.today() - datetime.strptime(latest_iso, "%Y-%m-%d").date()).days
        except ValueError:
            age_days = 99
        is_fresh = age_days <= 5
        computed = (
            fmt_date(fund_metrics_raw["computed_at"].iloc[0])
            if "computed_at" in fund_metrics_raw.columns and not fund_metrics_raw.empty
            else "—"
        )
        st.markdown(
            f"""
            <div class="fresh-card">
                <div class="fresh-status"><span class="dot {'dot-green' if is_fresh else 'dot-amber'}"></span>
                    {'NAVs up to date' if is_fresh else 'Refresh recommended'}</div>
                <div class="fresh-row"><span>Latest NAV</span><span>{fmt_date(latest_iso)}</span></div>
                <div class="fresh-row"><span>Metrics computed</span><span>{computed}</span></div>
                <div class="fresh-row"><span>Universe size</span><span>{len(schemes_df)} funds</span></div>
                <div class="fresh-row"><span>Source</span><span>AMFI · MFapi.in</span></div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    return rf_rate, hide_new


def render_header_and_kpis(
    schemes_df: pd.DataFrame,
    filtered_df: pd.DataFrame,
    category_choice: str,
    all_label: str,
) -> None:
    latest_fmt = fmt_date(schemes_df["latest_nav_date"].max())
    st.markdown(
        f"""
        <div class="app-banner">
            <div>
                <div class="app-eyebrow">Mutual Fund Research</div>
                <div class="app-title">Indian Equity Fund Analytics &amp; Rankings</div>
                <div class="app-subtitle">Category-relative rankings of flagship Direct-Growth schemes across India's leading fund houses.</div>
            </div>
            <div class="header-chip"><span class="dot dot-green"></span>NAV as of {latest_fmt}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    total = len(filtered_df)
    ranked = int((filtered_df["rank_status"] == "Ranked").sum())
    amc_cnt = int(filtered_df["amc"].nunique()) if total > 0 else 0
    cat_cnt = int(filtered_df["category"].nunique()) if total > 0 else 0
    outperf = int((filtered_df["tier"] == "Outperformer").sum())

    total_amcs_universe = int(schemes_df["amc"].nunique())
    amc_sub = "All covered fund houses" if amc_cnt == total_amcs_universe else f"Filtered out of {total_amcs_universe}"
    if cat_cnt == 0:
        cat_sub = "No categories matched"
    elif category_choice != all_label:
        cat_sub = category_choice
    else:
        cat_sub = "Large · Flexi · Mid · Small · Multi"
    outperf_sub = f"Within {category_choice}" if category_choice != all_label else "Across selected categories"

    kpis = [
        ("Tracked Schemes", f"{total}", f"{ranked} ranked · {total - ranked} new (<3Y)"),
        ("AMCs Covered", f"{amc_cnt}", amc_sub),
        ("SEBI Categories", f"{cat_cnt}", cat_sub),
        ("Top-Quartile Funds", f"{outperf}", outperf_sub),
    ]
    cols = st.columns(4, gap="medium")
    for col, (label, value, sub) in zip(cols, kpis):
        col.markdown(
            f'<div class="kpi-card"><div class="kpi-label">{label}</div>'
            f'<div class="kpi-value">{value}</div><div class="kpi-sub">{html.escape(sub)}</div></div>',
            unsafe_allow_html=True,
        )


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    if not DB_PATH.exists():
        st.error("mf_data.db not found. Run fetch_data.py and compute_metrics.py first to build the database.")
        st.stop()

    db_mtime = _file_mtime(DB_PATH)
    data = load_database(db_mtime)
    schemes_df = data["schemes"]

    if "factsheet_df" not in st.session_state:
        st.session_state["factsheet_df"] = load_factsheet_from_disk(_file_mtime(FACTSHEET_PATH))
    active_fs = st.session_state["factsheet_df"]

    rf_rate, hide_new = render_sidebar(schemes_df, data["fund_metrics"])
    metrics_df = merge_with_factsheet(get_dynamic_metrics(rf_rate, db_mtime), active_fs)

    available_cats = [c for c in CATEGORY_ORDER if c in set(schemes_df["category"])]
    available_amcs = [a for a in AMC_ORDER if a in set(schemes_df["amc"])]

    # Render filter bar first in sidebar/state or read active filter values cleanly:
    # We render Header Banner + KPIs first, then Filter Bar — so read current filter widget state
    # seamlessly or compute KPIs from the rendered filter values!
    all_label = f"All Categories ({len(available_cats)})"
    default_cat = DEFAULT_CATEGORY if DEFAULT_CATEGORY in available_cats else available_cats[0]
    cur_cat = st.session_state.get("flt_category", default_cat)
    cur_amcs = [
        amc for i, amc in enumerate(available_amcs) if st.session_state.get(f"flt_amc_{i}", True)
    ]
    cur_tiers = [
        tier for i, tier in enumerate(TIER_ORDER) if st.session_state.get(f"flt_tier_{i}", True)
    ]
    cur_search = st.session_state.get("flt_search", "") or ""

    filtered_df = apply_filters(metrics_df, cur_cat, all_label, cur_amcs, cur_tiers, cur_search, hide_new)
    render_header_and_kpis(schemes_df, filtered_df, cur_cat, all_label)

    category_choice, selected_amcs, selected_tiers, all_label = render_filter_bar(available_cats, available_amcs)
    search_text = st.session_state.get("flt_search", "") or ""

    # Re-apply if widget interaction updated values on this rerun
    filtered_df = apply_filters(metrics_df, category_choice, all_label, selected_amcs, selected_tiers, search_text, hide_new)
    filter_sig = (category_choice, tuple(selected_amcs), tuple(selected_tiers), search_text.strip().lower(), hide_new)

    tab_screener, tab_matrix, tab_compare, tab_data = st.tabs(
        ["Category Screener", "Fund House Matrix", "Fund Comparison", "Data & Methodology"]
    )
    with tab_screener:
        render_tab_screener(
            filtered_df, metrics_df, category_choice, all_label, rf_rate, db_mtime, active_fs
        )
    with tab_matrix:
        render_tab_matrix(filtered_df, category_choice, all_label, rf_rate)
    with tab_compare:
        rolling_df, cat_avg_df = get_rolling_3y_data(db_mtime)
        render_tab_comparison(
            filtered_df, data["nav_history"], data["calendar_returns"], rolling_df, cat_avg_df, filter_sig, rf_rate
        )
    with tab_data:
        render_tab_data_methodology(schemes_df, metrics_df, active_fs, rf_rate, db_mtime)


if __name__ == "__main__":
    main()
