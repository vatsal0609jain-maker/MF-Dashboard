#!/usr/bin/env python3
"""
Indian Equity Mutual Fund Analytics & Ranking Dashboard (Streamlit).

Modern wealth-management UI: executive Fund House Matrix, focused category
screener, side-by-side comparator, and monthly factsheet manager powered by
MFapi.in + SQLite (`mf_data.db`). All calculations live in `compute_metrics.py`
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
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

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
CANVAS = "#F8FAFC"
CARD = "#FFFFFF"
BORDER = "#E2E8F0"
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
    background-color: #F8FAFC;
    font-family: 'Inter', -apple-system, 'Segoe UI', Roboto, sans-serif;
    color: #0F172A;
}

/* Keep content clear of Streamlit's fixed top header bar */
.block-container {
    padding-top: 4.75rem !important;
    padding-bottom: 3.5rem;
    padding-left: 2.25rem;
    padding-right: 2.25rem;
    max-width: 1440px;
}
header[data-testid="stHeader"] {
    background: rgba(248, 250, 252, 0.92);
    backdrop-filter: blur(6px);
    border-bottom: 1px solid #E2E8F0;
}

/* Hide raw dataframe hover toolbars for a cleaner table surface */
[data-testid="stElementToolbar"] { display: none !important; }

/* Captions & inline code: high contrast, no pale-green pills */
[data-testid="stCaptionContainer"], .stCaption { color: #475569 !important; }
code {
    color: #0F172A !important;
    background: #F1F5F9 !important;
    border: 1px solid #E2E8F0;
    border-radius: 4px;
    padding: 0.05rem 0.35rem;
    font-size: 0.85em;
}

/* Multiselect tags (comparison picker): soft indigo chips instead of dark pills */
span[data-baseweb="tag"] {
    background-color: #EFF6FF !important;
    border: 1px solid #BFDBFE !important;
    border-radius: 6px !important;
}
span[data-baseweb="tag"] span { color: #0F4C81 !important; font-weight: 500; }
span[data-baseweb="tag"] svg { fill: #0F4C81 !important; }

/* ---------- Header ---------- */
.app-header {
    display: flex;
    justify-content: space-between;
    align-items: flex-end;
    flex-wrap: wrap;
    gap: 1rem;
    margin-bottom: 1.75rem;
}
.app-eyebrow {
    font-size: 0.72rem;
    font-weight: 700;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    color: #0D9488;
    margin-bottom: 0.35rem;
}
.app-title {
    font-size: 1.85rem;
    font-weight: 800;
    color: #0F172A;
    letter-spacing: -0.025em;
    line-height: 1.25;
    margin: 0;
}
.app-subtitle {
    font-size: 0.95rem;
    color: #475569;
    margin-top: 0.4rem;
    line-height: 1.5;
}
.header-chip {
    display: inline-flex;
    align-items: center;
    gap: 0.5rem;
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 999px;
    padding: 0.45rem 0.95rem;
    font-size: 0.8rem;
    font-weight: 600;
    color: #334155;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
}
.dot { width: 8px; height: 8px; border-radius: 50%; display: inline-block; }
.dot-green { background: #10B981; }
.dot-amber { background: #F59E0B; }

/* ---------- KPI cards ---------- */
.kpi-card {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 14px;
    padding: 1.15rem 1.35rem;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04), 0 1px 1px rgba(15, 23, 42, 0.02);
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
    font-size: 0.74rem;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    color: #475569;
}
.kpi-value {
    font-size: 1.75rem;
    font-weight: 800;
    color: #0F172A;
    letter-spacing: -0.02em;
    margin-top: 0.35rem;
    line-height: 1.15;
}
.kpi-sub { font-size: 0.8rem; color: #475569; margin-top: 0.35rem; }

/* ---------- Filter bar ---------- */
.st-key-filter_bar {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 14px;
    padding: 1rem 1.25rem 0.85rem 1.25rem;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
    margin-top: 1.5rem;
    margin-bottom: 1.25rem;
}
.filter-label {
    font-size: 0.72rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.07em;
    color: #475569;
    margin-bottom: 0.35rem;
}
.filter-note { font-size: 0.78rem; color: #475569; margin-top: 0.4rem; }

/* ---------- Card containers ---------- */
[class*="st-key-card_"] {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 14px;
    padding: 1.35rem 1.5rem 1.25rem 1.5rem;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
    margin-bottom: 1.25rem;
}
.card-title {
    font-size: 1.05rem;
    font-weight: 700;
    color: #0F172A;
    letter-spacing: -0.01em;
    margin: 0 0 0.2rem 0;
}
.card-sub {
    font-size: 0.86rem;
    color: #475569;
    margin-bottom: 0.9rem;
    line-height: 1.5;
}
.section-title {
    font-size: 1.3rem;
    font-weight: 800;
    color: #0F172A;
    letter-spacing: -0.02em;
    margin: 0.25rem 0 0.2rem 0;
}
.section-sub {
    font-size: 0.9rem;
    color: #475569;
    margin-bottom: 1.1rem;
    line-height: 1.5;
}

/* ---------- Tabs (segmented control look) ---------- */
.stTabs [data-baseweb="tab-list"] {
    gap: 0.25rem;
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    padding: 0.35rem;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
}
.stTabs [data-baseweb="tab"] {
    height: 2.55rem;
    padding: 0 1.25rem;
    border-radius: 8px;
    background: transparent;
    color: #475569;
    font-weight: 600;
    font-size: 0.9rem;
}
.stTabs [data-baseweb="tab"]:hover { color: #0F172A; background: #F8FAFC; }
.stTabs [aria-selected="true"] {
    background: #EFF6FF !important;
    color: #0F4C81 !important;
}
.stTabs [data-baseweb="tab-highlight"],
.stTabs [data-baseweb="tab-border"] { display: none !important; }
.stTabs [data-baseweb="tab-panel"] { padding-top: 1.75rem; }

/* ---------- Fund House Matrix ---------- */
.matrix-wrapper {
    overflow-x: auto;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    background: #FFFFFF;
}
.matrix-table {
    width: 100%;
    border-collapse: separate;
    border-spacing: 0;
    font-size: 0.88rem;
}
.matrix-table th {
    background: #F8FAFC;
    color: #334155;
    font-size: 0.74rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    padding: 0.85rem 0.75rem;
    text-align: center;
    border-bottom: 1px solid #E2E8F0;
    white-space: nowrap;
}
.matrix-table th:first-child { text-align: left; padding-left: 1.1rem; }
.matrix-table td {
    padding: 0.6rem 0.5rem;
    text-align: center;
    border-bottom: 1px solid #F1F5F9;
    vertical-align: middle;
}
.matrix-table tr:last-child td { border-bottom: none; }
.matrix-amc {
    text-align: left !important;
    padding-left: 1.1rem !important;
    min-width: 200px;
    white-space: nowrap;
}
.amc-name { font-weight: 700; color: #0F172A; font-size: 0.92rem; }
.amc-meta { font-size: 0.74rem; color: #475569; margin-top: 0.15rem; }
.mx-cell {
    border-radius: 10px;
    padding: 0.55rem 0.4rem;
    min-width: 128px;
    line-height: 1.25;
}
.mx-main { font-size: 1rem; font-weight: 700; font-variant-numeric: tabular-nums; }
.mx-badge {
    display: inline-block;
    margin-top: 0.3rem;
    font-size: 0.68rem;
    font-weight: 600;
    padding: 0.12rem 0.55rem;
    border-radius: 999px;
}
.mx-green { background: #ECFDF5; color: #047857; }
.mx-green .mx-badge { background: #D1FAE5; color: #065F46; }
.mx-amber { background: #FFFBEB; color: #B45309; }
.mx-amber .mx-badge { background: #FEF3C7; color: #92400E; }
.mx-red { background: #FEF2F2; color: #B91C1C; }
.mx-red .mx-badge { background: #FEE2E2; color: #991B1B; }
.mx-grey { background: #F8FAFC; color: #64748B; }
.mx-grey .mx-main { font-weight: 600; font-size: 0.9rem; }
.mx-grey .mx-badge { background: #F1F5F9; color: #64748B; }

.legend-bar {
    display: flex;
    flex-wrap: wrap;
    gap: 1.1rem;
    align-items: center;
    font-size: 0.8rem;
    color: #334155;
    margin: 0.5rem 0 0.9rem 0;
}
.legend-pill { display: inline-flex; align-items: center; gap: 0.4rem; }
.legend-dot { width: 12px; height: 12px; border-radius: 4px; display: inline-block; }

/* ---------- Methodology ---------- */
.method-card {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    padding: 1.1rem 1.2rem;
    height: 100%;
}
.method-weight { font-size: 1.6rem; font-weight: 800; color: #0F4C81; letter-spacing: -0.02em; }
.method-title { font-size: 0.95rem; font-weight: 700; color: #0F172A; margin: 0.3rem 0 0.35rem 0; }
.method-desc { font-size: 0.84rem; color: #334155; line-height: 1.55; }
.method-heading { font-size: 1rem; font-weight: 700; color: #0F172A; margin: 1.4rem 0 0.75rem 0; }
.formula-box {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-left: 4px solid #0F4C81;
    border-radius: 10px;
    padding: 0.85rem 1.05rem;
    margin-bottom: 0.8rem;
}
.formula-label { font-size: 0.8rem; font-weight: 700; color: #0F172A; margin-bottom: 0.35rem; }
.formula {
    font-family: 'JetBrains Mono', 'SFMono-Regular', Menlo, Consolas, monospace;
    font-size: 0.86rem;
    color: #0F172A;
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 6px;
    padding: 0.5rem 0.7rem;
    overflow-x: auto;
    white-space: nowrap;
}
.formula-note { font-size: 0.8rem; color: #334155; margin-top: 0.45rem; line-height: 1.5; }
.gov-list { margin: 0; padding-left: 1.1rem; color: #334155; font-size: 0.88rem; line-height: 1.65; }
.gov-list li { margin-bottom: 0.45rem; }
.gov-list strong { color: #0F172A; }
.gov-list a { color: #0F4C81; font-weight: 600; text-decoration: none; }

/* ---------- Sidebar ---------- */
section[data-testid="stSidebar"] { background-color: #FFFFFF; }
section[data-testid="stSidebar"] .block-container { padding-top: 2rem !important; }
.sb-brand { font-size: 1.1rem; font-weight: 800; color: #0F172A; letter-spacing: -0.02em; }
.sb-tag { font-size: 0.78rem; color: #475569; margin-top: 0.15rem; margin-bottom: 1.25rem; }
.sb-section {
    font-size: 0.7rem;
    font-weight: 700;
    letter-spacing: 0.1em;
    text-transform: uppercase;
    color: #475569;
    margin: 0.5rem 0 0.6rem 0;
}
.fresh-card {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    padding: 0.9rem 1rem;
    font-size: 0.82rem;
    color: #334155;
}
.fresh-row { display: flex; justify-content: space-between; padding: 0.22rem 0; gap: 0.5rem; }
.fresh-row span:first-child { color: #475569; }
.fresh-row span:last-child { color: #0F172A; font-weight: 600; text-align: right; }
.fresh-status {
    display: flex; align-items: center; gap: 0.45rem;
    font-weight: 700; color: #0F172A; margin-bottom: 0.45rem;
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
# Cached Data Loading & Dynamic Metrics
# ---------------------------------------------------------------------------

def _file_mtime(path: Path) -> float:
    return path.stat().st_mtime if path.exists() else 0.0


@st.cache_data(show_spinner=False)
def load_database(db_mtime: float) -> dict[str, pd.DataFrame]:
    """Load all 4 SQLite tables from mf_data.db (cached by file mtime)."""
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
    finally:
        conn.close()

    nav_history["nav_date"] = pd.to_datetime(nav_history["nav_date"])
    nav_history["nav"] = nav_history["nav"].astype(float)
    return {
        "schemes": schemes,
        "nav_history": nav_history,
        "fund_metrics": fund_metrics,
        "calendar_returns": calendar_returns,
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
    compute_metrics risk + scoring functions (no calculation logic lives here).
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


# ---------------------------------------------------------------------------
# Excel Export
# ---------------------------------------------------------------------------

def build_excel_export(
    df: pd.DataFrame,
    rf_rate: float,
    category_label: str,
    selected_amcs: list[str],
) -> bytes:
    """Create a formatted Excel workbook (.xlsx) of the filtered screener view."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "MF Screener"

    fs_flags = has_factsheet_values(df)
    export_spec: list[tuple[str, str, str]] = [
        ("category_rank", "Category Rank", "rank"),
        ("tier", "Tier", "text"),
        ("amc", "AMC", "text"),
        ("scheme_name", "Scheme Name", "text"),
        ("category", "SEBI Category", "text"),
        ("cagr_1y", "1Y CAGR (%)", "pct"),
        ("cagr_3y", "3Y CAGR (%)", "pct"),
        ("cagr_5y", "5Y CAGR (%)", "pct"),
        ("roll_3y_mean", "3Y Roll Mean (%)", "pct"),
        ("roll_3y_beat_cat_pct", "% Beat Category", "pct"),
        ("sharpe_3y", "Sharpe (3Y)", "ratio"),
        ("sortino_3y", "Sortino (3Y)", "ratio"),
        ("max_dd_3y", "Max Drawdown 3Y (%)", "pct"),
        ("composite_score", "Composite Score", "score"),
    ]
    if fs_flags["aum_cr"]:
        export_spec.append(("aum_cr", "AUM (₹ Cr)", "aum"))
    if fs_flags["ter_pct"]:
        export_spec.append(("ter_pct", "TER (%)", "pct"))
    if fs_flags["internal_tag"]:
        export_spec.append(("internal_tag", "Internal Tag", "text"))

    header_fill = PatternFill("solid", fgColor="0F4C81")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    tier_fmt = {
        "Outperformer": (PatternFill("solid", fgColor="ECFDF5"), Font(name="Calibri", size=10, bold=True, color="047857")),
        "Laggard": (PatternFill("solid", fgColor="FEF2F2"), Font(name="Calibri", size=10, bold=True, color="B91C1C")),
        "New (<3Y)": (PatternFill("solid", fgColor="F1F5F9"), Font(name="Calibri", size=10, color="64748B")),
        "Core": (PatternFill("solid", fgColor="EFF6FF"), Font(name="Calibri", size=10, color="0F4C81")),
    }
    thin_side = Side(style="thin", color="E2E8F0")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    headers = [label for _, label, _ in export_spec]
    ws.append(headers)
    ws.row_dimensions[1].height = 26
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    number_formats = {"pct": '0.00"%"', "ratio": "0.00", "score": "0.0", "aum": "0", "rank": "0"}
    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        ws.row_dimensions[row_idx].height = 20
        tier = str(row.get("tier", ""))
        for col_idx, (col_key, _label, fmt_type) in enumerate(export_spec, start=1):
            val = row.get(col_key)
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.border = border
            if row_idx % 2 == 1:
                cell.fill = zebra_fill

            if fmt_type in number_formats:
                if pd.isna(val):
                    cell.value = "—"
                else:
                    cell.value = int(val) if fmt_type == "rank" else float(val)
                    cell.number_format = number_formats[fmt_type]
                cell.alignment = Alignment(
                    horizontal="center" if fmt_type == "rank" else "right", vertical="center"
                )
            else:
                cell.value = fmt_text(val)
                cell.alignment = Alignment(
                    horizontal="center" if col_key in ("tier", "internal_tag") else "left",
                    vertical="center",
                )

            if col_key in ("tier", "composite_score") and tier in tier_fmt:
                cell.fill, cell.font = tier_fmt[tier]

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(df) + 1}"
    for col_idx, (_k, label, _f) in enumerate(export_spec, start=1):
        max_len = len(label)
        for r_idx in range(2, len(df) + 2):
            v = ws.cell(row=r_idx, column=col_idx).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 60)

    meta_ws = wb.create_sheet("Export Metadata")
    meta_rows = [
        ("Report", "Indian Equity Mutual Fund Screener Export"),
        ("Generated At", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Risk-Free Rate Used", f"{rf_rate:.1f}% p.a."),
        ("Schemes Exported", len(df)),
        ("Category View", category_label),
        ("Selected AMCs", ", ".join(selected_amcs)),
        ("Source", "AMFI / MFapi.in (Direct Plan - Growth)"),
    ]
    for idx, (k, v) in enumerate(meta_rows, start=1):
        meta_ws.cell(row=idx, column=1, value=k).font = Font(bold=True, color="0F172A")
        meta_ws.cell(row=idx, column=2, value=v)
    meta_ws.column_dimensions["A"].width = 24
    meta_ws.column_dimensions["B"].width = 80

    buffer = io.BytesIO()
    wb.save(buffer)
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
    """Return a (Styler, column_config) pair for the leaderboard tables."""
    fs_flags = has_factsheet_values(df) if include_factsheet else dict.fromkeys(
        ("aum_cr", "ter_pct", "internal_tag", "analyst_notes"), False
    )
    disp_cols: dict[str, str] = {
        "category_rank": "Rank",
        "tier": "Tier",
        "amc": "AMC",
        "scheme_label": "Scheme",
        "category": "SEBI Category",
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
        "Rank": st.column_config.Column("Rank", width=62),
        "Tier": st.column_config.Column("Tier", width=118),
        "AMC": st.column_config.Column("AMC", width=170),
        "Scheme": st.column_config.Column("Scheme", width=300),
        "SEBI Category": st.column_config.Column("SEBI Category", width=136),
        "1Y CAGR": st.column_config.Column("1Y CAGR", width=88),
        "3Y CAGR": st.column_config.Column("3Y CAGR", width=88),
        "5Y CAGR": st.column_config.Column("5Y CAGR", width=88),
        "3Y Roll Mean": st.column_config.Column("3Y Roll Mean", width=110, help="Mean of daily 3Y rolling CAGR over the last 5 years"),
        "% Beat Cat": st.column_config.Column("% Beat Cat", width=96, help="% of 3Y rolling observations beating the category average"),
        "Sharpe": st.column_config.Column("Sharpe", width=74),
        "Sortino": st.column_config.Column("Sortino", width=78),
        "Max DD 3Y": st.column_config.Column("Max DD 3Y", width=98),
        "Score": st.column_config.Column("Score", width=72, help="Category-relative composite score (0–100)"),
        "AUM (₹ Cr)": st.column_config.Column("AUM (₹ Cr)", width=112),
        "TER": st.column_config.Column("TER", width=74),
        "Internal Tag": st.column_config.Column("Internal Tag", width=130),
    }
    return styler, {k: v for k, v in col_cfg.items() if k in display_df.columns}


# ---------------------------------------------------------------------------
# Filter Bar (popover checkbox menus with clean summary labels)
# ---------------------------------------------------------------------------

def _set_all(keys: list[str], value: bool) -> None:
    for k in keys:
        st.session_state[k] = value


def checkbox_menu(label: str, items: list[str], key_prefix: str, noun_plural: str) -> list[str]:
    """Compact popover checkbox menu that shows a summary label like 'All AMCs (10)'."""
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


def render_filter_bar(available_cats: list[str], available_amcs: list[str], universe_size: int) -> tuple[str, list[str], list[str], str]:
    all_label = f"All Categories (Full {universe_size}-Fund Universe)"
    cat_options = available_cats + [all_label]
    default_idx = cat_options.index(DEFAULT_CATEGORY) if DEFAULT_CATEGORY in cat_options else 0

    with st.container(key="filter_bar"):
        c1, c2, c3, c4 = st.columns([1.5, 1.15, 1.15, 1.4], gap="medium")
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
            search_text = st.text_input(
                "Search Scheme",
                placeholder="e.g. Parag Parikh, Quant, HDFC",
                label_visibility="collapsed",
                key="flt_search",
            )
        st.markdown(
            '<div class="filter-note">Category, tier and search drive the Category Screener. '
            'Fund House selection also applies to the Fund House Matrix.</div>',
            unsafe_allow_html=True,
        )
    return category_choice, selected_amcs, selected_tiers, all_label


# ---------------------------------------------------------------------------
# Tab 1: Fund House Matrix (executive overview)
# ---------------------------------------------------------------------------

def build_amc_scorecard(metrics_df: pd.DataFrame, amcs: list[str]) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for amc in amcs:
        sub = metrics_df[metrics_df["amc"] == amc]
        ranked = sub[sub["rank_status"] == "Ranked"]
        best_cat = "—"
        if not ranked.empty:
            best = ranked.sort_values(["category_rank", "composite_score"], ascending=[True, False]).iloc[0]
            best_cat = f"{best['category']} (Rank {int(best['category_rank'])})"
        rows.append(
            {
                "AMC": amc,
                "Avg Score": float(ranked["composite_score"].mean()) if not ranked.empty else np.nan,
                "Top Quartile": int((ranked["tier"] == "Outperformer").sum()),
                "Core": int((ranked["tier"] == "Core").sum()),
                "Laggard": int((ranked["tier"] == "Laggard").sum()),
                "New (<3Y)": int((sub["tier"] == "New (<3Y)").sum()),
                "Funds Tracked": len(sub),
                "Strongest Category": best_cat,
            }
        )
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df = df.sort_values(["Avg Score", "Top Quartile"], ascending=False, na_position="last").reset_index(drop=True)
    df.insert(0, "Rank", range(1, len(df) + 1))
    return df


def render_tab_matrix(metrics_df: pd.DataFrame, selected_amcs: list[str], rf_rate: float, hide_new: bool) -> None:
    section_header(
        "Fund House Matrix — Best of Every AMC",
        f"Each AMC's flagship Direct-Growth scheme in every SEBI equity category, scored only against category peers "
        f"(Rf {rf_rate:.1f}% p.a.). Hover a cell for the full scheme snapshot.",
    )

    if not selected_amcs:
        st.info("Select at least one Fund House in the filter bar to populate the matrix.")
        return

    with st.container(key="card_matrix"):
        top_l, top_r = st.columns([2.2, 1])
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
                <div class="legend-bar" style="justify-content:flex-end;margin:0.35rem 0 0 0;">
                    <span class="legend-pill"><span class="legend-dot" style="background:#D1FAE5;"></span>Top quartile / Rank 1–2</span>
                    <span class="legend-pill"><span class="legend-dot" style="background:#FEF3C7;"></span>Core</span>
                    <span class="legend-pill"><span class="legend-dot" style="background:#FEE2E2;"></span>Laggard</span>
                    <span class="legend-pill"><span class="legend-dot" style="background:#E2E8F0;"></span>New / N.A.</span>
                </div>
                """,
                unsafe_allow_html=True,
            )

        scorecard_df = build_amc_scorecard(metrics_df, selected_amcs)
        sc_lookup = scorecard_df.set_index("AMC").to_dict(orient="index") if not scorecard_df.empty else {}
        ordered_amcs = scorecard_df["AMC"].tolist() if not scorecard_df.empty else selected_amcs
        lookup = {(str(r["amc"]), str(r["category"])): r for _, r in metrics_df.iterrows()}

        parts = ['<div class="matrix-wrapper"><table class="matrix-table"><thead><tr><th>Fund House</th>']
        parts += [f"<th>{html.escape(cat)}</th>" for cat in CATEGORY_ORDER]
        parts.append("</tr></thead><tbody>")

        for amc in ordered_amcs:
            sc = sc_lookup.get(amc, {})
            avg = sc.get("Avg Score", np.nan)
            meta = (
                f"Avg score {avg:.1f} · {sc.get('Top Quartile', 0)} top-quartile"
                if pd.notna(avg)
                else "No ranked funds yet"
            )
            parts.append(
                f'<tr><td class="matrix-amc"><div class="amc-name">{html.escape(amc)}</div>'
                f'<div class="amc-meta">{html.escape(meta)}</div></td>'
            )
            for cat in CATEGORY_ORDER:
                row = lookup.get((amc, cat))
                if row is None:
                    parts.append(
                        '<td><div class="mx-cell mx-grey" title="Category not offered by this AMC">'
                        '<div class="mx-main">—</div><div class="mx-badge">Not offered</div></div></td>'
                    )
                    continue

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
                    if hide_new:
                        main_txt, badge_txt = "—", "Hidden (<3Y)"
                    elif metric_choice == "Sharpe Ratio" and pd.notna(row["sharpe_3y"]):
                        main_txt, badge_txt = fmt_ratio(row["sharpe_3y"]), f"New · {hist:.1f} yrs"
                    else:
                        main_txt, badge_txt = "New", f"{hist:.1f} yrs track record"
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
                parts.append(
                    f'<td><div class="mx-cell {css_cls}" title="{html.escape(tooltip)}">'
                    f'<div class="mx-main">{html.escape(main_txt)}</div>'
                    f'<div class="mx-badge">{html.escape(badge_txt)}</div></div></td>'
                )
            parts.append("</tr>")
        parts.append("</tbody></table></div>")
        st.markdown("".join(parts), unsafe_allow_html=True)

    with st.container(key="card_scorecard"):
        card_header(
            "AMC Summary Scorecard",
            "Fund houses ranked by average category-relative composite score across eligible (3Y+) schemes, "
            "with the count of top-quartile funds.",
        )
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
                "Funds Tracked": st.column_config.Column("Funds Tracked", width=112),
                "Strongest Category": st.column_config.Column("Strongest Category", width=230),
            },
        )


# ---------------------------------------------------------------------------
# Tab 2: Category Screener
# ---------------------------------------------------------------------------

def render_tab_screener(
    metrics_df: pd.DataFrame,
    category_choice: str,
    all_label: str,
    selected_amcs: list[str],
    selected_tiers: list[str],
    search_text: str,
    hide_new: bool,
    rf_rate: float,
) -> None:
    is_all = category_choice == all_label
    view = metrics_df.copy()
    if not is_all:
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

    title = "Full Mutual Fund Universe" if is_all else f"{category_choice} Leaderboard"
    section_header(
        title,
        f"{len(view)} scheme{'s' if len(view) != 1 else ''} shown · ranked within SEBI category · "
        f"Rf {rf_rate:.1f}% p.a. · all schemes are Direct Plan – Growth.",
    )

    with st.container(key="card_screener"):
        head_l, head_r = st.columns([3, 1.1], vertical_alignment="center")
        with head_l:
            if not view.empty and not is_all:
                ranked = view[view["rank_status"] == "Ranked"].sort_values("category_rank")
                if not ranked.empty:
                    leader = ranked.iloc[0]
                    st.markdown(
                        f'<div class="card-sub" style="margin:0;">Category leader: '
                        f'<strong style="color:#0F172A;">{html.escape(clean_scheme_label(leader["scheme_name"]))}</strong> '
                        f'· Score {fmt_score(leader["composite_score"])} · 3Y Roll Mean {fmt_pct(leader["roll_3y_mean"])}</div>',
                        unsafe_allow_html=True,
                    )
            if not any(has_factsheet_values(view).values()):
                st.caption("Upload AUM, TER and internal tags in Data & Methodology to add those columns here.")
        with head_r:
            if not view.empty:
                st.download_button(
                    label="Export to Excel",
                    data=build_excel_export(view, rf_rate, category_choice, selected_amcs),
                    file_name=f"mf_screener_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    icon=":material/download:",
                    width="stretch",
                )

        if view.empty:
            st.info("No schemes match the current filters. Adjust the category, fund houses, tiers or search.")
        else:
            styler, col_cfg = build_screener_table(view)
            st.dataframe(styler, hide_index=True, width="stretch", height=table_height(len(view)), column_config=col_cfg)

    with st.expander(f"Browse Full Mutual Fund Universe ({len(metrics_df)} Schemes)"):
        st.caption("Complete tracked universe across all 5 SEBI categories, independent of the filters above.")
        full_styler, full_cfg = build_screener_table(metrics_df, include_factsheet=False)
        st.dataframe(full_styler, hide_index=True, width="stretch", height=table_height(len(metrics_df), 620), column_config=full_cfg)


# ---------------------------------------------------------------------------
# Tab 3: Fund Comparison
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
    metrics_df: pd.DataFrame,
    nav_df: pd.DataFrame,
    calendar_df: pd.DataFrame,
    rolling_df: pd.DataFrame,
    cat_avg_df: pd.DataFrame,
    rf_rate: float,
) -> None:
    section_header(
        "Side-by-Side Fund Comparison",
        "Compare up to 4 schemes on wealth creation, rolling consistency, calendar-year returns and risk.",
    )

    option_rows = metrics_df.sort_values(["category", "category_rank", "amc"])
    code_to_label = {
        int(r["scheme_code"]): f"{clean_scheme_label(r['scheme_name'])} · {r['category']}"
        for _, r in option_rows.iterrows()
    }
    top3_flexi = (
        metrics_df[(metrics_df["category"] == "Flexi Cap Fund") & (metrics_df["rank_status"] == "Ranked")]
        .sort_values("category_rank")
        .head(3)["scheme_code"]
        .astype(int)
        .tolist()
    )
    default_codes = top3_flexi or list(code_to_label)[:3]

    with st.container(key="card_compare_picker"):
        sel_col, tf_col = st.columns([3.2, 1.3], gap="large")
        with sel_col:
            selected_codes = st.multiselect(
                "Schemes to compare (up to 4)",
                options=list(code_to_label),
                default=default_codes,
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

    sel_metrics = metrics_df.set_index("scheme_code").loc[selected_codes].reset_index()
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
        fig.update_layout(**_chart_layout(400, "Value (₹)", tickprefix="₹", tickformat=",.0f"))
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
                fig_r.update_layout(**_chart_layout(360, "3Y Rolling CAGR", ticksuffix="%"))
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
            layout = _chart_layout(360, "Annual Return", ticksuffix="%")
            layout["hovermode"] = "closest"
            fig_c.update_layout(barmode="group", bargap=0.25, **layout)
            st.plotly_chart(fig_c, width="stretch", theme=None, config={"displayModeBar": False})

    # Metrics table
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
            ("6M Return", lambda r: fmt_pct(r["ret_6m"])),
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
            height=table_height(len(comp_df), 860),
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


def render_tab_data_methodology(schemes_df: pd.DataFrame, active_fs: pd.DataFrame) -> None:
    section_header(
        "Data Management & Methodology",
        "Merge monthly factsheet data, refresh NAVs from MFapi.in, and review the transparent scoring framework.",
    )

    # --- A. Monthly Factsheet Merge ---
    with st.container(key="card_factsheet"):
        card_header(
            "A. Monthly Factsheet Merge",
            "Download the pre-filled template, add AUM (₹ Cr), TER (%), internal tags and analyst notes, then upload. "
            "The Category Screener and Fund Comparison update instantly.",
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
                    except Exception as exc:  # noqa: BLE001 - surface any parse error to the user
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

    # --- B. Live NAV Refresh ---
    with st.container(key="card_refresh"):
        card_header(
            "B. Live NAV Refresh",
            "Re-runs the MFapi.in discovery and NAV pipeline (fetch_data.py) and the ranking engine (compute_metrics.py). "
            "Takes about a minute because requests are politely rate-limited.",
        )
        if st.button("Refresh Latest NAVs from MFapi.in", type="primary", icon=":material/refresh:"):
            with st.status("Refreshing NAVs and recalculating metrics…", expanded=True) as status:
                try:
                    st.write("Step 1 of 3 — Fetching latest NAV histories from MFapi.in")
                    records = fd.run_pipeline()
                    st.write(f"Verified {len(records)} active Direct-Growth schemes.")
                    st.write("Step 2 of 3 — Recomputing returns, rolling metrics, risk ratios and ranks")
                    fm_df, _ = cm.run_metrics_engine(db_path=DB_PATH, rf_rate=cm.DEFAULT_RF_RATE)
                    st.write(f"Updated metrics for {len(fm_df)} schemes.")
                    st.write("Step 3 of 3 — Clearing cache and reloading")
                    st.cache_data.clear()
                    status.update(label="Refresh complete", state="complete", expanded=False)
                    st.rerun()
                except Exception as exc:  # noqa: BLE001
                    status.update(label="Refresh failed", state="error")
                    st.error(f"Pipeline refresh error: {exc}")

    # --- C. Methodology ---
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
                ("Point-to-point CAGR (1Y, 3Y, 5Y, 10Y)",
                 "CAGR = ((NAV_end ÷ NAV_start) ^ (365.25 ÷ actual_days) − 1) × 100",
                 "Exact calendar look-back, matched to the nearest prior NAV within a 10-day tolerance. 6M uses a simple absolute return."),
                ("Annualised volatility",
                 "σ_ann = stdev(daily returns) × √252 × 100",
                 "Computed on the trailing 3 years of daily NAVs (minimum 1 year of data)."),
                ("Sharpe and Sortino ratios",
                 "Sharpe = (R_3Y − Rf) ÷ σ_ann      Sortino = (R_3Y − Rf) ÷ σ_downside",
                 "Downside deviation uses only daily returns falling below the daily risk-free rate."),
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
                <div class="method-heading">Ranking Governance & Data Provenance</div>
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
# Sidebar & Header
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
            help="Removes New (<3Y) schemes from the screener and masks them in the matrix.",
        )

        st.markdown('<div class="sb-section" style="margin-top:1.5rem;">Data Freshness</div>', unsafe_allow_html=True)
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
                <div class="fresh-row"><span>Schemes tracked</span><span>{len(schemes_df)}</span></div>
                <div class="fresh-row"><span>Source</span><span>AMFI · MFapi.in</span></div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    return rf_rate, hide_new


def render_header_and_kpis(schemes_df: pd.DataFrame, metrics_df: pd.DataFrame) -> None:
    latest_fmt = fmt_date(schemes_df["latest_nav_date"].max())
    st.markdown(
        f"""
        <div class="app-header">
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

    total = len(schemes_df)
    ranked = int((metrics_df["rank_status"] == "Ranked").sum())
    outperf = int((metrics_df["tier"] == "Outperformer").sum())
    kpis = [
        ("Tracked Schemes", f"{total}", f"{ranked} ranked · {total - ranked} new (&lt;3Y)"),
        ("AMCs Covered", f"{schemes_df['amc'].nunique()}", "Leading Indian fund houses"),
        ("SEBI Categories", f"{schemes_df['category'].nunique()}", "Large · Flexi · Mid · Small · Multi"),
        ("Top-Quartile Funds", f"{outperf}", f"Latest NAV {latest_fmt}"),
    ]
    cols = st.columns(4, gap="medium")
    for col, (label, value, sub) in zip(cols, kpis):
        col.markdown(
            f'<div class="kpi-card"><div class="kpi-label">{label}</div>'
            f'<div class="kpi-value">{value}</div><div class="kpi-sub">{sub}</div></div>',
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

    render_header_and_kpis(schemes_df, metrics_df)

    available_cats = [c for c in CATEGORY_ORDER if c in set(schemes_df["category"])]
    available_amcs = [a for a in AMC_ORDER if a in set(schemes_df["amc"])]
    category_choice, selected_amcs, selected_tiers, all_label = render_filter_bar(
        available_cats, available_amcs, len(schemes_df)
    )
    search_text = st.session_state.get("flt_search", "") or ""

    tab_matrix, tab_screener, tab_compare, tab_data = st.tabs(
        ["Fund House Matrix", "Category Screener", "Fund Comparison", "Data & Methodology"]
    )
    with tab_matrix:
        render_tab_matrix(metrics_df, selected_amcs, rf_rate, hide_new)
    with tab_screener:
        render_tab_screener(
            metrics_df, category_choice, all_label, selected_amcs, selected_tiers, search_text, hide_new, rf_rate
        )
    with tab_compare:
        rolling_df, cat_avg_df = get_rolling_3y_data(db_mtime)
        render_tab_comparison(metrics_df, data["nav_history"], data["calendar_returns"], rolling_df, cat_avg_df, rf_rate)
    with tab_data:
        render_tab_data_methodology(schemes_df, active_fs)


if __name__ == "__main__":
    main()
