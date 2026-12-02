#!/usr/bin/env python3
"""
Indian Equity Mutual Fund Analytics & Ranking Dashboard (Streamlit).

Institutional-grade screener, fund-house matrix, side-by-side comparator,
and monthly factsheet manager powered by MFapi.in + SQLite (`mf_data.db`).
"""

from __future__ import annotations

import html
import io
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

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
    page_title="MF Analytics & Ranking Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

APP_DIR = Path(__file__).resolve().parent
DB_PATH = APP_DIR / "mf_data.db"
FACTSHEET_PATH = APP_DIR / "monthly_factsheet.csv"

CATEGORY_ORDER = list(cm.CATEGORY_ORDER)
AMC_ORDER = [a.name for a in fd.TARGET_AMCS]
TIER_ORDER = ["Outperformer", "Core", "Laggard", "New (<3Y)"]
FACTSHEET_COLS = [
    "scheme_code",
    "amc",
    "scheme_name",
    "aum_cr",
    "ter_pct",
    "internal_tag",
    "analyst_notes",
]

CHART_COLORS = ["#0F2942", "#0D9488", "#D97706", "#7C3AED"]
NAVY = "#0F2942"
MUTED_TEXT = "#5A6A85"
BORDER_COLOR = "#E2E8F0"

# ---------------------------------------------------------------------------
# Institutional Styling (Clean Light Finance Aesthetic)
# ---------------------------------------------------------------------------

CUSTOM_CSS = """
<style>
    /* Global layout refinement */
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2.5rem;
        max-width: 1480px;
    }

    /* Header block */
    .app-header {
        border-left: 4px solid #0F2942;
        padding: 0.25rem 0 0.25rem 1rem;
        margin-bottom: 1.25rem;
    }
    .app-title {
        font-size: 1.65rem;
        font-weight: 700;
        color: #0F2942;
        letter-spacing: -0.02em;
        margin: 0;
        line-height: 1.2;
    }
    .app-subtitle {
        font-size: 0.88rem;
        color: #5A6A85;
        margin: 0.25rem 0 0 0;
    }

    /* KPI Strip Cards */
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 3px solid #0F2942;
        border-radius: 8px;
        padding: 0.9rem 1.1rem;
        box-shadow: 0 1px 2px rgba(15, 41, 66, 0.04);
    }
    .kpi-label {
        font-size: 0.74rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        color: #64748B;
        margin-bottom: 0.3rem;
    }
    .kpi-value {
        font-size: 1.55rem;
        font-weight: 700;
        color: #0F2942;
        line-height: 1.15;
    }
    .kpi-sub {
        font-size: 0.76rem;
        color: #64748B;
        margin-top: 0.25rem;
    }

    /* Section Headings */
    .section-heading {
        font-size: 1.1rem;
        font-weight: 700;
        color: #0F2942;
        margin: 0.35rem 0 0.2rem 0;
    }
    .section-caption {
        font-size: 0.84rem;
        color: #64748B;
        margin-bottom: 0.9rem;
    }

    /* Tabs polish */
    .stTabs [data-baseweb="tab-list"] {
        gap: 0.5rem;
        border-bottom: 1px solid #E2E8F0;
        padding-bottom: 0;
    }
    .stTabs [data-baseweb="tab"] {
        font-size: 0.9rem;
        font-weight: 600;
        color: #475569;
        padding: 0.65rem 1.1rem;
        border-radius: 6px 6px 0 0;
    }
    .stTabs [aria-selected="true"] {
        color: #0F2942 !important;
        background-color: #F5F7FA !important;
        border-bottom: 2.5px solid #0F2942 !important;
    }

    /* Fund House Matrix Table */
    .matrix-wrapper {
        overflow-x: auto;
        border: 1px solid #E2E8F0;
        border-radius: 8px;
        background: #FFFFFF;
        margin-top: 0.5rem;
        margin-bottom: 1.25rem;
    }
    .matrix-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 0.87rem;
    }
    .matrix-table th {
        background: #0F2942;
        color: #FFFFFF;
        font-weight: 600;
        padding: 0.75rem 0.85rem;
        text-align: center;
        border-bottom: 2px solid #091B2E;
        white-space: nowrap;
    }
    .matrix-table th:first-child {
        text-align: left;
        padding-left: 1rem;
        min-width: 185px;
    }
    .matrix-table td {
        padding: 0.68rem 0.75rem;
        text-align: center;
        border-bottom: 1px solid #E2E8F0;
        border-right: 1px solid #EDF2F7;
        font-variant-numeric: tabular-nums;
    }
    .matrix-table td:last-child {
        border-right: none;
    }
    .matrix-table tr:last-child td {
        border-bottom: none;
    }
    .matrix-amc-cell {
        text-align: left !important;
        padding-left: 1rem !important;
        font-weight: 600;
        color: #1A1F36;
        background: #F8FAFC;
        white-space: nowrap;
    }
    .cell-green {
        background-color: #E6F4EA;
        color: #137333;
        font-weight: 600;
    }
    .cell-amber {
        background-color: #FEF7E0;
        color: #9A6700;
        font-weight: 500;
    }
    .cell-red {
        background-color: #FCE8E6;
        color: #C5221F;
        font-weight: 600;
    }
    .cell-grey {
        background-color: #F1F5F9;
        color: #64748B;
        font-weight: 400;
    }

    /* Legend pills */
    .legend-bar {
        display: flex;
        flex-wrap: wrap;
        gap: 0.85rem;
        align-items: center;
        font-size: 0.8rem;
        color: #475569;
        margin: 0.3rem 0 0.6rem 0;
    }
    .legend-pill {
        display: inline-flex;
        align-items: center;
        gap: 0.35rem;
    }
    .legend-dot {
        width: 12px;
        height: 12px;
        border-radius: 3px;
        display: inline-block;
        border: 1px solid rgba(0,0,0,0.08);
    }

    /* Methodology cards */
    .method-card {
        background: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-radius: 8px;
        padding: 1rem 1.15rem;
        height: 100%;
    }
    .method-weight {
        font-size: 1.4rem;
        font-weight: 700;
        color: #0F2942;
    }
    .method-title {
        font-size: 0.9rem;
        font-weight: 600;
        color: #1A1F36;
        margin: 0.2rem 0;
    }
    .method-desc {
        font-size: 0.8rem;
        color: #64748B;
        line-height: 1.4;
    }

    /* Sidebar polish */
    section[data-testid="stSidebar"] {
        background-color: #F5F7FA;
        border-right: 1px solid #E2E8F0;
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


def clean_scheme_label(name: str) -> str:
    """Trim redundant '- Direct Plan - Growth Option' suffixes for cleaner chart legends."""
    cleaned = name
    for suffix in (
        " - Direct Plan - Growth Option",
        " - Direct Plan - Growth",
        " (erstwhile Bluechip Fund)",
    ):
        cleaned = cleaned.replace(suffix, "")
    return cleaned.strip()


# ---------------------------------------------------------------------------
# Cached Data Loading & Dynamic Metrics Engine
# ---------------------------------------------------------------------------

def _file_mtime(path: Path) -> float:
    return path.stat().st_mtime if path.exists() else 0.0


@st.cache_data(show_spinner=False)
def load_database(db_mtime: float) -> dict[str, pd.DataFrame]:
    """Load all 4 SQLite tables from mf_data.db (cached by file mtime)."""
    _ = db_mtime  # cache key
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
    """Load monthly_factsheet.csv cleanly with standardized types."""
    _ = csv_mtime
    if not FACTSHEET_PATH.exists():
        return pd.DataFrame(columns=FACTSHEET_COLS)
    df = pd.read_csv(FACTSHEET_PATH)
    return normalize_factsheet_df(df)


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
    Return fund_metrics adjusted for the active Risk-Free Rate slider.
    Uses precomputed SQLite values at the default 5.9% Rf; recalculates exact
    Sharpe, Sortino, Composite Score, Category Rank, and Tier when Rf changes.
    """
    data = load_database(db_mtime)
    base_metrics = data["fund_metrics"].copy()
    if abs(rf_rate - cm.DEFAULT_RF_RATE) < 1e-6:
        return base_metrics

    nav_df = data["nav_history"]
    risk_rows: list[dict[str, Any]] = []
    for scheme_code, grp in nav_df.groupby("scheme_code", sort=False):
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
    updated = (
        updated.sort_values(by=["_cat_ord", "_rank_sort", "amc", "scheme_code"])
        .drop(columns=["_cat_ord", "_rank_sort"])
        .reset_index(drop=True)
    )
    return updated


@st.cache_data(show_spinner=False)
def get_rolling_3y_data(db_mtime: float) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Cached daily 3Y rolling return trajectories & category averages for Tab 3."""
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
    return {
        "aum_cr": "aum_cr" in df.columns and df["aum_cr"].notna().any(),
        "ter_pct": "ter_pct" in df.columns and df["ter_pct"].notna().any(),
        "internal_tag": "internal_tag" in df.columns
        and df["internal_tag"].fillna("").astype(str).str.strip().ne("").any(),
        "analyst_notes": "analyst_notes" in df.columns
        and df["analyst_notes"].fillna("").astype(str).str.strip().ne("").any(),
    }


# ---------------------------------------------------------------------------
# Excel Export Builder (Tab 1)
# ---------------------------------------------------------------------------

def build_excel_export(
    df: pd.DataFrame,
    rf_rate: float,
    selected_categories: list[str],
    selected_amcs: list[str],
) -> bytes:
    """Create a formatted institutional Excel workbook (.xlsx) with openpyxl."""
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
        ("roll_3y_beat_cat_pct", "% Beat Cat", "pct1"),
        ("sharpe_3y", "Sharpe (3Y)", "ratio"),
        ("sortino_3y", "Sortino (3Y)", "ratio"),
        ("max_dd_3y", "Max DD 3Y (%)", "pct"),
        ("composite_score", "Composite Score", "score"),
    ]
    if fs_flags["aum_cr"]:
        export_spec.append(("aum_cr", "AUM (₹ Cr)", "aum"))
    if fs_flags["ter_pct"]:
        export_spec.append(("ter_pct", "TER (%)", "pct"))
    if fs_flags["internal_tag"]:
        export_spec.append(("internal_tag", "Internal Tag", "text"))

    # Styles
    header_fill = PatternFill("solid", fgColor="0F2942")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1A1F36")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    green_fill = PatternFill("solid", fgColor="E6F4EA")
    green_font = Font(name="Calibri", size=10, bold=True, color="137333")
    red_fill = PatternFill("solid", fgColor="FCE8E6")
    red_font = Font(name="Calibri", size=10, bold=True, color="C5221F")
    grey_fill = PatternFill("solid", fgColor="F1F5F9")
    grey_font = Font(name="Calibri", size=10, color="64748B")
    thin_side = Side(style="thin", color="E2E8F0")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Header row
    headers = [label for _, label, _ in export_spec]
    ws.append(headers)
    ws.row_dimensions[1].height = 24
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    # Data rows
    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        ws.row_dimensions[row_idx].height = 20
        tier = str(row.get("tier", ""))
        is_zebra = row_idx % 2 == 1

        for col_idx, (col_key, _label, fmt_type) in enumerate(export_spec, start=1):
            val = row.get(col_key)
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.border = border
            if is_zebra:
                cell.fill = zebra_fill

            if fmt_type == "rank":
                if pd.isna(val):
                    cell.value = "—"
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.value = int(val)
                    cell.number_format = '"#"0'
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            elif fmt_type in ("pct", "pct1", "ratio", "score", "aum"):
                if pd.isna(val):
                    cell.value = "—"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.value = float(val)
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if fmt_type == "pct":
                        cell.number_format = '0.00"%"'
                    elif fmt_type == "pct1":
                        cell.number_format = '0.0"%"'
                    elif fmt_type == "ratio":
                        cell.number_format = "0.00"
                    elif fmt_type == "score":
                        cell.number_format = "0.0"
                    elif fmt_type == "aum":
                        cell.number_format = "#,##0"
            else:
                text_val = fmt_text(val)
                cell.value = text_val
                align_h = "center" if col_key in ("tier", "internal_tag") else "left"
                cell.alignment = Alignment(horizontal=align_h, vertical="center")

            # Highlight Tier & Composite Score
            if col_key in ("tier", "composite_score"):
                if tier == "Outperformer":
                    cell.fill = green_fill
                    cell.font = green_font
                elif tier == "Laggard":
                    cell.fill = red_fill
                    cell.font = red_font
                elif tier == "New (<3Y)":
                    cell.fill = grey_fill
                    cell.font = grey_font

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(df) + 1}"

    # Auto-adjust column widths
    for col_idx, (_col_key, label, _fmt_type) in enumerate(export_spec, start=1):
        max_len = len(label)
        for r_idx in range(2, len(df) + 2):
            v = ws.cell(row=r_idx, column=col_idx).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 54)

    # Metadata sheet
    meta_ws = wb.create_sheet("Export Metadata")
    meta_rows = [
        ("Report", "Indian Equity Mutual Fund Screener Export"),
        ("Generated At", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Risk-Free Rate Used", f"{rf_rate:.1f}% p.a."),
        ("Schemes Exported", len(df)),
        ("Selected Categories", ", ".join(selected_categories)),
        ("Selected AMCs", ", ".join(selected_amcs)),
        ("Source", "AMFI / MFapi.in (Direct Plan - Growth)"),
    ]
    for idx, (k, v) in enumerate(meta_rows, start=1):
        meta_ws.cell(row=idx, column=1, value=k).font = Font(bold=True, color="0F2942")
        meta_ws.cell(row=idx, column=2, value=v)
    meta_ws.column_dimensions["A"].width = 24
    meta_ws.column_dimensions["B"].width = 72

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# Tab 1: Category Screener & Leaderboard
# ---------------------------------------------------------------------------

def render_tab1_screener(
    filtered_df: pd.DataFrame,
    total_count: int,
    rf_rate: float,
    selected_categories: list[str],
    selected_amcs: list[str],
) -> None:
    st.markdown('<div class="section-heading">Category Screener & Peer Leaderboard</div>', unsafe_allow_html=True)
    st.markdown(
        f'<div class="section-caption">'
        f'Showing <strong>{len(filtered_df)}</strong> of {total_count} flagship Direct Plan - Growth schemes · '
        f'Ranked within SEBI category · Risk-Free Rate: <strong>{rf_rate:.1f}% p.a.</strong>'
        f'</div>',
        unsafe_allow_html=True,
    )

    if filtered_df.empty:
        st.info("No schemes match the current sidebar filters. Adjust your Category, AMC, or Tier selections.")
        return

    fs_flags = has_factsheet_values(filtered_df)

    # Top bar: Excel download + quick factsheet hint
    col_info, col_btn = st.columns([3, 1.3])
    with col_info:
        if not any(fs_flags.values()):
            st.caption(
                "Tip: Upload AUM (₹ Cr), TER (%), and Internal Tags in **Tab 4 (Monthly Data Upload)** "
                "to automatically display those columns here."
            )
    with col_btn:
        excel_bytes = build_excel_export(filtered_df, rf_rate, selected_categories, selected_amcs)
        st.download_button(
            label="Export Filtered View to Excel (.xlsx)",
            data=excel_bytes,
            file_name=f"mf_screener_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )

    # Build display DataFrame keeping numeric dtypes for clean column sorting
    disp_cols: dict[str, str] = {
        "category_rank": "Rank",
        "tier": "Tier",
        "amc": "AMC",
        "scheme_name": "Scheme Name",
        "category": "SEBI Category",
        "cagr_1y": "1Y CAGR",
        "cagr_3y": "3Y CAGR",
        "cagr_5y": "5Y CAGR",
        "roll_3y_mean": "3Y Roll Mean",
        "roll_3y_beat_cat_pct": "% Beat Cat",
        "sharpe_3y": "Sharpe",
        "sortino_3y": "Sortino",
        "max_dd_3y": "Max DD (3Y)",
        "composite_score": "Score",
    }
    if fs_flags["aum_cr"]:
        disp_cols["aum_cr"] = "AUM (₹ Cr)"
    if fs_flags["ter_pct"]:
        disp_cols["ter_pct"] = "TER"
    if fs_flags["internal_tag"]:
        disp_cols["internal_tag"] = "Internal Tag"

    display_df = filtered_df[list(disp_cols.keys())].rename(columns=disp_cols).copy()
    if "Internal Tag" in display_df.columns:
        display_df["Internal Tag"] = display_df["Internal Tag"].apply(fmt_text)

    # Conditional styling for Tier & Score
    def _style_row(row: pd.Series) -> list[str]:
        styles = [""] * len(row)
        tier = row["Tier"]
        for i, col_name in enumerate(row.index):
            if col_name in ("Tier", "Score"):
                if tier == "Outperformer":
                    styles[i] = "background-color: #E6F4EA; color: #137333; font-weight: 600;"
                elif tier == "Laggard":
                    styles[i] = "background-color: #FCE8E6; color: #C5221F; font-weight: 600;"
                elif tier == "New (<3Y)":
                    styles[i] = "background-color: #F1F5F9; color: #64748B;"
                elif tier == "Core":
                    styles[i] = "background-color: #EBF2FA; color: #0F2942;"
        return styles

    fmt_map: dict[str, Any] = {
        "Rank": lambda v: "—" if pd.isna(v) else f"#{int(v)}",
        "1Y CAGR": fmt_pct,
        "3Y CAGR": fmt_pct,
        "5Y CAGR": fmt_pct,
        "3Y Roll Mean": fmt_pct,
        "% Beat Cat": fmt_pct,
        "Sharpe": fmt_ratio,
        "Sortino": fmt_ratio,
        "Max DD (3Y)": fmt_pct,
        "Score": fmt_score,
    }
    if "AUM (₹ Cr)" in display_df.columns:
        fmt_map["AUM (₹ Cr)"] = fmt_aum
    if "TER" in display_df.columns:
        fmt_map["TER"] = fmt_pct

    styler = display_df.style.apply(_style_row, axis=1).format(fmt_map, na_rep="—")

    table_height = min(max(len(display_df) * 37 + 44, 240), 760)
    st.dataframe(
        styler,
        hide_index=True,
        height=table_height,
        width="stretch",
        column_config={
            "Scheme Name": st.column_config.TextColumn(width="large"),
            "AMC": st.column_config.TextColumn(width="medium"),
            "SEBI Category": st.column_config.TextColumn(width="medium"),
            "Rank": st.column_config.NumberColumn(width="small"),
            "Tier": st.column_config.TextColumn(width="small"),
        },
    )


# ---------------------------------------------------------------------------
# Tab 2: Fund House Matrix ("Best of Every AMC")
# ---------------------------------------------------------------------------

def render_tab2_matrix(full_metrics_df: pd.DataFrame, rf_rate: float) -> None:
    st.markdown('<div class="section-heading">Fund House Matrix — Best of Every AMC</div>', unsafe_allow_html=True)
    st.markdown(
        f'<div class="section-caption">'
        f'Cross-category heat matrix across all 10 Fund Houses × 5 SEBI Equity Categories '
        f'(Rf = {rf_rate:.1f}% p.a.). Hover any cell for full scheme details.'
        f'</div>',
        unsafe_allow_html=True,
    )

    metric_choice = st.radio(
        "Display Metric",
        options=[
            "Composite Score & Rank",
            "3Y CAGR (%)",
            "3Y Rolling Mean (%)",
            "Sharpe Ratio",
        ],
        horizontal=True,
        label_visibility="collapsed",
    )

    st.markdown(
        """
        <div class="legend-bar">
            <span class="legend-pill"><span class="legend-dot" style="background:#E6F4EA;"></span> Top Quartile / #1–#2</span>
            <span class="legend-pill"><span class="legend-dot" style="background:#FEF7E0;"></span> Middle (Core)</span>
            <span class="legend-pill"><span class="legend-dot" style="background:#FCE8E6;"></span> Bottom Quartile (Laggard)</span>
            <span class="legend-pill"><span class="legend-dot" style="background:#F1F5F9;"></span> New (&lt;3Y) / Not Offered</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Index lookup by (amc, category)
    lookup: dict[tuple[str, str], pd.Series] = {}
    for _, row in full_metrics_df.iterrows():
        lookup[(str(row["amc"]), str(row["category"]))] = row

    # Build AMC Scorecard first so we can order rows cleanly (or keep institutional AMC order)
    scorecard_rows: list[dict[str, Any]] = []
    for amc in AMC_ORDER:
        sub = full_metrics_df[full_metrics_df["amc"] == amc]
        ranked_sub = sub[sub["rank_status"] == "Ranked"]
        avg_score = float(ranked_sub["composite_score"].mean()) if not ranked_sub.empty else np.nan
        top_q = int((ranked_sub["tier"] == "Outperformer").sum())
        core_cnt = int((ranked_sub["tier"] == "Core").sum())
        laggard_cnt = int((ranked_sub["tier"] == "Laggard").sum())
        new_cnt = int((sub["tier"] == "New (<3Y)").sum())

        best_cat = "—"
        if not ranked_sub.empty:
            best_row = ranked_sub.sort_values(["category_rank", "composite_score"], ascending=[True, False]).iloc[0]
            best_cat = f"{best_row['category']} (#{int(best_row['category_rank'])})"

        scorecard_rows.append(
            {
                "AMC": amc,
                "Funds Tracked": len(sub),
                "Ranked (>=3Y)": len(ranked_sub),
                "Avg Composite Score": avg_score,
                "Top Quartile": top_q,
                "Core": core_cnt,
                "Laggard": laggard_cnt,
                "New (<3Y)": new_cnt,
                "Strongest Category": best_cat,
            }
        )

    scorecard_df = (
        pd.DataFrame(scorecard_rows)
        .sort_values(by=["Avg Composite Score", "Top Quartile", "Ranked (>=3Y)"], ascending=False)
        .reset_index(drop=True)
    )
    scorecard_df.insert(0, "Rank", range(1, len(scorecard_df) + 1))

    # Build HTML 10x5 matrix ordered by AMC Scorecard rank (strongest AMCs at top)
    ordered_amcs = scorecard_df["AMC"].tolist()
    html_parts = ['<div class="matrix-wrapper"><table class="matrix-table"><thead><tr><th>Fund House (AMC)</th>']
    for cat in CATEGORY_ORDER:
        html_parts.append(f"<th>{html.escape(cat)}</th>")
    html_parts.append("</tr></thead><tbody>")

    for amc in ordered_amcs:
        html_parts.append(f'<tr><td class="matrix-amc-cell">{html.escape(amc)}</td>')
        for cat in CATEGORY_ORDER:
            row = lookup.get((amc, cat))
            if row is None:
                html_parts.append('<td class="cell-grey" title="Category not offered by this AMC">—</td>')
                continue

            tier = str(row["tier"])
            rank_val = row["category_rank"]
            is_ranked = row["rank_status"] == "Ranked" and pd.notna(rank_val)

            # Color class: green = Outperformer or #1-#2, amber = Core, red = Laggard, grey = New (<3Y)
            if not is_ranked or tier == "New (<3Y)":
                css_cls = "cell-grey"
            elif tier == "Outperformer" or int(rank_val) <= 2:
                css_cls = "cell-green"
            elif tier == "Laggard":
                css_cls = "cell-red"
            else:
                css_cls = "cell-amber"

            # Cell display text
            if metric_choice == "Composite Score & Rank":
                if not is_ranked:
                    cell_text = f"New ({row['history_years']:.1f}y)"
                else:
                    cell_text = f"{row['composite_score']:.1f} (#{int(rank_val)})"
            elif metric_choice == "3Y CAGR (%)":
                cell_text = fmt_pct(row["cagr_3y"]) if pd.notna(row["cagr_3y"]) else f"New ({row['history_years']:.1f}y)"
            elif metric_choice == "3Y Rolling Mean (%)":
                cell_text = (
                    fmt_pct(row["roll_3y_mean"])
                    if pd.notna(row["roll_3y_mean"])
                    else f"New ({row['history_years']:.1f}y)"
                )
            else:  # Sharpe Ratio
                if pd.notna(row["sharpe_3y"]):
                    suffix = " *" if not is_ranked else ""
                    cell_text = f"{row['sharpe_3y']:.2f}{suffix}"
                else:
                    cell_text = f"New ({row['history_years']:.1f}y)"

            tooltip = (
                f"{row['scheme_name']} | "
                f"Rank: {'#' + str(int(rank_val)) if is_ranked else 'Unranked (<3Y)'} ({tier}) | "
                f"1Y: {fmt_pct(row['cagr_1y'])} | 3Y: {fmt_pct(row['cagr_3y'])} | "
                f"5Y: {fmt_pct(row['cagr_5y'])} | Sharpe: {fmt_ratio(row['sharpe_3y'])} | "
                f"Max DD: {fmt_pct(row['max_dd_3y'])}"
            )
            html_parts.append(
                f'<td class="{css_cls}" title="{html.escape(tooltip)}">{html.escape(cell_text)}</td>'
            )
        html_parts.append("</tr>")

    html_parts.append("</tbody></table></div>")
    st.markdown("".join(html_parts), unsafe_allow_html=True)
    if metric_choice == "Sharpe Ratio":
        st.caption("* Asterisk denotes schemes with 1Y–3Y track record (excluded from category rankings).")

    # Compact AMC Summary Scorecard
    st.markdown('<div class="section-heading" style="margin-top:0.6rem;">AMC Summary Scorecard</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-caption">Fund houses ranked by equal-weighted average composite score across eligible (≥3Y) categories.</div>',
        unsafe_allow_html=True,
    )

    def _style_scorecard(row: pd.Series) -> list[str]:
        styles = [""] * len(row)
        for i, col in enumerate(row.index):
            if col == "Avg Composite Score" and pd.notna(row[col]):
                if row[col] >= 65:
                    styles[i] = "background-color: #E6F4EA; color: #137333; font-weight: 600;"
                elif row[col] < 45:
                    styles[i] = "background-color: #FCE8E6; color: #C5221F; font-weight: 600;"
        return styles

    sc_styler = scorecard_df.style.apply(_style_scorecard, axis=1).format(
        {
            "Rank": lambda v: f"#{int(v)}",
            "Avg Composite Score": fmt_score,
        },
        na_rep="—",
    )
    st.dataframe(sc_styler, hide_index=True, width="stretch", height=392)


# ---------------------------------------------------------------------------
# Tab 3: Side-by-Side Comparison (2–4 Schemes)
# ---------------------------------------------------------------------------

def render_tab3_comparison(
    full_metrics_df: pd.DataFrame,
    nav_df: pd.DataFrame,
    calendar_df: pd.DataFrame,
    rolling_df: pd.DataFrame,
    cat_avg_df: pd.DataFrame,
    rf_rate: float,
) -> None:
    st.markdown('<div class="section-heading">Side-by-Side Fund Comparison</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-caption">'
        'Compare up to 4 mutual fund schemes across wealth growth, rolling consistency, calendar returns, and risk ratios.'
        '</div>',
        unsafe_allow_html=True,
    )

    # Build user-friendly selector labels
    option_rows = full_metrics_df.sort_values(["category", "category_rank", "amc"])
    code_to_label = {
        int(r["scheme_code"]): f"{clean_scheme_label(r['scheme_name'])} [{r['category']}]"
        for _, r in option_rows.iterrows()
    }
    all_codes = list(code_to_label.keys())

    # Default to top 3 ranked Flexi Cap schemes
    top3_flexi = (
        full_metrics_df[
            (full_metrics_df["category"] == "Flexi Cap Fund")
            & (full_metrics_df["rank_status"] == "Ranked")
        ]
        .sort_values("category_rank")
        .head(3)["scheme_code"]
        .astype(int)
        .tolist()
    )
    default_codes = top3_flexi if top3_flexi else all_codes[:3]

    sel_col, tf_col = st.columns([3.2, 1.2])
    with sel_col:
        selected_codes = st.multiselect(
            "Select 2 to 4 Schemes to Compare",
            options=all_codes,
            default=default_codes,
            max_selections=4,
            format_func=lambda c: code_to_label[c],
        )
    with tf_col:
        timeframe = st.radio(
            "Growth Timeframe",
            options=["1Y", "3Y", "5Y", "Max"],
            index=2,
            horizontal=True,
        )

    if len(selected_codes) < 1:
        st.info("Select at least 1 scheme (2–4 recommended) to generate comparative charts and metrics.")
        return

    sel_metrics = (
        full_metrics_df.set_index("scheme_code")
        .loc[selected_codes]
        .reset_index()
    )
    short_names = {
        int(r["scheme_code"]): clean_scheme_label(r["scheme_name"])
        for _, r in sel_metrics.iterrows()
    }
    color_map = {code: CHART_COLORS[i % len(CHART_COLORS)] for i, code in enumerate(selected_codes)}

    # --- Chart 1: Rebased Growth of ₹10,000 ---
    st.markdown("#### 1. Growth of ₹10,000 Invested")
    sel_navs = nav_df[nav_df["scheme_code"].isin(selected_codes)].copy()
    global_end = sel_navs["nav_date"].max()

    if timeframe == "1Y":
        start_cutoff = global_end - pd.DateOffset(years=1)
    elif timeframe == "3Y":
        start_cutoff = global_end - pd.DateOffset(years=3)
    elif timeframe == "5Y":
        start_cutoff = global_end - pd.DateOffset(years=5)
    else:
        # Max common start date across selected schemes so comparison is apples-to-apples
        earliest_per_scheme = sel_navs.groupby("scheme_code")["nav_date"].min()
        start_cutoff = earliest_per_scheme.max()

    fig_growth = go.Figure()
    partial_notes: list[str] = []

    for code in selected_codes:
        sub_nav = sel_navs[(sel_navs["scheme_code"] == code) & (sel_navs["nav_date"] >= start_cutoff)].sort_values(
            "nav_date"
        )
        if sub_nav.empty:
            continue
        base_nav = float(sub_nav["nav"].iloc[0])
        rebased = (sub_nav["nav"] / base_nav) * 10_000.0
        gain_pct = (rebased / 10_000.0 - 1.0) * 100.0

        if (sub_nav["nav_date"].iloc[0] - start_cutoff).days > 15:
            partial_notes.append(
                f"{short_names[code]} (inception {sub_nav['nav_date'].iloc[0].strftime('%b %Y')})"
            )

        fig_growth.add_trace(
            go.Scatter(
                x=sub_nav["nav_date"],
                y=rebased,
                mode="lines",
                name=short_names[code],
                line=dict(color=color_map[code], width=2.4),
                customdata=gain_pct,
                hovertemplate=(
                    "<b>%{fullData.name}</b><br>"
                    "Date: %{x|%d %b %Y}<br>"
                    "Value: ₹%{y:,.0f} (%{customdata:+.2f}%)<extra></extra>"
                ),
            )
        )

    fig_growth.add_hline(y=10_000, line_dash="dot", line_color="#94A3B8", line_width=1)
    fig_growth.update_layout(
        template="plotly_white",
        height=390,
        margin=dict(l=16, r=16, t=36, b=16),
        hovermode="x unified",
        yaxis=dict(title="Portfolio Value (₹)", tickprefix="₹", tickformat=",.0f", gridcolor="#EEF2F6"),
        xaxis=dict(title="", showgrid=False),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
    )
    st.plotly_chart(fig_growth, width="stretch")
    if partial_notes:
        st.caption(f"Note: Rebased from launch date for younger fund(s): {', '.join(partial_notes)}.")

    # --- Charts 2 & 3 side by side on wide screen ---
    c2_col, c3_col = st.columns(2, gap="large")

    # Chart 2: 3-Year Rolling Return Trajectory
    with c2_col:
        st.markdown("#### 2. 3-Year Rolling Return Trajectory (5Y Window)")
        sel_roll = rolling_df[rolling_df["scheme_code"].isin(selected_codes)].copy()

        if sel_roll.empty:
            st.info("Selected scheme(s) have less than 3 years of history — no 3Y rolling trajectory available yet.")
        else:
            fig_roll = go.Figure()
            for code in selected_codes:
                sr = sel_roll[sel_roll["scheme_code"] == code].sort_values("nav_date")
                if sr.empty:
                    continue
                fig_roll.add_trace(
                    go.Scatter(
                        x=sr["nav_date"],
                        y=sr["roll_3y"],
                        mode="lines",
                        name=short_names[code],
                        line=dict(color=color_map[code], width=2.1),
                        hovertemplate="<b>%{fullData.name}</b><br>%{x|%d %b %Y}: %{y:.2f}%<extra></extra>",
                    )
                )

            # Overlay Category Average if all selected schemes share one SEBI category
            unique_cats = sel_metrics["category"].unique().tolist()
            if len(unique_cats) == 1:
                cat_line = cat_avg_df[
                    (cat_avg_df["category"] == unique_cats[0]) & (cat_avg_df["peer_count"] >= 2)
                ].sort_values("nav_date")
                if not cat_line.empty:
                    fig_roll.add_trace(
                        go.Scatter(
                            x=cat_line["nav_date"],
                            y=cat_line["cat_avg_3y"],
                            mode="lines",
                            name=f"{unique_cats[0]} Avg",
                            line=dict(color="#64748B", width=1.8, dash="dash"),
                            hovertemplate="<b>Category Avg</b><br>%{x|%d %b %Y}: %{y:.2f}%<extra></extra>",
                        )
                    )

            fig_roll.add_hline(y=0, line_dash="dot", line_color="#CBD5E1", line_width=1)
            fig_roll.update_layout(
                template="plotly_white",
                height=370,
                margin=dict(l=12, r=12, t=36, b=16),
                hovermode="x unified",
                yaxis=dict(title="3Y Rolling CAGR (%)", ticksuffix="%", gridcolor="#EEF2F6"),
                xaxis=dict(title="", showgrid=False),
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
                plot_bgcolor="#FFFFFF",
                paper_bgcolor="#FFFFFF",
            )
            st.plotly_chart(fig_roll, width="stretch")

    # Chart 3: Calendar-Year Returns Bar Chart (2021 to 2026 YTD)
    with c3_col:
        st.markdown("#### 3. Calendar-Year Returns (2021–2026 YTD)")
        cal_cols = [
            ("ret_2021", "2021"),
            ("ret_2022", "2022"),
            ("ret_2023", "2023"),
            ("ret_2024", "2024"),
            ("ret_2025", "2025"),
            ("ret_2026_ytd", "2026 YTD"),
        ]
        sel_cal = calendar_df.set_index("scheme_code").reindex(selected_codes)

        fig_cal = go.Figure()
        for code in selected_codes:
            y_vals = [
                None if pd.isna(sel_cal.loc[code, col]) else float(sel_cal.loc[code, col])
                for col, _ in cal_cols
            ]
            text_vals = ["" if v is None else f"{v:.1f}%" for v in y_vals]
            fig_cal.add_trace(
                go.Bar(
                    name=short_names[code],
                    x=[lbl for _, lbl in cal_cols],
                    y=y_vals,
                    marker_color=color_map[code],
                    text=text_vals,
                    textposition="outside",
                    textfont=dict(size=10),
                    hovertemplate="<b>%{fullData.name}</b><br>%{x}: %{y:.2f}%<extra></extra>",
                )
            )

        fig_cal.add_hline(y=0, line_color="#94A3B8", line_width=1)
        fig_cal.update_layout(
            template="plotly_white",
            barmode="group",
            height=370,
            margin=dict(l=12, r=12, t=36, b=16),
            yaxis=dict(title="Annual Return (%)", ticksuffix="%", gridcolor="#EEF2F6"),
            xaxis=dict(title=""),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
            plot_bgcolor="#FFFFFF",
            paper_bgcolor="#FFFFFF",
        )
        st.plotly_chart(fig_cal, width="stretch")

    # --- Side-by-Side Metrics Table ---
    st.markdown("#### 4. Side-by-Side Metrics & Factsheet Comparison")
    fs_flags = has_factsheet_values(sel_metrics)

    metric_rows: list[tuple[str, Any]] = [
        ("AMC", lambda r: fmt_text(r["amc"])),
        ("SEBI Category", lambda r: fmt_text(r["category"])),
        (
            "Category Rank",
            lambda r: "Unranked (<3Y)"
            if pd.isna(r["category_rank"])
            else f"#{int(r['category_rank'])} of {int(r['category_peers_ranked'])}",
        ),
        ("Performance Tier", lambda r: fmt_text(r["tier"])),
        ("Composite Score (0–100)", lambda r: fmt_score(r["composite_score"])),
        ("Latest NAV", lambda r: fmt_nav(r["latest_nav"])),
        ("Latest NAV Date", lambda r: fmt_text(r["latest_nav_date"])),
        ("Track Record (Years)", lambda r: f"{float(r['history_years']):.2f} yrs"),
        ("6M Return (Abs)", lambda r: fmt_pct(r["ret_6m"])),
        ("1Y CAGR", lambda r: fmt_pct(r["cagr_1y"])),
        ("3Y CAGR", lambda r: fmt_pct(r["cagr_3y"])),
        ("5Y CAGR", lambda r: fmt_pct(r["cagr_5y"])),
        ("10Y CAGR", lambda r: fmt_pct(r["cagr_10y"])),
        ("3Y Rolling Mean", lambda r: fmt_pct(r["roll_3y_mean"])),
        ("3Y Rolling Median", lambda r: fmt_pct(r["roll_3y_median"])),
        ("3Y Rolling Min / Max", lambda r: "—" if pd.isna(r["roll_3y_min"]) else f"{r['roll_3y_min']:.2f}% / {r['roll_3y_max']:.2f}%"),
        ("3Y Rolling % Beat Category", lambda r: fmt_pct(r["roll_3y_beat_cat_pct"])),
        ("3Y Annualized Volatility", lambda r: fmt_pct(r["volatility_3y"])),
        (f"3Y Sharpe Ratio (Rf={rf_rate:.1f}%)", lambda r: fmt_ratio(r["sharpe_3y"])),
        (f"3Y Sortino Ratio (Rf={rf_rate:.1f}%)", lambda r: fmt_ratio(r["sortino_3y"])),
        ("3Y Max Drawdown", lambda r: fmt_pct(r["max_dd_3y"])),
    ]

    if fs_flags["aum_cr"]:
        metric_rows.append(("AUM (₹ Cr)", lambda r: fmt_aum(r["aum_cr"])))
    if fs_flags["ter_pct"]:
        metric_rows.append(("Expense Ratio (TER)", lambda r: fmt_pct(r["ter_pct"])))
    if fs_flags["internal_tag"]:
        metric_rows.append(("Internal Tag", lambda r: fmt_text(r["internal_tag"])))
    if fs_flags["analyst_notes"]:
        metric_rows.append(("Analyst Notes", lambda r: fmt_text(r["analyst_notes"])))

    comp_data: dict[str, list[str]] = {"Metric": [label for label, _ in metric_rows]}
    for _, row in sel_metrics.iterrows():
        col_title = short_names[int(row["scheme_code"])]
        comp_data[col_title] = [fn(row) for _, fn in metric_rows]

    comp_df = pd.DataFrame(comp_data)
    st.dataframe(
        comp_df,
        hide_index=True,
        width="stretch",
        height=min(len(comp_df) * 36 + 44, 780),
    )


# ---------------------------------------------------------------------------
# Tab 4: Monthly Data Upload & Methodology
# ---------------------------------------------------------------------------

def render_tab4_upload_and_methodology(
    schemes_df: pd.DataFrame,
    active_factsheet_df: pd.DataFrame,
) -> None:
    # --- Section A: Monthly Factsheet Merge ---
    st.markdown('<div class="section-heading">A. Monthly Factsheet Merge (AUM, TER & Analyst Notes)</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-caption">'
        'Download the pre-populated CSV template, fill in monthly AUM (₹ Cr), TER (%), Internal Tag, and Analyst Notes, '
        'then upload it here to update Tab 1 and Tab 3 immediately.'
        '</div>',
        unsafe_allow_html=True,
    )

    col_dl, col_up = st.columns([1.2, 2.3], gap="large")

    with col_dl:
        # Prepare clean template bytes (prefer current active factsheet so user edits aren't lost)
        if not active_factsheet_df.empty:
            template_df = active_factsheet_df[FACTSHEET_COLS].copy()
        else:
            template_df = pd.DataFrame(
                {
                    "scheme_code": schemes_df["scheme_code"],
                    "amc": schemes_df["amc"],
                    "scheme_name": schemes_df["scheme_name"],
                    "aum_cr": "",
                    "ter_pct": "",
                    "internal_tag": "",
                    "analyst_notes": "",
                }
            )
        template_csv = template_df.to_csv(index=False).encode("utf-8")

        st.download_button(
            label="Download CSV Template (monthly_factsheet.csv)",
            data=template_csv,
            file_name="monthly_factsheet.csv",
            mime="text/csv",
            width="stretch",
        )
        st.caption(
            "Required key column: `scheme_code`. Optional editable columns: `aum_cr`, `ter_pct`, `internal_tag`, `analyst_notes`."
        )

        # Status summary of currently loaded factsheet data
        flags = has_factsheet_values(active_factsheet_df)
        aum_n = int(active_factsheet_df["aum_cr"].notna().sum()) if "aum_cr" in active_factsheet_df else 0
        ter_n = int(active_factsheet_df["ter_pct"].notna().sum()) if "ter_pct" in active_factsheet_df else 0
        tag_n = (
            int(active_factsheet_df["internal_tag"].fillna("").astype(str).str.strip().ne("").sum())
            if "internal_tag" in active_factsheet_df
            else 0
        )
        if any(flags.values()):
            st.success(f"Active factsheet data: {aum_n} AUM · {ter_n} TER · {tag_n} Tags loaded.")
            if st.button("Clear Uploaded Factsheet Data", width="stretch"):
                blank = pd.DataFrame(
                    {
                        "scheme_code": schemes_df["scheme_code"],
                        "amc": schemes_df["amc"],
                        "scheme_name": schemes_df["scheme_name"],
                        "aum_cr": np.nan,
                        "ter_pct": np.nan,
                        "internal_tag": "",
                        "analyst_notes": "",
                    }
                )
                st.session_state["factsheet_df"] = blank
                try:
                    blank.to_csv(FACTSHEET_PATH, index=False)
                except OSError:
                    pass
                st.cache_data.clear()
                st.rerun()
        else:
            st.info("No monthly AUM/TER data uploaded yet. Template is ready for download.")

    with col_up:
        uploaded = st.file_uploader(
            "Upload Monthly Factsheet CSV",
            type=["csv"],
            help="Drag and drop your filled monthly_factsheet.csv file.",
        )
        if uploaded is not None:
            file_sig = f"{uploaded.name}:{uploaded.size}"
            if st.session_state.get("last_uploaded_sig") != file_sig:
                try:
                    raw_up = pd.read_csv(uploaded)
                    if "scheme_code" not in raw_up.columns:
                        st.error("Uploaded CSV must contain a `scheme_code` column.")
                    else:
                        cleaned_up = normalize_factsheet_df(raw_up)
                        valid_codes = set(schemes_df["scheme_code"].astype(int))
                        matched = cleaned_up[cleaned_up["scheme_code"].isin(valid_codes)].copy()

                        # Merge onto full universe so all 47 schemes remain in template
                        base_tpl = pd.DataFrame(
                            {
                                "scheme_code": schemes_df["scheme_code"].astype(int),
                                "amc": schemes_df["amc"],
                                "scheme_name": schemes_df["scheme_name"],
                            }
                        )
                        merged_fs = base_tpl.merge(
                            matched[["scheme_code", "aum_cr", "ter_pct", "internal_tag", "analyst_notes"]],
                            on="scheme_code",
                            how="left",
                        )
                        merged_fs = normalize_factsheet_df(merged_fs)
                        st.session_state["factsheet_df"] = merged_fs
                        st.session_state["last_uploaded_sig"] = file_sig

                        # Persist locally if filesystem is writable
                        persisted_msg = ""
                        try:
                            merged_fs.to_csv(FACTSHEET_PATH, index=False)
                            persisted_msg = " and saved to monthly_factsheet.csv"
                        except OSError:
                            persisted_msg = " (active session only; read-only filesystem)"

                        st.cache_data.clear()
                        st.success(
                            f"Merged {len(matched)} matching scheme rows{persisted_msg}. "
                            "Tab 1 and Tab 3 are now updated."
                        )
                        st.rerun()
                except Exception as exc:
                    st.error(f"Could not parse uploaded CSV: {exc}")

        if any(has_factsheet_values(active_factsheet_df).values()):
            preview = active_factsheet_df[
                active_factsheet_df["aum_cr"].notna()
                | active_factsheet_df["ter_pct"].notna()
                | active_factsheet_df["internal_tag"].ne("")
                | active_factsheet_df["analyst_notes"].ne("")
            ]
            st.dataframe(
                preview.head(10),
                hide_index=True,
                width="stretch",
                height=240,
            )

    st.divider()

    # --- Section B: Live NAV Refresh ---
    st.markdown('<div class="section-heading">B. Live NAV Refresh (MFapi.in Pipeline)</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-caption">'
        'Re-runs the automated discovery & NAV download pipeline (`fetch_data.py`) followed by the quantitative ranking engine (`compute_metrics.py`). '
        'Takes ~45 seconds due to polite rate-limiting against MFapi.in.'
        '</div>',
        unsafe_allow_html=True,
    )

    if st.button("Refresh Latest NAVs from MFapi.in", type="primary"):
        with st.status("Refreshing MFapi.in universe & recalculating quantitative metrics...", expanded=True) as status:
            try:
                st.write("Step 1/3 — Discovering & fetching latest daily NAV histories from MFapi.in...")
                records = fd.run_pipeline()
                st.write(f"Fetched & verified {len(records)} active Direct Plan - Growth schemes.")

                st.write("Step 2/3 — Recomputing point-to-point CAGRs, 3Y rolling returns, risk ratios & category ranks...")
                fm_df, _cal_df = cm.run_metrics_engine(db_path=DB_PATH, rf_rate=cm.DEFAULT_RF_RATE)
                st.write(f"Computed metrics for {len(fm_df)} schemes and updated `mf_data.db`.")

                st.write("Step 3/3 — Clearing Streamlit cache & reloading dashboard...")
                st.cache_data.clear()
                status.update(label="NAV refresh & metrics recalculation complete!", state="complete", expanded=False)
                st.rerun()
            except Exception as exc:
                status.update(label="Refresh failed — see details below.", state="error")
                st.error(f"Pipeline refresh encountered an error: {exc}")

    st.divider()

    # --- Section C: Scoring Methodology ---
    st.markdown('<div class="section-heading">C. Quantitative Scoring Methodology & Governance</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-caption">'
        'Every scheme is scored exclusively against peers within the same SEBI Equity Category using 0–100 within-category percentile ranks.'
        '</div>',
        unsafe_allow_html=True,
    )

    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.markdown(
            """
            <div class="method-card">
                <div class="method-weight">30%</div>
                <div class="method-title">3Y Rolling Mean Return</div>
                <div class="method-desc">Average daily 3-year rolling CAGR over the trailing 5-year window, measuring cycle-agnostic compounding consistency.</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with m2:
        st.markdown(
            """
            <div class="method-card">
                <div class="method-weight">25%</div>
                <div class="method-title">% Beat Category Average</div>
                <div class="method-desc">Percentage of daily 3Y rolling observations where the scheme outperformed the equal-weighted SEBI category average.</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with m3:
        st.markdown(
            """
            <div class="method-card">
                <div class="method-weight">25%</div>
                <div class="method-title">3Y Sharpe Ratio</div>
                <div class="method-desc">Risk-adjusted excess return over the configurable Risk-Free Rate (default 5.9% p.a.), divided by annualized daily volatility (√252).</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with m4:
        st.markdown(
            """
            <div class="method-card">
                <div class="method-weight">20%</div>
                <div class="method-title">3Y Max Drawdown Protection</div>
                <div class="method-desc">Worst peak-to-trough decline over the trailing 3 years. Less negative drawdowns earn higher percentile scores.</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("")
    g1, g2 = st.columns(2, gap="large")
    with g1:
        st.markdown(
            """
            **Return & Risk Formulas**
            - **Exact Calendar-Day CAGR (1Y, 3Y, 5Y, 10Y):**
              `((NAV_end / NAV_start) ^ (365.25 / actual_days) - 1) × 100`, matching the nearest prior NAV date within a 10-calendar-day tolerance.
            - **6M Return:** Simple absolute percentage return `(NAV_end / NAV_start - 1) × 100`.
            - **Sortino Ratio:** `(Annualized_Return_3Y - Rf) / Downside_Deviation_Annualized`, using daily negative excess returns below daily `Rf`.
            - **Calendar-Year Returns:** Last trading day of year `Y-1` to last trading day of year `Y` (2026 YTD up to latest NAV date).
            """
        )
    with g2:
        st.markdown(
            """
            **Ranking Governance & Data Provenance**
            - **Minimum Track Record:** Only schemes with **≥ 3 years** of NAV history are ranked; younger funds are tagged `New (<3Y)` / `Unranked (<3Y)` to avoid short-horizon distortion.
            - **Performance Tiers:** Within each SEBI category, ranked schemes are bucketed into **Outperformer** (Top Quartile, ≥75th pct), **Core** (Middle 50%), and **Laggard** (Bottom Quartile, ≤25th pct).
            - **Data Source:** Official AMFI end-of-day NAVs via [MFapi.in](https://www.mfapi.in/), strictly filtered to active open-ended **Direct Plan - Growth** schemes (excluding Regular, IDCW, Dividend, ETF, Index, and FoF variants).
            """
        )


# ---------------------------------------------------------------------------
# Main Application Flow
# ---------------------------------------------------------------------------

def main() -> None:
    if not DB_PATH.exists():
        st.error(
            "`mf_data.db` not found. Run `python3 fetch_data.py` and `python3 compute_metrics.py` first to populate the database."
        )
        st.stop()

    db_mtime = _file_mtime(DB_PATH)
    data = load_database(db_mtime)
    schemes_df = data["schemes"]
    nav_df = data["nav_history"]
    calendar_df = data["calendar_returns"]

    # Factsheet state (uploaded session data takes precedence over disk CSV)
    if "factsheet_df" not in st.session_state:
        st.session_state["factsheet_df"] = load_factsheet_from_disk(_file_mtime(FACTSHEET_PATH))
    active_factsheet_df = st.session_state["factsheet_df"]

    # --- Sidebar Controls ---
    with st.sidebar:
        st.markdown(
            '<div style="font-size:1.05rem;font-weight:700;color:#0F2942;margin-bottom:0.2rem;">'
            'Dashboard Controls</div>'
            '<div style="font-size:0.78rem;color:#64748B;margin-bottom:1rem;">'
            'Filter universe & calibrate risk-free benchmark</div>',
            unsafe_allow_html=True,
        )

        available_cats = [c for c in CATEGORY_ORDER if c in set(schemes_df["category"])]
        selected_categories = st.multiselect(
            "SEBI Category",
            options=available_cats,
            default=available_cats,
        )

        available_amcs = [a for a in AMC_ORDER if a in set(schemes_df["amc"])]
        selected_amcs = st.multiselect(
            "Fund House (AMC)",
            options=available_amcs,
            default=available_amcs,
        )

        selected_tiers = st.multiselect(
            "Performance Tier",
            options=TIER_ORDER,
            default=TIER_ORDER,
        )

        st.divider()

        rf_rate = st.slider(
            "Risk-Free Rate (% p.a.)",
            min_value=4.0,
            max_value=8.0,
            value=float(cm.DEFAULT_RF_RATE),
            step=0.1,
            format="%.1f%%",
            help="Adjusts 3Y Sharpe Ratio, Sortino Ratio, and Category Composite Scores dynamically.",
        )
        if abs(rf_rate - cm.DEFAULT_RF_RATE) >= 1e-6:
            st.caption(f"Live recalculation active (default: {cm.DEFAULT_RF_RATE:.1f}%).")

        hide_new_schemes = st.toggle(
            "Hide schemes with <3Y track record from rankings",
            value=False,
        )

        st.divider()
        st.caption("Universe: Active Open-Ended Direct Plan - Growth Equity Funds (AMFI / MFapi.in).")

    # Compute dynamic metrics for active Rf & merge factsheet columns
    dynamic_metrics_df = get_dynamic_metrics(rf_rate, db_mtime)
    full_metrics_df = merge_with_factsheet(dynamic_metrics_df, active_factsheet_df)

    # Apply sidebar filters for screener view
    filtered_df = full_metrics_df[
        full_metrics_df["category"].isin(selected_categories)
        & full_metrics_df["amc"].isin(selected_amcs)
        & full_metrics_df["tier"].isin(selected_tiers)
    ].copy()
    if hide_new_schemes:
        filtered_df = filtered_df[filtered_df["rank_status"] == "Ranked"].copy()

    # --- Header Banner ---
    st.markdown(
        """
        <div class="app-header">
            <div class="app-title">Indian Equity Mutual Fund Analytics & Ranking Dashboard</div>
            <div class="app-subtitle">
                Institutional Peer Screener · Fund House Matrix · Rolling Alpha & Risk Analytics · Direct Plan - Growth
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # --- Top KPI Strip ---
    total_schemes = len(schemes_df)
    ranked_schemes = int((full_metrics_df["rank_status"] == "Ranked").sum())
    new_schemes = total_schemes - ranked_schemes
    total_amcs = int(schemes_df["amc"].nunique())
    total_cats = int(schemes_df["category"].nunique())
    latest_nav_iso = str(schemes_df["latest_nav_date"].max())
    try:
        latest_nav_fmt = datetime.strptime(latest_nav_iso, "%Y-%m-%d").strftime("%d %b %Y")
    except ValueError:
        latest_nav_fmt = latest_nav_iso

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">Total Tracked Schemes</div>
                <div class="kpi-value">{total_schemes}</div>
                <div class="kpi-sub">{ranked_schemes} Ranked (≥3Y) · {new_schemes} New (&lt;3Y)</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with k2:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">AMCs Covered</div>
                <div class="kpi-value">{total_amcs}</div>
                <div class="kpi-sub">Flagship Indian Fund Houses</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with k3:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">SEBI Categories</div>
                <div class="kpi-value">{total_cats}</div>
                <div class="kpi-sub">Large · Flexi · Mid · Small · Multi Cap</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with k4:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">Latest NAV Date</div>
                <div class="kpi-value">{latest_nav_fmt}</div>
                <div class="kpi-sub">AMFI / MFapi.in Direct-Growth</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("<div style='height:0.9rem;'></div>", unsafe_allow_html=True)

    # --- 4 Main Tabs ---
    tab1, tab2, tab3, tab4 = st.tabs(
        [
            "Category Screener & Leaderboard",
            "Fund House Matrix",
            "Side-by-Side Comparison",
            "Monthly Data Upload & Methodology",
        ]
    )

    with tab1:
        render_tab1_screener(
            filtered_df=filtered_df,
            total_count=total_schemes,
            rf_rate=rf_rate,
            selected_categories=selected_categories,
            selected_amcs=selected_amcs,
        )

    with tab2:
        render_tab2_matrix(full_metrics_df=full_metrics_df, rf_rate=rf_rate)

    with tab3:
        rolling_df, cat_avg_df = get_rolling_3y_data(db_mtime)
        render_tab3_comparison(
            full_metrics_df=full_metrics_df,
            nav_df=nav_df,
            calendar_df=calendar_df,
            rolling_df=rolling_df,
            cat_avg_df=cat_avg_df,
            rf_rate=rf_rate,
        )

    with tab4:
        render_tab4_upload_and_methodology(
            schemes_df=schemes_df,
            active_factsheet_df=active_factsheet_df,
        )


if __name__ == "__main__":
    main()
