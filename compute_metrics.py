#!/usr/bin/env python3
"""
Quantitative Mutual Fund Metrics & Category Ranking Engine.

Reads `schemes` and `nav_history` from `mf_data.db`, computes:
  1. Point-to-point returns (6M absolute; 1Y, 3Y, 5Y, 10Y CAGR)
  2. 3-Year daily rolling returns over the trailing 5 years & % beating category average
  3. Trailing 3-Year risk & downside metrics (Volatility, Sharpe, Sortino, Max Drawdown)
  4. Calendar-year returns (2021–2025 & 2026 YTD)
  5. Category-relative composite scores (0–100), ranks, and performance tiers

Persists outputs to SQLite (`fund_metrics`, `calendar_returns`) and `metrics_summary.csv`.
All risk-adjusted & ranking functions accept configurable `rf_rate` and `weights` so
downstream UIs (e.g., Streamlit sliders) can recompute dynamically.
"""

from __future__ import annotations

import sqlite3
from datetime import datetime, timezone
from pathlib import Path
from typing import Mapping

import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# Configuration & Constants
# ---------------------------------------------------------------------------

OUTPUT_DIR = Path(__file__).resolve().parent
DB_PATH = OUTPUT_DIR / "mf_data.db"
METRICS_SUMMARY_CSV = OUTPUT_DIR / "metrics_summary.csv"

DEFAULT_RF_RATE: float = 5.9  # % p.a. (configurable for UI sliders)
TRADING_DAYS_PER_YEAR: float = 252.0
DAYS_PER_YEAR: float = 365.25
LOOKBACK_TOLERANCE_DAYS: int = 10
ROLLING_EVAL_WINDOW_YEARS: int = 5
ROLLING_HORIZON_YEARS: int = 3
RISK_WINDOW_YEARS: int = 3
MIN_RISK_DAYS: int = 365
MIN_RANK_HISTORY_YEARS: float = 3.0

CALENDAR_YEARS: tuple[int, ...] = (2021, 2022, 2023, 2024, 2025, 2026)

CATEGORY_ORDER: tuple[str, ...] = (
    "Large Cap Fund",
    "Flexi Cap Fund",
    "Mid Cap Fund",
    "Small Cap Fund",
    "Multi Cap Fund",
)

DEFAULT_SCORE_WEIGHTS: dict[str, float] = {
    "roll_3y_mean": 0.30,
    "roll_3y_beat_cat_pct": 0.25,
    "sharpe_3y": 0.25,
    "max_dd_3y": 0.20,
}


# ---------------------------------------------------------------------------
# Data Loading
# ---------------------------------------------------------------------------

def load_data(db_path: Path = DB_PATH) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Load `schemes` and chronologically sorted `nav_history` from SQLite."""
    conn = sqlite3.connect(db_path)
    try:
        schemes_df = pd.read_sql_query(
            """
            SELECT scheme_code, amc, fund_house, scheme_name, category,
                   earliest_nav_date, latest_nav_date, latest_nav,
                   total_nav_days, history_years
            FROM schemes
            ORDER BY scheme_code
            """,
            conn,
        )
        nav_df = pd.read_sql_query(
            """
            SELECT scheme_code, nav_date, nav
            FROM nav_history
            ORDER BY scheme_code, nav_date
            """,
            conn,
        )
    finally:
        conn.close()

    nav_df["nav_date"] = pd.to_datetime(nav_df["nav_date"])
    nav_df["nav"] = nav_df["nav"].astype(float)
    return schemes_df, nav_df


# ---------------------------------------------------------------------------
# Date Lookup Helper
# ---------------------------------------------------------------------------

def _to_epoch_days(dates: pd.DatetimeIndex) -> np.ndarray:
    """Convert DatetimeIndex to integer days since Unix epoch (resolution-independent)."""
    return dates.to_numpy(dtype="datetime64[D]").astype(np.int64)


def _ts_to_epoch_day(ts: pd.Timestamp) -> np.int64:
    """Convert a single Timestamp to integer days since Unix epoch."""
    return np.datetime64(ts.strftime("%Y-%m-%d"), "D").astype(np.int64)


def _find_prior_nav_index(
    date_days: np.ndarray,
    target_ts: pd.Timestamp,
    tolerance_days: int = LOOKBACK_TOLERANCE_DAYS,
) -> int | None:
    """
    Return the index of the latest date <= target_ts within `tolerance_days`.
    Returns None if no date <= target_ts exists or the gap exceeds tolerance.
    """
    target_day = _ts_to_epoch_day(target_ts)
    idx = int(np.searchsorted(date_days, target_day, side="right")) - 1
    if idx < 0:
        return None
    diff_days = int(target_day - date_days[idx])
    if diff_days <= tolerance_days:
        return idx
    return None


# ---------------------------------------------------------------------------
# 1. Point-to-Point Returns
# ---------------------------------------------------------------------------

def compute_point_to_point_returns(
    dates: pd.DatetimeIndex,
    navs: np.ndarray,
    tolerance_days: int = LOOKBACK_TOLERANCE_DAYS,
) -> dict[str, float]:
    """
    Compute 6M absolute return (%) and 1Y, 3Y, 5Y, 10Y annualized CAGR (%)
    as of the scheme's latest_nav_date.
    """
    result = {
        "ret_6m": np.nan,
        "cagr_1y": np.nan,
        "cagr_3y": np.nan,
        "cagr_5y": np.nan,
        "cagr_10y": np.nan,
    }
    if len(dates) < 2:
        return result

    date_days = _to_epoch_days(dates)
    end_ts = dates[-1]
    end_nav = float(navs[-1])

    lookbacks: tuple[tuple[str, pd.DateOffset, bool], ...] = (
        ("ret_6m", pd.DateOffset(months=6), False),
        ("cagr_1y", pd.DateOffset(years=1), True),
        ("cagr_3y", pd.DateOffset(years=3), True),
        ("cagr_5y", pd.DateOffset(years=5), True),
        ("cagr_10y", pd.DateOffset(years=10), True),
    )

    for col, offset, annualize in lookbacks:
        target_ts = end_ts - offset
        idx = _find_prior_nav_index(date_days, target_ts, tolerance_days=tolerance_days)
        if idx is None:
            continue
        start_ts = dates[idx]
        start_nav = float(navs[idx])
        actual_days = (end_ts - start_ts).days
        if start_nav <= 0 or actual_days <= 0:
            continue

        if annualize:
            val = ((end_nav / start_nav) ** (DAYS_PER_YEAR / actual_days) - 1.0) * 100.0
        else:
            val = (end_nav / start_nav - 1.0) * 100.0
        result[col] = float(val)

    return result


# ---------------------------------------------------------------------------
# 2. 3-Year Rolling Returns (over last 5Y) & Category Average Outperformance
# ---------------------------------------------------------------------------

def compute_rolling_3y_series(
    schemes_df: pd.DataFrame,
    nav_df: pd.DataFrame,
    eval_window_years: int = ROLLING_EVAL_WINDOW_YEARS,
    horizon_years: int = ROLLING_HORIZON_YEARS,
    tolerance_days: int = LOOKBACK_TOLERANCE_DAYS,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Compute daily 3Y rolling CAGR series over the last `eval_window_years` for
    every scheme with >= 3Y history, plus the equal-weighted Category Average
    3Y rolling series per trading date.

    Returns:
      - rolling_df: columns [scheme_code, category, nav_date, roll_3y, cat_avg_3y, beat_cat]
      - cat_avg_df: columns [category, nav_date, cat_avg_3y, peer_count]
    """
    cat_map = dict(zip(schemes_df["scheme_code"], schemes_df["category"]))
    frames: list[pd.DataFrame] = []

    for scheme_code, grp in nav_df.groupby("scheme_code", sort=False):
        dates = pd.DatetimeIndex(grp["nav_date"])
        navs = grp["nav"].to_numpy(dtype=float)
        if len(dates) < 2:
            continue

        end_ts = dates[-1]
        earliest_ts = dates[0]
        # Must have at least 3 years of history to produce any 3Y rolling observation
        if earliest_ts > end_ts - pd.DateOffset(years=horizon_years):
            continue

        eval_start = end_ts - pd.DateOffset(years=eval_window_years)
        eval_mask = dates >= eval_start
        eval_dates = dates[eval_mask]
        eval_navs = navs[eval_mask]
        if len(eval_dates) == 0:
            continue

        # Exact calendar lookback (date - 3Y) for every trading date in the 5Y window
        target_dates = pd.DatetimeIndex([d - pd.DateOffset(years=horizon_years) for d in eval_dates])
        date_days = _to_epoch_days(dates)
        target_days = _to_epoch_days(target_dates)

        prior_idx = np.searchsorted(date_days, target_days, side="right") - 1
        valid = prior_idx >= 0
        if not np.any(valid):
            continue

        safe_idx = np.where(valid, prior_idx, 0)
        matched_days = date_days[safe_idx]
        gap_days = target_days - matched_days
        valid &= gap_days <= tolerance_days

        if not np.any(valid):
            continue

        v_end_dates = eval_dates[valid]
        v_end_navs = eval_navs[valid]
        v_start_dates = dates[safe_idx[valid]]
        v_start_navs = navs[safe_idx[valid]]
        actual_days = (v_end_dates - v_start_dates).days.to_numpy(dtype=float)

        pos_mask = (v_start_navs > 0) & (actual_days > 0)
        if not np.any(pos_mask):
            continue

        roll_3y = (
            (v_end_navs[pos_mask] / v_start_navs[pos_mask]) ** (DAYS_PER_YEAR / actual_days[pos_mask])
            - 1.0
        ) * 100.0

        frames.append(
            pd.DataFrame(
                {
                    "scheme_code": int(scheme_code),
                    "category": cat_map.get(int(scheme_code), ""),
                    "nav_date": v_end_dates[pos_mask],
                    "roll_3y": roll_3y,
                }
            )
        )

    if not frames:
        empty_roll = pd.DataFrame(
            columns=["scheme_code", "category", "nav_date", "roll_3y", "cat_avg_3y", "beat_cat"]
        )
        empty_cat = pd.DataFrame(columns=["category", "nav_date", "cat_avg_3y", "peer_count"])
        return empty_roll, empty_cat

    rolling_df = pd.concat(frames, ignore_index=True)

    # Equal-weighted Category Average 3Y rolling return per date
    cat_avg_df = (
        rolling_df.groupby(["category", "nav_date"], as_index=False)
        .agg(cat_avg_3y=("roll_3y", "mean"), peer_count=("roll_3y", "count"))
    )

    rolling_df = rolling_df.merge(cat_avg_df, on=["category", "nav_date"], how="left")
    # Only evaluate beat_cat on dates with at least 2 peers reporting so a singleton
    # scheme isn't unfairly compared against itself.
    rolling_df["beat_cat"] = np.where(
        rolling_df["peer_count"] >= 2,
        (rolling_df["roll_3y"] > rolling_df["cat_avg_3y"]).astype(float),
        np.nan,
    )

    return rolling_df, cat_avg_df


def summarize_rolling_3y(rolling_df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate daily 3Y rolling returns into per-scheme summary statistics."""
    cols = [
        "scheme_code",
        "roll_3y_mean",
        "roll_3y_median",
        "roll_3y_min",
        "roll_3y_max",
        "roll_3y_beat_cat_pct",
        "roll_3y_obs",
    ]
    if rolling_df.empty:
        return pd.DataFrame(columns=cols)

    summary = (
        rolling_df.groupby("scheme_code", as_index=False)
        .agg(
            roll_3y_mean=("roll_3y", "mean"),
            roll_3y_median=("roll_3y", "median"),
            roll_3y_min=("roll_3y", "min"),
            roll_3y_max=("roll_3y", "max"),
            roll_3y_beat_cat_pct=("beat_cat", lambda s: float(s.dropna().mean() * 100.0) if s.notna().any() else np.nan),
            roll_3y_obs=("roll_3y", "count"),
        )
    )
    return summary[cols]


# ---------------------------------------------------------------------------
# 3. Trailing 3-Year Risk & Downside Metrics
# ---------------------------------------------------------------------------

def compute_trailing_3y_risk_metrics(
    dates: pd.DatetimeIndex,
    navs: np.ndarray,
    rf_rate: float = DEFAULT_RF_RATE,
    window_years: int = RISK_WINDOW_YEARS,
    min_days: int = MIN_RISK_DAYS,
    tolerance_days: int = LOOKBACK_TOLERANCE_DAYS,
) -> dict[str, float]:
    """
    Compute trailing 3-year annualized volatility, downside deviation,
    Sharpe ratio, Sortino ratio, and Max Drawdown (%).

    Requires at least `min_days` (1Y) of calendar history; otherwise returns NaN.
    `rf_rate` is annualized percentage (e.g., 5.9 for 5.9% p.a.).
    """
    result = {
        "ann_return_3y_window": np.nan,
        "volatility_3y": np.nan,
        "downside_dev_3y": np.nan,
        "sharpe_3y": np.nan,
        "sortino_3y": np.nan,
        "max_dd_3y": np.nan,
    }
    if len(dates) < 2:
        return result

    end_ts = dates[-1]
    date_days = _to_epoch_days(dates)
    target_start = end_ts - pd.DateOffset(years=window_years)

    # Anchor at the exact prior trading day <= (end_ts - 3Y) if available, else inception
    start_idx = _find_prior_nav_index(date_days, target_start, tolerance_days=tolerance_days)
    if start_idx is None:
        if dates[0] <= target_start:
            # Nearest date >= target_start if gap slightly exceeded tolerance
            start_idx = int(np.searchsorted(date_days, _ts_to_epoch_day(target_start), side="left"))
        else:
            start_idx = 0

    slice_dates = dates[start_idx:]
    slice_navs = navs[start_idx:]
    if len(slice_dates) < 2:
        return result
    actual_days = (slice_dates[-1] - slice_dates[0]).days
    if actual_days < min_days or len(slice_navs) < 30:
        return result

    # Annualized return over this trailing window (equals 3Y CAGR when >= 3Y history)
    start_nav = float(slice_navs[0])
    end_nav = float(slice_navs[-1])
    if start_nav <= 0 or end_nav <= 0:
        return result
    ann_return_pct = ((end_nav / start_nav) ** (DAYS_PER_YEAR / actual_days) - 1.0) * 100.0

    # Daily simple returns
    daily_returns = np.diff(slice_navs) / slice_navs[:-1]
    if len(daily_returns) < 2:
        return result

    # Annualized volatility (%)
    vol_ann_pct = float(np.std(daily_returns, ddof=1) * np.sqrt(TRADING_DAYS_PER_YEAR) * 100.0)

    # Downside deviation annualized (%) below daily risk-free rate
    rf_daily = (1.0 + rf_rate / 100.0) ** (1.0 / TRADING_DAYS_PER_YEAR) - 1.0
    excess_daily = daily_returns - rf_daily
    downside_diff = np.minimum(excess_daily, 0.0)
    downside_dev_ann_pct = float(
        np.sqrt(np.mean(downside_diff ** 2)) * np.sqrt(TRADING_DAYS_PER_YEAR) * 100.0
    )

    sharpe = (ann_return_pct - rf_rate) / vol_ann_pct if vol_ann_pct > 0 else np.nan
    sortino = (ann_return_pct - rf_rate) / downside_dev_ann_pct if downside_dev_ann_pct > 0 else np.nan

    # Max Drawdown over trailing 3Y (negative %)
    running_max = np.maximum.accumulate(slice_navs)
    drawdowns_pct = (slice_navs / running_max - 1.0) * 100.0
    max_dd_pct = float(np.min(drawdowns_pct))

    result.update(
        {
            "ann_return_3y_window": float(ann_return_pct),
            "volatility_3y": vol_ann_pct,
            "downside_dev_3y": downside_dev_ann_pct,
            "sharpe_3y": float(sharpe),
            "sortino_3y": float(sortino),
            "max_dd_3y": max_dd_pct,
        }
    )
    return result


# ---------------------------------------------------------------------------
# 4. Calendar-Year Returns (2021–2025 & 2026 YTD)
# ---------------------------------------------------------------------------

def compute_calendar_returns(
    dates: pd.DatetimeIndex,
    navs: np.ndarray,
    years: tuple[int, ...] = CALENDAR_YEARS,
) -> dict[str, float]:
    """
    Compute calendar-year return from the last trading day of (Y-1) to the last
    trading day of Y (or latest_nav_date for the current partial year).
    Leaves NaN for years before inception.
    """
    # Map each calendar year to its last available (date, nav)
    year_last: dict[int, tuple[pd.Timestamp, float]] = {}
    for ts, nav_val in zip(dates, navs):
        year_last[ts.year] = (ts, float(nav_val))

    latest_year = dates[-1].year if len(dates) > 0 else max(years)
    out: dict[str, float] = {}
    for yr in years:
        col = f"ret_{yr}_ytd" if yr == latest_year else f"ret_{yr}"
        prev_entry = year_last.get(yr - 1)
        curr_entry = year_last.get(yr)
        if prev_entry is None or curr_entry is None:
            out[col] = np.nan
            continue

        prev_ts, prev_nav = prev_entry
        _, curr_nav = curr_entry
        # Sanity check: prev_entry must genuinely be near end of (yr - 1)
        if prev_ts.month != 12 or prev_nav <= 0:
            out[col] = np.nan
            continue

        out[col] = float((curr_nav / prev_nav - 1.0) * 100.0)

    return out


# ---------------------------------------------------------------------------
# 5. Category-Relative Composite Score (0–100), Ranks & Tiers
# ---------------------------------------------------------------------------

def _percentile_rank_0_to_100(series: pd.Series) -> pd.Series:
    """
    Convert a numeric series to 0–100 percentile ranks (higher value = higher score).
    Uses (rank - 1) / (N - 1) * 100 so scores span [0, 100] cleanly across peer sizes.
    """
    n = int(series.notna().sum())
    if n == 0:
        return pd.Series(np.nan, index=series.index)
    if n == 1:
        return pd.Series(np.where(series.notna(), 50.0, np.nan), index=series.index)
    ranks = series.rank(method="average", ascending=True)
    return (ranks - 1.0) / (n - 1.0) * 100.0


def compute_category_scores_and_ranks(
    metrics_df: pd.DataFrame,
    weights: Mapping[str, float] = DEFAULT_SCORE_WEIGHTS,
) -> pd.DataFrame:
    """
    Score and rank schemes ONLY against peers in the same SEBI category.
    Schemes with < 3Y history are marked `Unranked (<3Y)` / tier `New (<3Y)`.
    """
    df = metrics_df.copy()

    # Normalize weights defensively in case custom UI weights don't sum to 1.0
    total_w = sum(weights.values())
    norm_w = {k: v / total_w for k, v in weights.items()}

    # Eligibility: >= 3 years of history AND all 4 scoring metrics available
    required_cols = list(norm_w.keys())
    has_3y = (df["history_years"] >= MIN_RANK_HISTORY_YEARS) & df["cagr_3y"].notna()
    has_all_inputs = df[required_cols].notna().all(axis=1)
    eligible = has_3y & has_all_inputs

    df["rank_status"] = np.where(eligible, "Ranked", "Unranked (<3Y)")
    df["pct_roll_3y_mean"] = np.nan
    df["pct_roll_3y_beat"] = np.nan
    df["pct_sharpe_3y"] = np.nan
    df["pct_max_dd_3y"] = np.nan
    df["composite_score"] = np.nan
    df["category_rank"] = np.nan
    df["category_peers_ranked"] = 0
    df["tier"] = "New (<3Y)"

    for _cat, cat_idx in df.groupby("category").groups.items():
        ranked_idx = df.loc[cat_idx].index[eligible.loc[cat_idx]]
        n_ranked = len(ranked_idx)
        df.loc[cat_idx, "category_peers_ranked"] = n_ranked
        if n_ranked == 0:
            continue

        sub = df.loc[ranked_idx]
        p_roll_mean = _percentile_rank_0_to_100(sub["roll_3y_mean"])
        p_roll_beat = _percentile_rank_0_to_100(sub["roll_3y_beat_cat_pct"])
        p_sharpe = _percentile_rank_0_to_100(sub["sharpe_3y"])
        # Max drawdown is negative (e.g. -12% > -25%), so higher = better protection
        p_max_dd = _percentile_rank_0_to_100(sub["max_dd_3y"])

        composite = (
            norm_w["roll_3y_mean"] * p_roll_mean
            + norm_w["roll_3y_beat_cat_pct"] * p_roll_beat
            + norm_w["sharpe_3y"] * p_sharpe
            + norm_w["max_dd_3y"] * p_max_dd
        )

        # Rank 1 = highest composite score; tie-break by roll_3y_mean then sharpe_3y
        order_df = pd.DataFrame(
            {
                "composite": composite,
                "roll_3y_mean": sub["roll_3y_mean"],
                "sharpe_3y": sub["sharpe_3y"],
            },
            index=ranked_idx,
        ).sort_values(by=["composite", "roll_3y_mean", "sharpe_3y"], ascending=False)

        ranks = pd.Series(range(1, n_ranked + 1), index=order_df.index, dtype=float)

        # Quartile tiers within category (Top 25% Outperformer, Middle 50% Core, Bottom 25% Laggard)
        q75 = float(np.percentile(composite, 75))
        q25 = float(np.percentile(composite, 25))
        tiers = pd.Series("Core", index=ranked_idx)
        tiers[composite >= q75] = "Outperformer"
        tiers[composite <= q25] = "Laggard"

        df.loc[ranked_idx, "pct_roll_3y_mean"] = p_roll_mean
        df.loc[ranked_idx, "pct_roll_3y_beat"] = p_roll_beat
        df.loc[ranked_idx, "pct_sharpe_3y"] = p_sharpe
        df.loc[ranked_idx, "pct_max_dd_3y"] = p_max_dd
        df.loc[ranked_idx, "composite_score"] = composite
        df.loc[ranked_idx, "category_rank"] = ranks
        df.loc[ranked_idx, "tier"] = tiers

    return df


# ---------------------------------------------------------------------------
# End-to-End Reusable Calculation Function (Supports Dynamic Rf / Weights)
# ---------------------------------------------------------------------------

def compute_all_metrics(
    schemes_df: pd.DataFrame,
    nav_df: pd.DataFrame,
    rf_rate: float = DEFAULT_RF_RATE,
    weights: Mapping[str, float] = DEFAULT_SCORE_WEIGHTS,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Compute full `fund_metrics`, `calendar_returns`, and daily `rolling_3y` DataFrames
    for a given `rf_rate` (% p.a.) and scoring `weights`.
    """
    rolling_df, _cat_avg_df = compute_rolling_3y_series(schemes_df, nav_df)
    roll_summary_df = summarize_rolling_3y(rolling_df)

    p2p_rows: list[dict[str, float | int]] = []
    risk_rows: list[dict[str, float | int]] = []
    cal_rows: list[dict[str, float | int | str]] = []

    scheme_meta_map = schemes_df.set_index("scheme_code").to_dict(orient="index")

    for scheme_code, grp in nav_df.groupby("scheme_code", sort=False):
        code = int(scheme_code)
        dates = pd.DatetimeIndex(grp["nav_date"])
        navs = grp["nav"].to_numpy(dtype=float)

        p2p = compute_point_to_point_returns(dates, navs)
        p2p["scheme_code"] = code
        p2p_rows.append(p2p)

        risk = compute_trailing_3y_risk_metrics(dates, navs, rf_rate=rf_rate)
        risk["scheme_code"] = code
        risk_rows.append(risk)

        meta = scheme_meta_map[code]
        cal = compute_calendar_returns(dates, navs)
        cal_row: dict[str, float | int | str] = {
            "scheme_code": code,
            "amc": meta["amc"],
            "category": meta["category"],
            "scheme_name": meta["scheme_name"],
        }
        cal_row.update(cal)
        cal_rows.append(cal_row)

    p2p_df = pd.DataFrame(p2p_rows)
    risk_df = pd.DataFrame(risk_rows)
    calendar_df = pd.DataFrame(cal_rows)

    fund_metrics_df = (
        schemes_df[
            [
                "scheme_code",
                "amc",
                "scheme_name",
                "category",
                "earliest_nav_date",
                "latest_nav_date",
                "latest_nav",
                "total_nav_days",
                "history_years",
            ]
        ]
        .merge(p2p_df, on="scheme_code", how="left")
        .merge(roll_summary_df, on="scheme_code", how="left")
        .merge(risk_df, on="scheme_code", how="left")
    )

    fund_metrics_df["rf_rate_used"] = float(rf_rate)
    fund_metrics_df = compute_category_scores_and_ranks(fund_metrics_df, weights=weights)

    # Sort deterministically: Category order -> Ranked first -> Category Rank -> AMC
    cat_rank_map = {cat: idx for idx, cat in enumerate(CATEGORY_ORDER)}
    fund_metrics_df["_cat_ord"] = fund_metrics_df["category"].map(cat_rank_map).fillna(99)
    fund_metrics_df["_rank_sort"] = fund_metrics_df["category_rank"].fillna(999)
    fund_metrics_df = (
        fund_metrics_df.sort_values(by=["_cat_ord", "_rank_sort", "amc", "scheme_code"])
        .drop(columns=["_cat_ord", "_rank_sort"])
        .reset_index(drop=True)
    )

    # Match calendar_df ordering to fund_metrics_df
    order_codes = fund_metrics_df["scheme_code"].tolist()
    calendar_df = (
        calendar_df.set_index("scheme_code")
        .loc[order_codes]
        .reset_index()
    )

    return fund_metrics_df, calendar_df, rolling_df


# ---------------------------------------------------------------------------
# Persistence (SQLite + CSV)
# ---------------------------------------------------------------------------

def save_outputs(
    fund_metrics_df: pd.DataFrame,
    calendar_df: pd.DataFrame,
    db_path: Path = DB_PATH,
    summary_csv: Path = METRICS_SUMMARY_CSV,
) -> None:
    """Save `fund_metrics` and `calendar_returns` to SQLite and export `metrics_summary.csv`."""
    computed_at = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    fm_out = fund_metrics_df.copy()
    fm_out["computed_at"] = computed_at

    cal_out = calendar_df.copy()
    cal_out["computed_at"] = computed_at

    # Round float metrics cleanly for readable storage while preserving high precision
    float_cols_2 = [
        "ret_6m", "cagr_1y", "cagr_3y", "cagr_5y", "cagr_10y",
        "roll_3y_mean", "roll_3y_median", "roll_3y_min", "roll_3y_max",
        "roll_3y_beat_cat_pct", "ann_return_3y_window", "volatility_3y",
        "downside_dev_3y", "max_dd_3y", "pct_roll_3y_mean", "pct_roll_3y_beat",
        "pct_sharpe_3y", "pct_max_dd_3y", "composite_score", "rf_rate_used",
    ]
    float_cols_3 = ["sharpe_3y", "sortino_3y"]

    for c in float_cols_2:
        if c in fm_out.columns:
            fm_out[c] = fm_out[c].round(2)
    for c in float_cols_3:
        if c in fm_out.columns:
            fm_out[c] = fm_out[c].round(3)

    cal_ret_cols = [c for c in cal_out.columns if c.startswith("ret_")]
    for c in cal_ret_cols:
        cal_out[c] = cal_out[c].round(2)

    conn = sqlite3.connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON;")
        with conn:
            fm_out.to_sql("fund_metrics", conn, if_exists="replace", index=False)
            cal_out.to_sql("calendar_returns", conn, if_exists="replace", index=False)
            conn.executescript(
                """
                CREATE UNIQUE INDEX IF NOT EXISTS idx_fund_metrics_code
                    ON fund_metrics(scheme_code);
                CREATE INDEX IF NOT EXISTS idx_fund_metrics_cat_rank
                    ON fund_metrics(category, category_rank);
                CREATE INDEX IF NOT EXISTS idx_fund_metrics_tier
                    ON fund_metrics(tier);
                CREATE UNIQUE INDEX IF NOT EXISTS idx_calendar_returns_code
                    ON calendar_returns(scheme_code);
                CREATE INDEX IF NOT EXISTS idx_calendar_returns_cat
                    ON calendar_returns(category);
                """
            )
    finally:
        conn.close()

    # Export combined audit-friendly CSV (fund_metrics + calendar returns)
    audit_df = fm_out.merge(
        cal_out[["scheme_code"] + cal_ret_cols],
        on="scheme_code",
        how="left",
    )
    audit_df.to_csv(summary_csv, index=False)


# ---------------------------------------------------------------------------
# Console Reporting
# ---------------------------------------------------------------------------

def _fmt(val: float | int | None, decimals: int = 2, suffix: str = "") -> str:
    if val is None or pd.isna(val):
        return "N/A"
    return f"{float(val):.{decimals}f}{suffix}"


def print_report(fund_metrics_df: pd.DataFrame) -> None:
    print("\n" + "=" * 145)
    print(
        f"QUANTITATIVE METRICS & RANKING ENGINE COMPLETE — "
        f"{len(fund_metrics_df)} schemes processed (Rf = {fund_metrics_df['rf_rate_used'].iloc[0]:.1f}% p.a.)"
    )
    print("=" * 145)

    print("\nTOP 3 RANKED SCHEMES BY SEBI CATEGORY")
    print("-" * 145)

    for cat in CATEGORY_ORDER:
        cat_df = fund_metrics_df[
            (fund_metrics_df["category"] == cat) & (fund_metrics_df["rank_status"] == "Ranked")
        ].sort_values("category_rank")
        top3 = cat_df.head(3)
        n_total = int((fund_metrics_df["category"] == cat).sum())
        n_ranked = len(cat_df)
        print(f"\n[{cat}]  (Ranked: {n_ranked}/{n_total})")
        header = (
            f"  {'Rank':<4} | {'AMC':<18} | {'Scheme':<48} | {'1Y':>7} | {'3Y':>7} | "
            f"{'5Y':>7} | {'3Y Roll':>8} | {'Beat%':>6} | {'Sharpe':>6} | {'MaxDD':>7} | {'Score':>6}"
        )
        print(header)
        print("  " + "-" * (len(header) - 2))
        for _, row in top3.iterrows():
            short_name = str(row["scheme_name"])
            if len(short_name) > 48:
                short_name = short_name[:45] + "..."
            print(
                f"  #{int(row['category_rank']):<3} | {row['amc']:<18} | {short_name:<48} | "
                f"{_fmt(row['cagr_1y'], 2, '%'):>7} | {_fmt(row['cagr_3y'], 2, '%'):>7} | "
                f"{_fmt(row['cagr_5y'], 2, '%'):>7} | {_fmt(row['roll_3y_mean'], 2, '%'):>8} | "
                f"{_fmt(row['roll_3y_beat_cat_pct'], 1, '%'):>6} | {_fmt(row['sharpe_3y'], 2):>6} | "
                f"{_fmt(row['max_dd_3y'], 2, '%'):>7} | {_fmt(row['composite_score'], 1):>6}"
            )

    # New (<3Y) unranked schemes
    new_df = fund_metrics_df[fund_metrics_df["tier"] == "New (<3Y)"].sort_values(
        ["category", "history_years"], ascending=[True, False]
    )
    print("\n" + "=" * 145)
    print(f"SCHEMES MARKED 'New (<3Y)' / 'Unranked (<3Y)' ({len(new_df)} schemes)")
    print("-" * 145)
    if new_df.empty:
        print("  None")
    else:
        hdr = (
            f"  {'Code':<7} | {'AMC':<20} | {'Category':<15} | {'Scheme Name':<52} | "
            f"{'History':>7} | {'1Y CAGR':>8} | {'Vol 3Y':>7} | {'Tier':<10}"
        )
        print(hdr)
        print("  " + "-" * (len(hdr) - 2))
        for _, row in new_df.iterrows():
            print(
                f"  {int(row['scheme_code']):<7} | {row['amc']:<20} | {row['category']:<15} | "
                f"{str(row['scheme_name']):<52} | {row['history_years']:>6.2f}y | "
                f"{_fmt(row['cagr_1y'], 2, '%'):>8} | {_fmt(row['volatility_3y'], 2, '%'):>7} | "
                f"{row['tier']:<10}"
            )
    print()


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------

def run_metrics_engine(
    db_path: Path = DB_PATH,
    rf_rate: float = DEFAULT_RF_RATE,
    weights: Mapping[str, float] = DEFAULT_SCORE_WEIGHTS,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    schemes_df, nav_df = load_data(db_path)
    fund_metrics_df, calendar_df, _rolling_df = compute_all_metrics(
        schemes_df, nav_df, rf_rate=rf_rate, weights=weights
    )
    save_outputs(fund_metrics_df, calendar_df, db_path=db_path)
    print_report(fund_metrics_df)
    return fund_metrics_df, calendar_df


if __name__ == "__main__":
    run_metrics_engine()
