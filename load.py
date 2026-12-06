"""Load, clean and sanity-check the PwC call-centre dataset."""
from __future__ import annotations

import datetime as dt
import math
from pathlib import Path

import numpy as np
import pandas as pd

from .config import Settings

RAW_COLUMNS = [
    "Call Id",
    "Agent",
    "Date",
    "Time",
    "Topic",
    "Answered (Y/N)",
    "Resolved",
    "Speed of answer in seconds",
    "AvgTalkDuration",
    "Satisfaction rating",
]

DOWNLOAD_HINT = (
    "Download '01 Call-Center-Dataset.xlsx' from PwC Switzerland's Power BI job "
    "simulation on Forage (Task 1: Call Centre Trends) and save it to data/raw/."
)


def to_seconds(value, time_of_day: bool = False) -> float:
    """Convert a time-like cell (time, timedelta, 'hh:mm:ss', Excel day fraction)
    to seconds. Numbers below 1 are Excel day fractions; for durations, numbers
    of 1 or more are taken as seconds already. The Excel macro uses the same rules."""
    if value is None:
        return math.nan
    if isinstance(value, float) and math.isnan(value):
        return math.nan
    if isinstance(value, dt.datetime):
        value = value.time()
    if isinstance(value, dt.time):
        return float(value.hour * 3600 + value.minute * 60 + value.second)
    if isinstance(value, (dt.timedelta, pd.Timedelta)):
        return float(value.total_seconds())
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return math.nan
        total = 0.0
        for part in text.split(":"):
            total = total * 60 + float(part)
        return total
    number = float(value)
    if time_of_day:
        return float(round((number - math.floor(number)) * 86400))
    return float(round(number * 86400)) if number < 1 else number


def load_raw(path: str | Path) -> pd.DataFrame:
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"{path} not found. {DOWNLOAD_HINT}")
    raw = pd.read_excel(path, sheet_name=0)
    missing = [c for c in RAW_COLUMNS if c not in raw.columns]
    if missing:
        raise ValueError(f"{path.name} is missing column(s) {missing}. {DOWNLOAD_HINT}")
    return raw[RAW_COLUMNS].copy()


def assign_interval(time_s: pd.Series, settings: Settings) -> pd.Series:
    """30-minute interval index from opening time. Calls stamped exactly at
    closing time (18:00:00) belong to the last interval of the day."""
    index = np.floor((time_s - settings.open_seconds) / settings.interval_seconds)
    return index.clip(0, settings.n_intervals - 1).astype(int)


def clean_calls(raw: pd.DataFrame, settings: Settings) -> pd.DataFrame:
    yes = lambda s: s.astype(str).str.strip().str.upper().str[0].eq("Y")
    calls = pd.DataFrame(
        {
            "call_id": raw["Call Id"].astype(str).str.strip(),
            "agent": raw["Agent"].astype(str).str.strip(),
            "date": pd.to_datetime(raw["Date"]).dt.normalize(),
            "time_s": raw["Time"].map(lambda v: to_seconds(v, time_of_day=True)).astype(float),
            "skill": raw["Topic"].astype(str).str.strip(),
            "answered": yes(raw["Answered (Y/N)"]),
            "resolved": yes(raw["Resolved"]),
            "speed_s": pd.to_numeric(raw["Speed of answer in seconds"], errors="coerce"),
            "talk_s": raw["AvgTalkDuration"].map(to_seconds).astype(float),
            "csat": pd.to_numeric(raw["Satisfaction rating"], errors="coerce"),
        }
    )
    calls["interval"] = assign_interval(calls["time_s"], settings)
    return calls


def data_quality(calls: pd.DataFrame, settings: Settings) -> pd.DataFrame:
    """Checks a WFM analyst would run before trusting interval data."""
    unanswered = ~calls["answered"]
    at_close = calls["time_s"].eq(settings.close_seconds)
    outside = (calls["time_s"] < settings.open_seconds) | (calls["time_s"] > settings.close_seconds)
    same_stamp = calls.duplicated(["date", "time_s"], keep=False)
    checks = [
        ("Rows", len(calls), "One row per call"),
        ("Unique call IDs", calls["call_id"].nunique(), "Should equal rows"),
        ("Days covered", calls["date"].nunique(),
         f"{calls['date'].min():%d %b %Y} to {calls['date'].max():%d %b %Y}, every day"),
        ("Agents", calls["agent"].nunique(), ", ".join(sorted(calls["agent"].unique()))),
        ("Skills (topics)", calls["skill"].nunique(), ", ".join(sorted(calls["skill"].unique()))),
        ("Unanswered (abandoned) calls", int(unanswered.sum()), f"{unanswered.mean():.1%} of offered"),
        ("Speed of answer blank exactly when unanswered",
         bool((calls["speed_s"].isna() == unanswered).all()), "Abandoned calls carry no wait time"),
        ("Talk time blank exactly when unanswered",
         bool((calls["talk_s"].isna() == unanswered).all()), ""),
        ("Unanswered calls marked Resolved = Y", int((unanswered & calls["resolved"]).sum()),
         "Consistent: abandoned calls are never marked resolved"),
        ("Calls stamped exactly at closing time", int(at_close.sum()),
         f"Assigned to the last interval ({settings.interval_label(settings.n_intervals - 1)})"),
        ("Calls outside opening hours", int(outside.sum()), f"{settings.open_time} to {settings.close_time}"),
        ("Calls sharing a timestamp with another call", int(same_stamp.sum()),
         "Calls arrive in identical-time pairs, a sign the data is synthetic"),
        ("Speed of answer range (s)",
         f"{calls['speed_s'].min():.0f} to {calls['speed_s'].max():.0f}", "Answered calls only"),
        ("Talk time range (s)", f"{calls['talk_s'].min():.0f} to {calls['talk_s'].max():.0f}",
         "Used as AHT; the data has no wrap time"),
    ]
    return pd.DataFrame(checks, columns=["check", "result", "note"])
