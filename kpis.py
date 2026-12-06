"""Interval KPIs per skill: volume, service level, abandon rate, ASA, AHT."""
from __future__ import annotations

import pandas as pd

from .config import ALL_SKILLS, Settings

KEYS = ["date", "interval", "skill"]
SUMS = ["offered", "answered", "answered_in_sl", "speed_sum", "talk_sum"]


def _aggregate(calls: pd.DataFrame, by: list[str]) -> pd.DataFrame:
    return calls.groupby(by).agg(
        offered=("call_id", "size"),
        answered=("answered", "sum"),
        answered_in_sl=("in_sl", "sum"),
        speed_sum=("speed_s", "sum"),
        talk_sum=("talk_s", "sum"),
        active_agents=("agent", "nunique"),
    )


def add_rates(frame: pd.DataFrame, settings: Settings) -> pd.DataFrame:
    """Ratios from summed counts. Service level uses offered calls as the
    denominator, so abandoned calls count against it (the strict convention)."""
    out = frame.copy()
    offered = out["offered"].where(out["offered"] > 0)
    answered = out["answered"].where(out["answered"] > 0)
    out["abandoned"] = out["offered"] - out["answered"]
    out["sl"] = out["answered_in_sl"] / offered
    out["abandon_rate"] = out["abandoned"] / offered
    out["asa_s"] = out["speed_sum"] / answered
    out["aht_s"] = out["talk_sum"] / answered + settings.acw_seconds
    return out


def interval_actuals(calls: pd.DataFrame, settings: Settings) -> pd.DataFrame:
    """One row per date x 30-min interval x skill (plus an 'All skills' row),
    with zero rows for intervals that had no calls."""
    c = calls.assign(in_sl=calls["answered"] & (calls["speed_s"] <= settings.sl_seconds))
    per_skill = _aggregate(c, KEYS).reset_index()
    pooled = _aggregate(c, ["date", "interval"]).reset_index().assign(skill=ALL_SKILLS)
    frame = pd.concat([per_skill, pooled], ignore_index=True)

    dates = pd.date_range(calls["date"].min(), calls["date"].max(), freq="D")
    skills = sorted(calls["skill"].unique()) + [ALL_SKILLS]
    grid = pd.MultiIndex.from_product([dates, range(settings.n_intervals), skills], names=KEYS)
    frame = frame.set_index(KEYS).reindex(grid, fill_value=0).reset_index()
    for col in SUMS + ["active_agents"]:
        frame[col] = frame[col].astype(float if col.endswith("_sum") else int)

    frame["interval_label"] = frame["interval"].map(settings.interval_label)
    frame["weekday"] = frame["date"].dt.day_name().str[:3]
    return add_rates(frame, settings)
