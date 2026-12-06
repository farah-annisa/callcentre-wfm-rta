"""Weekly forecast ("the plan") built the way a WFM team publishes it.

Every Sunday the plan for the coming Monday-to-Sunday week is built from the
previous `forecast_weeks` full weeks of history:

1. Daily volume per skill = average of the same weekday in those weeks.
2. Intraday profile = each 30-min interval's share of all calls in those weeks.
3. Interval plan = daily volume x interval share.
4. Plan AHT per skill = mean talk time of answered calls in those weeks.

The published plan is rounded (calls to 4 dp, AHT to 0.1 s) before any other
calculation, so Python, the Excel macro and the dashboard all use identical inputs.
"""
from __future__ import annotations

import pandas as pd

from .config import Settings


def plan_weeks(calls: pd.DataFrame, settings: Settings) -> list[pd.Timestamp]:
    """Mondays that have `forecast_weeks` full weeks of history before them."""
    first_day, last_day = calls["date"].min(), calls["date"].max()
    history = pd.Timedelta(weeks=settings.forecast_weeks)
    monday = first_day + pd.Timedelta(days=(7 - first_day.dayofweek) % 7)
    while monday - history < first_day:
        monday += pd.Timedelta(weeks=1)
    return list(pd.date_range(monday, last_day, freq="7D"))


def build_plan(calls: pd.DataFrame, settings: Settings) -> pd.DataFrame:
    skills = sorted(calls["skill"].unique())
    last_day = calls["date"].max()
    rows = []
    for week_start in plan_weeks(calls, settings):
        hist_start = week_start - pd.Timedelta(weeks=settings.forecast_weeks)
        hist_end = week_start - pd.Timedelta(days=1)
        hist = calls[(calls["date"] >= hist_start) & (calls["date"] <= hist_end)]

        daily = (
            hist.groupby(["date", "skill"]).size().unstack(fill_value=0)
            .reindex(index=pd.date_range(hist_start, hist_end, freq="D"), columns=skills, fill_value=0)
        )
        weekday_mean = daily.groupby(daily.index.dayofweek).mean()

        profile = hist.groupby("interval").size().reindex(range(settings.n_intervals), fill_value=0)
        profile = profile / profile.sum()

        answered = hist[hist["answered"]]
        aht = answered.groupby("skill")["talk_s"].mean().reindex(skills)
        aht = aht.fillna(answered["talk_s"].mean())

        for offset in range(7):
            day = week_start + pd.Timedelta(days=offset)
            if day > last_day:
                break
            for skill in skills:
                daily_fc = weekday_mean.loc[day.dayofweek, skill]
                for interval in range(settings.n_intervals):
                    rows.append(
                        {
                            "date": day,
                            "interval": interval,
                            "skill": skill,
                            "plan_calls": round(float(daily_fc * profile[interval]), 4),
                            "plan_aht_talk_s": round(float(aht[skill]), 1),
                            "week_start": week_start,
                            "published": hist_end,
                        }
                    )
    plan = pd.DataFrame(rows)
    plan["interval_label"] = plan["interval"].map(settings.interval_label)
    return plan
