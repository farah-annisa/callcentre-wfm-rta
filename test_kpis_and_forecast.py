import datetime as dt

import numpy as np
import pandas as pd
import pytest

from wfm.config import ALL_SKILLS, Settings
from wfm.forecast import build_plan, plan_weeks
from wfm.kpis import interval_actuals
from wfm.load import RAW_COLUMNS, assign_interval, clean_calls, to_seconds


def raw_frame(rows):
    """rows: (date, hh:mm:ss, topic, answered, speed, talk seconds)"""
    records = []
    for i, (date, time, topic, answered, speed, talk) in enumerate(rows):
        h, m, s = (int(x) for x in time.split(":"))
        records.append({
            "Call Id": f"ID{i:04d}", "Agent": "Ann" if i % 2 else "Ben", "Date": date, "Time": dt.time(h, m, s),
            "Topic": topic, "Answered (Y/N)": "Y" if answered else "N", "Resolved": "Y" if answered else "N",
            "Speed of answer in seconds": speed if answered else np.nan,
            "AvgTalkDuration": dt.time(0, talk // 60, talk % 60) if answered else np.nan,
            "Satisfaction rating": 3 if answered else np.nan,
        })
    return pd.DataFrame(records, columns=RAW_COLUMNS)


def test_interval_boundaries():
    s = Settings()
    times = pd.Series([to_seconds(t, time_of_day=True) for t in ["09:00:00", "09:29:59", "09:30:00", "17:59:59", "18:00:00"]],
                      dtype=float)
    assert assign_interval(times, s).tolist() == [0, 0, 1, 17, 17]


def test_to_seconds_formats():
    assert to_seconds(dt.time(0, 2, 23)) == 143
    assert to_seconds("00:02:23") == 143
    assert to_seconds(143 / 86400) == 143
    assert to_seconds(143) == 143
    assert to_seconds(1.375, time_of_day=True) == 9 * 3600  # date + 09:00 as an Excel serial


def test_service_level_counts_abandons_against_it():
    s = Settings()
    raw = raw_frame([
        ("2021-01-04", "09:05:00", "Billing", True, 10, 120),   # answered in SL
        ("2021-01-04", "09:10:00", "Billing", True, 45, 200),   # answered late
        ("2021-01-04", "09:20:00", "Billing", False, None, 0),  # abandoned
        ("2021-01-04", "09:40:00", "Tech", True, 20, 300),      # exactly 20 s counts as in SL
    ])
    kpi = interval_actuals(clean_calls(raw, s), s)
    first = kpi[(kpi["interval"] == 0) & (kpi["skill"] == "Billing")].iloc[0]
    assert first["offered"] == 3 and first["answered"] == 2 and first["abandoned"] == 1
    assert first["sl"] == pytest.approx(1 / 3)
    assert first["abandon_rate"] == pytest.approx(1 / 3)
    assert first["asa_s"] == pytest.approx(27.5)
    assert first["aht_s"] == pytest.approx(160)
    second = kpi[(kpi["interval"] == 1) & (kpi["skill"] == "Tech")].iloc[0]
    assert second["sl"] == 1.0
    pooled = kpi[kpi["skill"] == ALL_SKILLS].groupby("interval")["offered"].sum()
    skills = kpi[kpi["skill"] != ALL_SKILLS].groupby("interval")["offered"].sum()
    assert pooled.equals(skills)
    assert len(kpi) == 1 * 18 * 3  # one day x 18 intervals x (2 skills + pooled)


def test_plan_uses_only_earlier_weeks(calls, settings):
    plan = build_plan(calls, settings)
    first_week = plan_weeks(calls, settings)[0]
    assert first_week == pd.Timestamp("2021-02-01") and plan["date"].min() == first_week
    # Scrambling everything from the plan week onwards must not change that week's plan
    later = calls["date"] >= first_week
    shuffled = calls.copy()
    shuffled.loc[later, "skill"] = shuffled.loc[later, "skill"].sample(frac=1, random_state=1).to_numpy()
    shuffled = shuffled[~(later & (shuffled.index % 3 == 0))]
    again = build_plan(shuffled, settings)
    week = lambda p: p[p["week_start"] == first_week].reset_index(drop=True)
    pd.testing.assert_frame_equal(week(plan), week(again))


def test_interval_plan_adds_up_to_the_weekday_average(calls, settings):
    plan = build_plan(calls, settings)
    day = plan[plan["date"] == pd.Timestamp("2021-02-01")]
    daily = calls[(calls["date"] >= "2021-01-04") & (calls["date"] <= "2021-01-31")]
    mondays = daily[daily["date"].dt.dayofweek == 0]
    expected = mondays.groupby("skill").size() / 4
    got = day.groupby("skill")["plan_calls"].sum()
    assert np.allclose(got.sort_index().to_numpy(), expected.sort_index().to_numpy(), atol=0.01)


def test_dataset_headline_numbers(calls, pipeline):
    rep, daily, plan, settings = pipeline
    assert len(calls) == 5000 and calls["date"].nunique() == 90
    pooled = rep[rep["skill"] == ALL_SKILLS]
    assert pooled["answered_in_sl"].sum() / pooled["offered"].sum() == pytest.approx(0.0748, abs=1e-4)
    assert 1 - pooled["answered"].sum() / pooled["offered"].sum() == pytest.approx(0.1892, abs=1e-4)
    planned = pooled[pooled["has_plan"]]
    assert set(planned["req_plan"].unique()) == {2}  # 2 pooled agents in every planned interval
