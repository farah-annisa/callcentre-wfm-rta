"""Forecast vs actual: deviations from plan, Erlang C staffing, accuracy, pooling."""
from __future__ import annotations

import math

import numpy as np
import pandas as pd

from .config import ALL_SKILLS, Settings
from .erlang import agents_required, scheduled_agents
from .kpis import KEYS, add_rates


def _plan_with_pooled(plan: pd.DataFrame) -> pd.DataFrame:
    """Add an 'All skills' plan row: summed calls, call-weighted AHT."""
    per_skill = plan[KEYS + ["plan_calls", "plan_aht_talk_s"]]
    work = per_skill.assign(work=per_skill["plan_calls"] * per_skill["plan_aht_talk_s"])
    pooled = work.groupby(["date", "interval"]).agg(
        plan_calls=("plan_calls", "sum"), work=("work", "sum"), simple_aht=("plan_aht_talk_s", "mean")
    )
    pooled["plan_aht_talk_s"] = np.where(
        pooled["plan_calls"] > 0, pooled["work"] / pooled["plan_calls"].where(pooled["plan_calls"] > 0), pooled["simple_aht"]
    )
    pooled = pooled.reset_index().assign(skill=ALL_SKILLS)[KEYS + ["plan_calls", "plan_aht_talk_s"]]
    return pd.concat([per_skill, pooled], ignore_index=True)


def _staffing_aht(frame: pd.DataFrame, settings: Settings) -> pd.Series:
    """AHT used to size the actual workload. If nobody answered in an interval,
    fall back to that skill's AHT for the day, then the centre's AHT for the day."""
    day_skill = frame.groupby(["date", "skill"])[["talk_sum", "answered"]].transform("sum")
    day_skill_aht = day_skill["talk_sum"] / day_skill["answered"].where(day_skill["answered"] > 0)
    pooled = frame[frame["skill"] == ALL_SKILLS].groupby("date")[["talk_sum", "answered"]].sum()
    day_aht = (pooled["talk_sum"] / pooled["answered"].where(pooled["answered"] > 0)).rename("day_aht")
    day_all_aht = frame["date"].map(day_aht)
    talk = frame["talk_sum"] / frame["answered"].where(frame["answered"] > 0)
    return talk.fillna(day_skill_aht).fillna(day_all_aht) + settings.acw_seconds


def attach_plan(actuals: pd.DataFrame, plan: pd.DataFrame, settings: Settings) -> pd.DataFrame:
    """Interval actuals joined to the plan, with deviations and Erlang C staffing."""
    df = actuals.merge(_plan_with_pooled(plan), on=KEYS, how="left")
    df["has_plan"] = df["plan_calls"].notna()
    df["plan_aht_s"] = df["plan_aht_talk_s"] + settings.acw_seconds

    df["var_calls"] = df["offered"] - df["plan_calls"]
    df["var_calls_pct"] = df["var_calls"] / df["plan_calls"].where(df["plan_calls"] > 0)
    df["var_aht_s"] = df["aht_s"] - df["plan_aht_s"]
    df["var_aht_pct"] = df["var_aht_s"] / df["plan_aht_s"].where(df["plan_aht_s"] > 0)

    df["staffing_aht_s"] = _staffing_aht(df, settings)
    erl = dict(
        sl_target=settings.sl_target,
        target_s=settings.sl_seconds,
        interval_s=settings.interval_seconds,
        max_occupancy=settings.max_occupancy,
    )
    df["req_plan"] = [
        agents_required(c, a, **erl) if ok else np.nan
        for c, a, ok in zip(df["plan_calls"], df["plan_aht_s"], df["has_plan"])
    ]
    df["req_actual"] = [agents_required(c, a, **erl) for c, a in zip(df["offered"], df["staffing_aht_s"])]
    df["staffing_impact"] = df["req_actual"] - df["req_plan"]
    df["sched_plan"] = [
        scheduled_agents(int(r), settings.shrinkage) if not math.isnan(r) else np.nan for r in df["req_plan"]
    ]
    df["flag"] = df.apply(_interval_flag, axis=1)
    return df


def _interval_flag(row) -> str:
    if not row["has_plan"]:
        return "NO PLAN"
    impact = int(row["staffing_impact"])
    if impact > 0:
        return f"UNDER by {impact}"
    if impact < 0:
        return f"OVER by {-impact}"
    return "ON PLAN"


def daily_summary(df: pd.DataFrame, settings: Settings, calls: pd.DataFrame | None = None) -> pd.DataFrame:
    """Day x skill roll-up of the interval report. Pass `calls` to add the
    number of distinct agents who took calls that day."""
    work = df.assign(plan_work=df["plan_calls"] * df["plan_aht_talk_s"])
    agg = work.groupby(["date", "skill"]).agg(
        has_plan=("has_plan", "all"),
        plan_calls=("plan_calls", lambda s: s.sum(min_count=1)),
        plan_work=("plan_work", lambda s: s.sum(min_count=1)),
        offered=("offered", "sum"),
        answered=("answered", "sum"),
        answered_in_sl=("answered_in_sl", "sum"),
        speed_sum=("speed_sum", "sum"),
        talk_sum=("talk_sum", "sum"),
        req_plan_sum=("req_plan", lambda s: s.sum(min_count=1)),
        req_actual_sum=("req_actual", "sum"),
        peak_req_plan=("req_plan", "max"),
        peak_req_actual=("req_actual", "max"),
    ).reset_index()
    agg = add_rates(agg, settings)
    agg["weekday"] = agg["date"].dt.day_name().str[:3]
    plan_calls = agg["plan_calls"].where(agg["plan_calls"] > 0)
    agg["plan_aht_s"] = agg["plan_work"] / plan_calls + settings.acw_seconds
    agg["var_calls"] = agg["offered"] - agg["plan_calls"]
    agg["var_calls_pct"] = agg["var_calls"] / plan_calls
    agg["var_aht_s"] = agg["aht_s"] - agg["plan_aht_s"]
    agg["var_aht_pct"] = agg["var_aht_s"] / agg["plan_aht_s"]
    agg["agent_hours_plan"] = agg["req_plan_sum"] * settings.interval_hours
    agg["agent_hours_actual"] = agg["req_actual_sum"] * settings.interval_hours
    agg["var_agent_hours"] = agg["agent_hours_actual"] - agg["agent_hours_plan"]
    agg["peak_sched_plan"] = [
        scheduled_agents(int(r), settings.shrinkage) if not math.isnan(r) else np.nan for r in agg["peak_req_plan"]
    ]
    agg["peak_sched_actual"] = [scheduled_agents(int(r), settings.shrinkage) for r in agg["peak_req_actual"]]
    if calls is not None:
        per_skill = calls.groupby(["date", "skill"])["agent"].nunique()
        pooled = calls.groupby("date")["agent"].nunique()
        lookup = {**per_skill.to_dict(), **{(d, ALL_SKILLS): n for d, n in pooled.items()}}
        agg["active_agents"] = [lookup.get((d, s), 0) for d, s in zip(agg["date"], agg["skill"])]
    return agg.drop(columns=["plan_work", "req_plan_sum", "req_actual_sum"])


def poisson_mad(lam: float) -> float:
    """Mean absolute deviation E|X - lam| for X ~ Poisson(lam): the error even
    a perfect forecast of the mean would show, from randomness alone."""
    if lam <= 0:
        return 0.0
    upper = int(lam + 12 * math.sqrt(lam) + 30)
    pmf, total = math.exp(-lam), 0.0
    for k in range(upper + 1):
        if k > 0:
            pmf *= lam / k
        total += abs(k - lam) * pmf
    return total


def batched_mad(lam: float, batch: float) -> float:
    """E|X - lam| when calls arrive in batches of `batch` calls with the same
    timestamp (X = batch x Poisson(lam / batch)). batch=1 is plain Poisson."""
    return batch * poisson_mad(lam / batch)


def forecast_accuracy(df: pd.DataFrame, daily: pd.DataFrame, settings: Settings, batch: float = 2.0) -> pd.DataFrame:
    """WAPE and bias by level and skill, next to the error that pure randomness
    would cause: the Poisson floor, and the floor for paired arrivals (this
    dataset logs about 2 calls per timestamp)."""
    rows = []
    for level, frame in (("30-min interval", df), ("Day", daily)):
        frame = frame[frame["has_plan"]]
        for skill, g in frame.groupby("skill", sort=False):
            actual, plan = g["offered"].astype(float), g["plan_calls"].astype(float)
            pct_error = (actual - plan).abs() / plan.where(plan > 0)
            rows.append(
                {
                    "level": level,
                    "skill": skill,
                    "periods": len(g),
                    "avg_plan_calls": plan.mean(),
                    "avg_actual_calls": actual.mean(),
                    "wape": (actual - plan).abs().sum() / actual.sum(),
                    "bias": (actual.sum() - plan.sum()) / plan.sum(),
                    "within_tolerance_share": (pct_error <= settings.variance_tolerance).mean(),
                    "poisson_floor_wape": sum(poisson_mad(x) for x in plan) / plan.sum(),
                    "paired_arrival_floor_wape": sum(batched_mad(x, batch) for x in plan) / plan.sum(),
                }
            )
    out = pd.DataFrame(rows)
    order = {ALL_SKILLS: 0}
    out["_o"] = out["skill"].map(lambda s: order.get(s, 1))
    return out.sort_values(["level", "_o", "skill"]).drop(columns="_o").reset_index(drop=True)


def pooling_summary(df: pd.DataFrame, settings: Settings) -> pd.DataFrame:
    """Agents needed if each skill has its own queue (siloed) vs one cross-skilled pool."""
    planned = df[df["has_plan"]]
    siloed = planned[planned["skill"] != ALL_SKILLS].groupby(["date", "interval"])["req_plan"].sum()
    pooled = planned[planned["skill"] == ALL_SKILLS].set_index(["date", "interval"])["req_plan"]
    both = pd.DataFrame({"siloed": siloed, "pooled": pooled}).dropna()
    return pd.DataFrame(
        [
            {
                "intervals": len(both),
                "avg_agents_siloed": both["siloed"].mean(),
                "avg_agents_pooled": both["pooled"].mean(),
                "agent_hours_siloed": both["siloed"].sum() * settings.interval_hours,
                "agent_hours_pooled": both["pooled"].sum() * settings.interval_hours,
                "saving_pct": 1 - both["pooled"].sum() / both["siloed"].sum(),
            }
        ]
    )
