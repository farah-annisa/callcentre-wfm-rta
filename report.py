"""One-day RTA report: KPI summary, interval view, skill view and pooling check.

The Excel macro (excel/vba/modDailyReport.bas) rebuilds these same tables from
the workbook's Data and Plan sheets. tests/test_excel_macro.py runs the macro in
LibreOffice and checks that it matches this module cell for cell.
"""
from __future__ import annotations

from dataclasses import dataclass

import pandas as pd

from .config import ALL_SKILLS, Settings

WEEKDAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

KPI_HEADERS = ["KPI", "Plan / target", "Actual", "Variance", "Variance %", "Status"]
INTERVAL_HEADERS = [
    "Interval", "Plan calls", "Actual calls", "Var", "Var %", "Plan AHT (s)", "Actual AHT (s)",
    "AHT var %", "Answered", "Abandoned", "SL %", "Abandon %", "ASA (s)", "Agents needed (plan)",
    "Agents needed (actual)", "Staffing impact", "Active agents", "Flag",
]
SKILL_HEADERS = [
    "Skill", "Plan calls", "Actual calls", "Var %", "Plan AHT (s)", "Actual AHT (s)", "AHT var %",
    "SL %", "Abandon %", "ASA (s)", "Peak agents (plan)", "Peak agents (actual)",
    "Agent-hours (plan)", "Agent-hours (actual)",
]
POOLING_HEADERS = ["Agent-hours", "Peak agents"]
MAX_SKILL_ROWS = 12  # skills + the pooled row


@dataclass(frozen=True)
class Layout:
    """1-based Excel rows of the Daily Report sheet. The VBA uses the same arithmetic."""

    n_intervals: int
    title: int = 1
    date_line: int = 2
    plan_line: int = 3
    built_line: int = 4
    kpi_header: int = 6
    kpi_first: int = 7
    iv_title: int = 16
    iv_header: int = 17
    iv_first: int = 18

    @property
    def day_row(self) -> int:
        return self.iv_first + self.n_intervals

    @property
    def iv_note(self) -> int:
        return self.day_row + 1

    @property
    def sk_title(self) -> int:
        return self.day_row + 3

    @property
    def sk_header(self) -> int:
        return self.sk_title + 1

    @property
    def sk_first(self) -> int:
        return self.sk_header + 1

    @property
    def pool_header(self) -> int:
        return self.sk_first + MAX_SKILL_ROWS + 1

    @property
    def pool_first(self) -> int:
        return self.pool_header + 1

    @property
    def charts(self) -> int:
        return self.pool_first + 4


def long_date(day: pd.Timestamp) -> str:
    return f"{WEEKDAYS[day.dayofweek]} {day.day} {MONTHS[day.month - 1]} {day.year}"


def _v(x):
    """NaN/None -> None, numpy scalars -> float, strings unchanged."""
    if x is None or isinstance(x, str):
        return x
    try:
        if pd.isna(x):
            return None
    except (TypeError, ValueError):
        pass
    return float(x)


def _diff(a, b):
    return None if a is None or b is None else a - b


def _pct(var, base):
    return None if var is None or base is None or base <= 0 else var / base


def build_daily_report(rep: pd.DataFrame, daily: pd.DataFrame, date, settings: Settings) -> dict:
    date = pd.Timestamp(date).normalize()
    day = rep[rep["date"] == date]
    if day.empty:
        raise ValueError(f"No calls on {date:%Y-%m-%d}")
    pooled = day[day["skill"] == ALL_SKILLS].sort_values("interval")
    dsum = daily[daily["date"] == date].set_index("skill")
    p = dsum.loc[ALL_SKILLS]
    has_plan = bool(pooled["has_plan"].any())
    tol = settings.variance_tolerance
    ivh = settings.interval_hours

    def tol_status(var_pct):
        if not has_plan or var_pct is None:
            return "No plan"
        if abs(var_pct) <= tol:
            return "Within tolerance"
        return "Above plan" if var_pct > 0 else "Below plan"

    def peak_status(plan, actual):
        if not has_plan or plan is None:
            return "No plan"
        return "Above plan" if actual > plan else "Within plan"

    plan_calls, offered = _v(p["plan_calls"]), _v(p["offered"])
    plan_aht, aht = _v(p["plan_aht_s"]), _v(p["aht_s"])
    sl, ab = _v(p["sl"]), _v(p["abandon_rate"])
    hours_plan = _v(p["agent_hours_plan"]) if has_plan else None
    hours_act = _v(p["agent_hours_actual"])
    peak_plan = _v(p["peak_req_plan"]) if has_plan else None
    peak_act = _v(p["peak_req_actual"])
    sched_plan = _v(p["peak_sched_plan"]) if has_plan else None
    sched_act = _v(p["peak_sched_actual"])
    if not has_plan:
        plan_calls = plan_aht = None

    var_calls = _diff(offered, plan_calls)
    var_aht = _diff(aht, plan_aht)
    var_hours = _diff(hours_act, hours_plan)
    kpis = [
        ["Calls offered", plan_calls, offered, var_calls, _pct(var_calls, plan_calls),
         tol_status(_pct(var_calls, plan_calls))],
        ["AHT (s)", plan_aht, aht, var_aht, _pct(var_aht, plan_aht), tol_status(_pct(var_aht, plan_aht))],
        [f"Service level (answered within {settings.sl_seconds:g} s)", settings.sl_target, sl,
         _diff(sl, settings.sl_target), None,
         None if sl is None else ("Met" if sl >= settings.sl_target else "Missed")],
        ["Abandon rate", settings.abandon_target, ab, _diff(ab, settings.abandon_target), None,
         None if ab is None else ("Met" if ab <= settings.abandon_target else "Missed")],
        ["ASA (s)", None, _v(p["asa_s"]), None, None, None],
        ["Agent-hours required (Erlang C)", hours_plan, hours_act, var_hours, _pct(var_hours, hours_plan),
         tol_status(_pct(var_hours, hours_plan))],
        ["Peak agents required", peak_plan, peak_act, _diff(peak_act, peak_plan), None,
         peak_status(peak_plan, peak_act)],
        [f"Peak agents to schedule (incl. {settings.shrinkage * 100:g}% shrinkage)", sched_plan, sched_act,
         _diff(sched_act, sched_plan), None, peak_status(sched_plan, sched_act)],
    ]

    intervals = []
    for r in pooled.itertuples():
        intervals.append(
            [
                (settings.open_seconds + r.interval * settings.interval_seconds) / 86400,
                _v(r.plan_calls), _v(r.offered), _v(r.var_calls), _v(r.var_calls_pct), _v(r.plan_aht_s),
                _v(r.aht_s), _v(r.var_aht_pct), _v(r.answered), _v(r.abandoned), _v(r.sl),
                _v(r.abandon_rate), _v(r.asa_s), _v(r.req_plan), _v(r.req_actual), _v(r.staffing_impact),
                _v(r.active_agents), r.flag,
            ]
        )
    day_row = [
        "Day", plan_calls, offered, var_calls, _pct(var_calls, plan_calls), plan_aht, aht,
        _pct(var_aht, plan_aht), _v(p["answered"]), _v(p["abandoned"]), sl, ab, _v(p["asa_s"]),
        peak_plan, peak_act, None, _v(p["active_agents"]), None,
    ]

    skills = []
    names = sorted(s for s in dsum.index if s != ALL_SKILLS)
    for name in names + [ALL_SKILLS]:
        s = dsum.loc[name]
        sp = _v(s["plan_calls"]) if has_plan else None
        spa = _v(s["plan_aht_s"]) if has_plan else None
        skills.append(
            [
                "All skills (pooled)" if name == ALL_SKILLS else name,
                sp, _v(s["offered"]), _pct(_diff(_v(s["offered"]), sp), sp), spa, _v(s["aht_s"]),
                _pct(_diff(_v(s["aht_s"]), spa), spa), _v(s["sl"]), _v(s["abandon_rate"]), _v(s["asa_s"]),
                _v(s["peak_req_plan"]) if has_plan else None, _v(s["peak_req_actual"]),
                _v(s["agent_hours_plan"]) if has_plan else None, _v(s["agent_hours_actual"]),
            ]
        )
    if len(skills) > MAX_SKILL_ROWS:
        raise ValueError(f"The report layout holds {MAX_SKILL_ROWS - 1} skills; found {len(names)}")

    basis = "plan" if has_plan else "actual"
    col = "req_plan" if has_plan else "req_actual"
    siloed = day[day["skill"] != ALL_SKILLS].groupby("interval")[col].sum()
    pooled_req = pooled.set_index("interval")[col]
    siloed_hours, pooled_hours = siloed.sum() * ivh, pooled_req.sum() * ivh
    siloed_peak, pooled_peak = float(siloed.max()), float(pooled_req.max())
    pooling = {
        "header": f"Pooling check (Erlang C on {basis} volumes)",
        "rows": [
            ["Separate queue per skill (siloed)", float(siloed_hours), siloed_peak],
            ["One cross-skilled queue (pooled)", float(pooled_hours), pooled_peak],
            ["Saving from pooling",
             None if siloed_hours <= 0 else 1 - pooled_hours / siloed_hours,
             None if siloed_peak <= 0 else 1 - pooled_peak / siloed_peak],
        ],
    }

    return {
        "date": date,
        "has_plan": has_plan,
        "date_line": f"Report date: {long_date(date)}",
        "kpis": kpis,
        "intervals": intervals,
        "day_row": day_row,
        "skills": skills,
        "pooling": pooling,
        "flags": pooled["flag"].value_counts().to_dict(),
    }


def plan_line(plan: pd.DataFrame, date) -> str:
    date = pd.Timestamp(date).normalize()
    rows = plan[plan["date"] == date]
    if rows.empty:
        first, last = plan["date"].min(), plan["date"].max()
        return f"No plan for this date: the plan covers {long_date(first)} to {long_date(last)}"
    return f"Plan: weekly forecast published {long_date(rows['published'].iloc[0])}"
