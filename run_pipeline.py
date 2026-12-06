"""Run the whole call-centre WFM / RTA pipeline.

    python run_pipeline.py

Reads data/raw/01 Call-Center-Dataset.xlsx and writes:
  outputs/*.csv                    interval KPIs, plan, staffing, deviations, accuracy
  excel/WFM_Daily_Report.xlsm      macro-enabled daily report workbook
  docs/assets/data.js              data for the GitHub Pages dashboard
"""
from __future__ import annotations

import argparse
import time
from pathlib import Path

import pandas as pd

from wfm.config import ALL_SKILLS, ROOT, load_settings
from wfm.dashboard import write_dashboard_data
from wfm.excel_book import build_workbook
from wfm.forecast import build_plan
from wfm.kpis import interval_actuals
from wfm.load import clean_calls, data_quality, load_raw
from wfm.plan_vs_actual import attach_plan, daily_summary, forecast_accuracy, pooling_summary
from wfm.report import build_daily_report, plan_line

OUT = ROOT / "outputs"


def _csv(frame: pd.DataFrame, name: str) -> Path:
    out = frame.copy()
    for col in out.columns:
        if pd.api.types.is_datetime64_any_dtype(out[col]):
            out[col] = out[col].dt.strftime("%Y-%m-%d")
        elif pd.api.types.is_float_dtype(out[col]):
            out[col] = out[col].round(4)
    path = OUT / name
    out.to_csv(path, index=False, lineterminator="\n")
    return path


def weekly_summary(daily: pd.DataFrame, settings) -> pd.DataFrame:
    """Plan weeks (Monday start): volume and AHT deviation from plan."""
    d = daily[daily["has_plan"]].copy()
    d["week_start"] = d["date"] - pd.to_timedelta(d["date"].dt.dayofweek, unit="D")
    d["plan_work"] = d["plan_calls"] * (d["plan_aht_s"] - settings.acw_seconds)
    d["talk_sum"] = (d["aht_s"] - settings.acw_seconds) * d["answered"]
    w = d.groupby(["week_start", "skill"]).agg(
        days=("date", "nunique"), plan_calls=("plan_calls", "sum"), offered=("offered", "sum"),
        plan_work=("plan_work", "sum"), talk_sum=("talk_sum", "sum"), answered=("answered", "sum"),
        agent_hours_plan=("agent_hours_plan", "sum"), agent_hours_actual=("agent_hours_actual", "sum"),
    ).reset_index()
    w["var_calls_pct"] = w["offered"] / w["plan_calls"] - 1
    w["plan_aht_s"] = w["plan_work"] / w["plan_calls"] + settings.acw_seconds
    w["aht_s"] = w["talk_sum"] / w["answered"] + settings.acw_seconds
    w["var_aht_pct"] = w["aht_s"] / w["plan_aht_s"] - 1
    w["var_agent_hours_pct"] = w["agent_hours_actual"] / w["agent_hours_plan"] - 1
    return w.drop(columns=["plan_work", "talk_sum", "answered"])


def pick_default_date(rep: pd.DataFrame) -> pd.Timestamp:
    """A plan day that shows the RTA story: most intervals flagged UNDER, then the biggest volume miss."""
    pooled = rep[(rep["skill"] == ALL_SKILLS) & rep["has_plan"]]
    score = pooled.groupby("date").agg(
        under=("staffing_impact", lambda s: int((s > 0).sum())),
        miss=("var_calls", lambda s: abs(s.sum())),
    )
    return score.sort_values(["under", "miss"], ascending=False).index[0]


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--config", help="path to a config.yaml (default: the project's)")
    parser.add_argument("--date", help="report date for the workbook preview, YYYY-MM-DD")
    args = parser.parse_args(argv)
    start = time.time()

    settings = load_settings(args.config)
    raw = load_raw(settings.raw_path)
    calls = clean_calls(raw, settings)
    actuals = interval_actuals(calls, settings)
    plan = build_plan(calls, settings)
    rep = attach_plan(actuals, plan, settings)
    daily = daily_summary(rep, settings, calls)
    accuracy = forecast_accuracy(rep, daily, settings)
    pooling = pooling_summary(rep, settings)

    OUT.mkdir(exist_ok=True)
    _csv(data_quality(calls, settings), "data_quality.csv")
    _csv(actuals[["date", "weekday", "interval_label", "skill", "offered", "answered", "abandoned",
                  "answered_in_sl", "sl", "abandon_rate", "asa_s", "aht_s", "active_agents"]],
         "interval_kpis.csv")
    _csv(plan[["date", "interval_label", "skill", "plan_calls", "plan_aht_talk_s", "week_start", "published"]],
         "plan_interval.csv")
    _csv(rep[["date", "weekday", "interval_label", "skill", "plan_calls", "offered", "var_calls", "var_calls_pct",
              "plan_aht_s", "aht_s", "var_aht_pct", "sl", "abandon_rate", "asa_s", "req_plan", "req_actual",
              "staffing_impact", "sched_plan", "active_agents", "flag"]], "interval_staffing_vs_plan.csv")
    _csv(daily[["date", "weekday", "skill", "has_plan", "plan_calls", "offered", "var_calls", "var_calls_pct",
                "plan_aht_s", "aht_s", "var_aht_pct", "sl", "abandon_rate", "asa_s", "agent_hours_plan",
                "agent_hours_actual", "var_agent_hours", "peak_req_plan", "peak_req_actual", "peak_sched_plan",
                "peak_sched_actual", "active_agents"]], "daily_vs_plan.csv")
    _csv(weekly_summary(daily, settings), "weekly_vs_plan.csv")
    _csv(accuracy, "forecast_accuracy.csv")
    _csv(pooling, "pooling_summary.csv")

    default_date = pd.Timestamp(args.date) if args.date else pick_default_date(rep)
    report = build_daily_report(rep, daily, default_date, settings)
    book = build_workbook(ROOT / "excel" / "WFM_Daily_Report.xlsm", raw, plan, report,
                          plan_line(plan, default_date), settings, default_date)
    data_js = write_dashboard_data(ROOT / "docs" / "assets" / "data.js", calls, plan, settings, default_date)

    pooled = actuals[actuals["skill"] == ALL_SKILLS]
    day_acc = accuracy[(accuracy["level"] == "Day") & (accuracy["skill"] == ALL_SKILLS)].iloc[0]
    iv_acc = accuracy[(accuracy["level"] == "30-min interval") & (accuracy["skill"] == ALL_SKILLS)].iloc[0]
    print(f"Calls: {len(calls):,} over {calls['date'].nunique()} days, {calls['skill'].nunique()} skills, "
          f"{calls['agent'].nunique()} agents")
    print(f"Service level ({settings.sl_target:.0%}/{settings.sl_seconds}): "
          f"{pooled['answered_in_sl'].sum() / pooled['offered'].sum():.1%}   "
          f"Abandon rate: {1 - pooled['answered'].sum() / pooled['offered'].sum():.1%}")
    print(f"Plan: {plan['date'].min():%d %b} to {plan['date'].max():%d %b %Y}. Forecast WAPE: day "
          f"{day_acc['wape']:.1%} (noise floor {day_acc['paired_arrival_floor_wape']:.1%}), interval "
          f"{iv_acc['wape']:.1%} (floor {iv_acc['paired_arrival_floor_wape']:.1%})")
    p = pooling.iloc[0]
    print(f"Erlang C, plan: {p['avg_agents_pooled']:.1f} agents per interval pooled vs "
          f"{p['avg_agents_siloed']:.1f} siloed ({p['saving_pct']:.0%} fewer agent-hours pooled)")
    print(f"Workbook preview date: {default_date:%a %d %b %Y}")
    for path in sorted(OUT.glob("*.csv")) + [book, data_js]:
        print(f"  wrote {path.relative_to(ROOT)}")
    print(f"Done in {time.time() - start:.1f}s")


if __name__ == "__main__":
    main()
