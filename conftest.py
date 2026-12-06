"""Shared fixtures: run the pipeline once per test session."""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from wfm.config import load_settings  # noqa: E402
from wfm.forecast import build_plan  # noqa: E402
from wfm.kpis import interval_actuals  # noqa: E402
from wfm.load import clean_calls, load_raw  # noqa: E402
from wfm.plan_vs_actual import attach_plan, daily_summary  # noqa: E402


@pytest.fixture(scope="session")
def settings():
    return load_settings()


@pytest.fixture(scope="session")
def raw(settings):
    return load_raw(settings.raw_path)


@pytest.fixture(scope="session")
def calls(raw, settings):
    return clean_calls(raw, settings)


@pytest.fixture(scope="session")
def pipeline(calls, settings):
    actuals = interval_actuals(calls, settings)
    plan = build_plan(calls, settings)
    rep = attach_plan(actuals, plan, settings)
    daily = daily_summary(rep, settings, calls)
    return rep, daily, plan, settings


@pytest.fixture(scope="session")
def workbook_path():
    path = ROOT / "excel" / "WFM_Daily_Report.xlsm"
    if not path.exists():
        pytest.skip("Run `python run_pipeline.py` first to build the workbook")
    return path
