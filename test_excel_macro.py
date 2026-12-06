"""Run the workbook's VBA macro in headless LibreOffice and compare its Daily Report
with wfm/report.py, cell by cell, for several dates (with and without a plan).

Skipped automatically when LibreOffice's Python bridge (uno) is not installed.
"""
from __future__ import annotations

import math
import shutil
import sys
from pathlib import Path

import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
uno = pytest.importorskip("uno")
if not shutil.which("soffice"):
    pytest.skip("LibreOffice (soffice) not installed", allow_module_level=True)

from libreoffice_uno import libreoffice, open_doc, run_macro  # noqa: E402

from wfm.report import Layout, MAX_SKILL_ROWS, build_daily_report, plan_line  # noqa: E402

DATES = ["2021-02-04", "2021-02-01", "2021-03-15", "2021-03-31", "2021-01-10"]
EMPTY = 0  # com.sun.star.table.CellContentType.EMPTY


def _cell(sheet, row, col):
    """(kind, value) of a 1-based cell: kind is 'empty', 'num' or 'text'."""
    cell = sheet.getCellByPosition(col - 1, row - 1)
    kind = cell.getType().value
    if kind == "EMPTY":
        return "empty", None
    if kind == "TEXT":
        return "text", cell.getString()
    return "num", cell.getValue()


def _same(expected, got) -> bool:
    kind, value = got
    if expected is None:
        return kind == "empty"
    if isinstance(expected, str):
        return kind == "text" and value == expected
    return kind == "num" and math.isclose(value, expected, rel_tol=1e-9, abs_tol=1e-9)


@pytest.fixture(scope="module")
def macro_reports(pipeline, workbook_path):
    rep, daily, plan, settings = pipeline
    results = {}
    with libreoffice(port=2017) as desktop:
        doc = open_doc(desktop, workbook_path)
        control = doc.Sheets.getByName("Control")
        report = doc.Sheets.getByName("Daily Report")
        for day in DATES:
            serial = (pd.Timestamp(day) - pd.Timestamp("1899-12-30")).days
            control.getCellRangeByName("C4").setValue(serial)
            run_macro(doc, "modDailyReport", "BuildDailyReportQuiet")
            layout = Layout(settings.n_intervals)
            grab = lambda r1, r2, ncols: [[_cell(report, r, c) for c in range(1, ncols + 1)] for r in range(r1, r2 + 1)]
            results[day] = {
                "date_line": _cell(report, layout.date_line, 1),
                "plan_line": _cell(report, layout.plan_line, 1),
                "kpis": grab(layout.kpi_first, layout.kpi_first + 7, 6),
                "intervals": grab(layout.iv_first, layout.day_row, 18),
                "skills": grab(layout.sk_first, layout.sk_first + MAX_SKILL_ROWS - 1, 14),
                "pool_header": _cell(report, layout.pool_header, 1),
                "pooling": grab(layout.pool_first, layout.pool_first + 2, 3),
            }
        doc.close(True)
    return results


@pytest.mark.parametrize("day", DATES)
def test_macro_matches_python(day, macro_reports, pipeline):
    rep, daily, plan, settings = pipeline
    expected = build_daily_report(rep, daily, day, settings)
    got = macro_reports[day]
    problems = []

    def check(label, exp, cell):
        if not _same(exp, cell):
            problems.append(f"{label}: expected {exp!r}, macro wrote {cell[1]!r}")

    check("date line", expected["date_line"], got["date_line"])
    check("plan line", plan_line(plan, day), got["plan_line"])
    for i, row in enumerate(expected["kpis"]):
        for c, value in enumerate(row):
            check(f"KPI row {i + 1} col {c + 1}", value, got["kpis"][i][c])
    for i, row in enumerate(expected["intervals"] + [expected["day_row"]]):
        for c, value in enumerate(row):
            check(f"interval row {i + 1} col {c + 1}", value, got["intervals"][i][c])
    for i in range(MAX_SKILL_ROWS):
        row = expected["skills"][i] if i < len(expected["skills"]) else [None] * 14
        for c, value in enumerate(row):
            check(f"skill row {i + 1} col {c + 1}", value, got["skills"][i][c])
    check("pooling header", expected["pooling"]["header"], got["pool_header"])
    for i, row in enumerate(expected["pooling"]["rows"]):
        for c, value in enumerate(row):
            check(f"pooling row {i + 1} col {c + 1}", value, got["pooling"][i][c])
    assert not problems, f"{len(problems)} mismatches on {day}:\n" + "\n".join(problems[:25])
