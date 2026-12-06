"""Write the macro-enabled workbook excel/WFM_Daily_Report.xlsm.

Sheets: Control (date picker + buttons), Daily Report (rebuilt by the macro),
Data (the raw ACD log, exactly as PwC ships it), Plan (the published interval
forecast), Config (SLA and staffing assumptions), Erlang Calculator (native
formulas) and a hidden Lists sheet for the date picker.
"""
from __future__ import annotations

import datetime as dt
import io
from pathlib import Path

import pandas as pd
import xlsxwriter

from .config import ROOT, Settings
from .erlang import agents_required, average_speed_of_answer, erlang_b, erlang_c, scheduled_agents, service_level
from .report import (
    INTERVAL_HEADERS, KPI_HEADERS, MAX_SKILL_ROWS, POOLING_HEADERS, SKILL_HEADERS, Layout, long_date,
)
from .vba_project import build_vba_project

VBA_DIR = ROOT / "excel" / "vba"
SHEETS = ["Control", "Daily Report", "Data", "Plan", "Config", "Erlang Calculator", "Lists"]
REPO_URL = "github.com/Farah-Annisa/callcentre-wfm-rta"

INK, MUTED, RULE, HAIR, HEAD = "#191919", "#666666", "#C2C2C2", "#E7E7E7", "#EEF2F7"
INPUT_FILL, INPUT_INK, FIXED_FILL = "#FFF9DB", "#0000FF", "#F0F0F0"
SLOT = ["#257DE0", "#F47230", "#00B894"]          # dataviz categorical slots 1-3 (validated)
STATUS = {"good": ("#DFF5E2", "#006C10"), "warn": ("#FEF3D6", "#7A5100"),
          "bad": ("#FCE2E2", "#A51E1F"), "grey": ("#F0F0F0", "#666666")}

KPI_FORMATS = [  # columns: plan/target, actual, variance, variance %
    ["0.0", "0", "+0.0;-0.0;0.0", "+0.0%;-0.0%;0.0%"],
    ["0.0", "0.0", "+0.0;-0.0;0.0", "+0.0%;-0.0%;0.0%"],
    ["0%", "0.0%", "+0.0%;-0.0%;0.0%", "0.0%"],
    ["0%", "0.0%", "+0.0%;-0.0%;0.0%", "0.0%"],
    ["0", "0.0", "0.0", "0.0%"],
    ["0.0", "0.0", "+0.0;-0.0;0.0", "+0.0%;-0.0%;0.0%"],
    ["0", "0", "+0;-0;0", "0%"],
    ["0", "0", "+0;-0;0", "0%"],
]
IV_FORMATS = ["hh:mm", "0.0", "0", "+0.0;-0.0;0.0", "+0%;-0%;0%", "0", "0", "+0%;-0%;0%", "0", "0",
              "0%", "0%", "0", "0", "0", "+0;-0;0", "0", "General"]
SK_FORMATS = ["General", "0.0", "0", "+0.0%;-0.0%;0.0%", "0.0", "0.0", "+0.0%;-0.0%;0.0%", "0.0%", "0.0%",
              "0.0", "0", "0", "0.0", "0.0"]


class Formats:
    """Cache of XlsxWriter formats keyed by their properties."""

    def __init__(self, wb):
        self.wb, self.cache = wb, {}

    def __call__(self, **props):
        props = {"font_name": "Arial", "font_size": 10, "font_color": INK, "valign": "vcenter", **props}
        key = tuple(sorted(props.items()))
        if key not in self.cache:
            self.cache[key] = self.wb.add_format(props)
        return self.cache[key]

    def status(self, status: str | None, **props):
        if status:
            fill, ink = STATUS[status]
            props.update(bg_color=fill, font_color=ink)
        return self(**props)


# --- status rules (identical to FormatReport in modDailyReport.bas) ----------------
def status_of(text) -> str | None:
    if not text:
        return None
    if text in ("Met", "Within tolerance", "Within plan", "ON PLAN"):
        return "good"
    if text == "Missed" or text.startswith("UNDER"):
        return "bad"
    if text in ("Above plan", "Below plan") or text.startswith("OVER"):
        return "warn"
    if text in ("No plan", "NO PLAN"):
        return "grey"
    return None


def tol_of(pct, tol) -> str | None:
    return "warn" if pct is not None and abs(pct) > tol else None


def met_of(met: bool) -> str:
    return "good" if met else "bad"


def _put(ws, row, col, value, fmt):
    """0-based write that keeps None as a formatted blank."""
    if value is None:
        ws.write_blank(row, col, None, fmt)
    elif isinstance(value, str):
        ws.write_string(row, col, value, fmt)
    else:
        ws.write_number(row, col, float(value), fmt)


# --------------------------------------------------------------------------- #
# Sheets
# --------------------------------------------------------------------------- #
def _write_control(ws, F, settings, dates, plan_dates, default_date):
    ws.hide_gridlines(2)
    ws.set_column("A:A", 3)
    ws.set_column("B:B", 16)
    ws.set_column("C:C", 22)
    ws.set_column("D:D", 3)
    ws.set_column("E:H", 14)
    ws.set_column("I:I", 60)
    ws.write("B1", "Daily RTA Report builder", F(bold=True, font_size=16))
    ws.write("B2", f"PhoneNow call centre, PwC Forage dataset: calls from {long_date(dates[0])} to "
                   f"{long_date(dates[-1])}. The plan covers {long_date(plan_dates[0])} to {long_date(plan_dates[-1])}.",
             F(font_color=MUTED))
    ws.write("B4", "Report date", F(bold=True, align="right"))
    ws.write_datetime("C4", default_date.to_pydatetime(),
                      F(num_format="ddd d mmm yyyy", bold=True, bg_color=INPUT_FILL, font_color=INPUT_INK,
                        border=1, border_color=RULE, align="center"))
    ws.data_validation("C4", {
        "validate": "list", "source": f"=Lists!$A$2:$A${len(dates) + 1}",
        "input_title": "Report date", "input_message": "Pick a date, then click Build Daily Report.",
        "error_title": "Date not in the data", "error_message": "Pick one of the dates in the list.",
    })
    ws.insert_button("E3", {"macro": "BuildDailyReport", "caption": "Build Daily Report",
                            "width": 200, "height": 40, "x_offset": 4, "y_offset": 4})
    ws.insert_button("E6", {"macro": "ExportDailyReportPDF", "caption": "Export PDF",
                            "width": 200, "height": 28, "x_offset": 4, "y_offset": 2})
    ws.write("B9", "How to use", F(bold=True, font_size=12))
    steps = [
        f"1. Pick a date in the yellow cell. Dates with a plan run from {long_date(plan_dates[0])} to {long_date(plan_dates[-1])}.",
        "2. Click Build Daily Report. The Daily Report sheet is rebuilt in about a second.",
        "3. Optional: click Export PDF to save that report as a PDF.",
        "4. New day? Paste the ACD export into Data (same 10 columns) and the forecast into Plan, then repeat.",
        "5. Buttons do nothing? Enable macros: right-click the downloaded file > Properties > Unblock, then Enable Content.",
    ]
    for i, text in enumerate(steps):
        ws.write(9 + i, 1, text)
    ws.write("B16", "What each sheet holds", F(bold=True, font_size=12))
    rows = [
        ("Daily Report", "KPI summary, 30-minute interval view, skill view and pooling check for one date."),
        ("Data", "ACD call log, exactly as PwC ships it (5,000 calls, 10 columns, text dates)."),
        ("Plan", "Published forecast: calls and AHT per 30-minute interval per skill, from the Python pipeline."),
        ("Config", "SLA, abandon target, ACW, shrinkage, max occupancy and variance tolerance."),
        ("Erlang Calculator", "Erlang C staffing in plain formulas: change calls and AHT, see the agents needed."),
    ]
    for i, (sheet, text) in enumerate(rows):
        ws.write(16 + i, 1, sheet, F(bold=True))
        ws.write(16 + i, 2, text)
    ws.write("B23", f"Source code, method and tests: {REPO_URL}", F(font_color=MUTED, italic=True))
    ws.write("B24", "Yellow cells with blue text are inputs. Everything else is built by the macro or the pipeline.",
             F(font_color=MUTED, italic=True))
    ws.activate()


def _write_report(wb, ws, F, report, plan_text, settings, layout):
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 0)
    ws.set_margins(left=0.4, right=0.4, top=0.5, bottom=0.5)
    ws.set_column(0, 0, 44)
    ws.set_column(1, 16, 10.5)
    ws.set_column(5, 5, 15)  # KPI status column
    ws.set_column(17, 17, 13)
    ws.set_column(18, 18, 3)
    ws.set_column(19, 19, 9)
    tol = settings.variance_tolerance
    r0 = lambda excel_row: excel_row - 1  # 1-based layout rows -> 0-based

    ws.write(r0(layout.title), 0, "PhoneNow Call Centre  |  Daily WFM / RTA Report", F(bold=True, font_size=16))
    ws.write(r0(layout.date_line), 0, report["date_line"], F(bold=True, font_size=12))
    ws.write(r0(layout.plan_line), 0, plan_text, F(font_color=MUTED))
    ws.write(r0(layout.built_line), 0, "Built by run_pipeline.py. Pick a date on the Control sheet and click "
                                       "Build Daily Report to rebuild it with the macro.", F(font_color=MUTED, italic=True))

    head = F(bold=True, bg_color=HEAD, text_wrap=True, align="center", bottom=1, bottom_color=RULE)
    head_left = F(bold=True, bg_color=HEAD, text_wrap=True, align="left", bottom=1, bottom_color=RULE)
    for c, text in enumerate(KPI_HEADERS):
        ws.write(r0(layout.kpi_header), c, text, head_left if c == 0 else head)
    for i, row in enumerate(report["kpis"]):
        r = r0(layout.kpi_first) + i
        cell = dict(bottom=1, bottom_color=HAIR)
        _put(ws, r, 0, row[0], F(**cell))
        for c in range(4):
            _put(ws, r, c + 1, row[c + 1], F(num_format=KPI_FORMATS[i][c], align="center", **cell))
        _put(ws, r, 5, row[5], F.status(status_of(row[5]), align="center", **cell))

    ws.write(r0(layout.iv_title), 0, "Interval view: all skills pooled, Erlang C sizing for the SLA",
             F(bold=True, font_size=12))
    ws.set_row(r0(layout.iv_header), 42)
    for c, text in enumerate(INTERVAL_HEADERS):
        ws.write(r0(layout.iv_header), c, text, head_left if c == 0 else head)
    ws.write(r0(layout.iv_header), 19, "SL target", head)
    for i, row in enumerate(report["intervals"] + [report["day_row"]]):
        r = r0(layout.iv_first) + i
        is_day = i == len(report["intervals"])
        cell = dict(bottom=1, bottom_color=HAIR)
        if is_day:
            cell = dict(bold=True, top=1, top_color=RULE, bottom=1, bottom_color=RULE)
        for c, value in enumerate(row):
            status = None
            if c == 4:
                status = tol_of(row[4], tol)
            elif c == 7:
                status = tol_of(row[7], tol)
            elif c in (10, 11) and row[2]:
                status = met_of(row[10] >= settings.sl_target) if c == 10 else met_of(row[11] <= settings.abandon_target)
            elif c in (15, 17) and not is_day:
                status = status_of(row[17])
            align = "left" if c == 0 else "center"
            _put(ws, r, c, value, F.status(status, num_format=IV_FORMATS[c], align=align, **cell))
        if not is_day:
            ws.write_number(r, 19, settings.sl_target, F(num_format="0%", font_color=MUTED, align="center"))
    ws.write(r0(layout.iv_note), 0,
             "Day row: agent columns show the peak interval; active agents = distinct agents who took calls that day. "
             f"Erlang C sizes each interval for {settings.sl_target:.0%} of calls answered in {settings.sl_seconds:g} s, "
             f"occupancy capped at {settings.max_occupancy:.0%}.",
             F(font_color=MUTED, italic=True))

    ws.write(r0(layout.sk_title), 0, "Skill view: each topic treated as a skill with its own queue",
             F(bold=True, font_size=12))
    ws.set_row(r0(layout.sk_header), 42)
    for c, text in enumerate(SKILL_HEADERS):
        ws.write(r0(layout.sk_header), c, text, head_left if c == 0 else head)
    for i in range(MAX_SKILL_ROWS):
        r = r0(layout.sk_first) + i
        used = i < len(report["skills"])
        row = report["skills"][i] if used else [None] * len(SKILL_HEADERS)
        border = dict(bottom=1, bottom_color=HAIR) if used else {}
        for c, value in enumerate(row):
            status = None
            if c in (3, 6):
                status = tol_of(value, tol)
            elif c in (7, 8) and row[2]:
                status = met_of(row[7] >= settings.sl_target) if c == 7 else met_of(row[8] <= settings.abandon_target)
            align = "left" if c == 0 else "center"
            _put(ws, r, c, value, F.status(status, num_format=SK_FORMATS[c], align=align, **border))

    pooling = report["pooling"]
    ws.write(r0(layout.pool_header), 0, pooling["header"], head_left)
    for c, text in enumerate(POOLING_HEADERS):
        ws.write(r0(layout.pool_header), c + 1, text, head)
    for i, row in enumerate(pooling["rows"]):
        r = r0(layout.pool_first) + i
        fmts = ["0.0", "0"] if i < 2 else ["0%", "0%"]
        _put(ws, r, 0, row[0], F(bottom=1, bottom_color=HAIR, bold=(i == 2)))
        for c in range(2):
            _put(ws, r, c + 1, row[c + 1], F(num_format=fmts[c], align="center", bottom=1, bottom_color=HAIR,
                                             bold=(i == 2)))

    _add_report_charts(wb, ws, settings, layout)


def _chart_style(chart, title, y_title, y_format, y_max=None):
    chart.set_title({"name": title, "name_font": {"name": "Arial", "size": 11, "bold": True, "color": INK},
                     "overlay": False})
    axis_font = {"name": "Arial", "size": 9, "color": MUTED}
    chart.set_x_axis({"num_font": axis_font, "line": {"color": RULE}, "major_tick_mark": "none",
                      "num_format": "hh:mm", "text_axis": True})
    y = {"num_font": axis_font, "num_format": y_format, "line": {"none": True},
         "major_gridlines": {"visible": True, "line": {"color": HAIR, "width": 0.75}},
         "name": y_title, "name_font": {"name": "Arial", "size": 9, "bold": False, "color": MUTED}, "min": 0}
    if y_max is not None:
        y["max"] = y_max
    chart.set_y_axis(y)
    chart.set_legend({"position": "bottom", "font": {"name": "Arial", "size": 9, "color": INK}})
    chart.set_chartarea({"border": {"none": True}})
    chart.set_plotarea({"border": {"none": True}})
    chart.set_size({"width": 520, "height": 300})


def _add_report_charts(wb, ws, settings, layout):
    first, last = layout.iv_first - 1, layout.iv_first - 2 + settings.n_intervals
    cats = ["Daily Report", first, 0, last, 0]
    rng = lambda col: ["Daily Report", first, col, last, col]
    name = lambda col: ["Daily Report", layout.iv_header - 1, col]  # series named by the table header
    line = lambda color, width=2.0, dash=None: {"color": color, "width": width, **({"dash_type": dash} if dash else {})}

    calls = wb.add_chart({"type": "column"})
    calls.add_series({"name": name(2), "categories": cats, "values": rng(2),
                      "fill": {"color": SLOT[0]}, "border": {"none": True}, "gap": 90})
    plan = wb.add_chart({"type": "line"})
    plan.add_series({"name": name(1), "categories": cats, "values": rng(1),
                     "line": line(SLOT[1]), "marker": {"type": "none"}})
    calls.combine(plan)
    _chart_style(calls, "Calls per interval: actual vs plan", "Calls", "0")

    sl = wb.add_chart({"type": "line"})
    sl.add_series({"name": name(10), "categories": cats, "values": rng(10),
                   "line": line(SLOT[0]), "marker": {"type": "circle", "size": 4,
                                                     "fill": {"color": SLOT[0]}, "border": {"color": SLOT[0]}}})
    sl.add_series({"name": name(11), "categories": cats, "values": rng(11),
                   "line": line(SLOT[1]), "marker": {"type": "circle", "size": 4,
                                                     "fill": {"color": SLOT[1]}, "border": {"color": SLOT[1]}}})
    sl.add_series({"name": name(19), "categories": cats, "values": rng(19),
                   "line": line(MUTED, 1.25, "dash"), "marker": {"type": "none"}})
    _chart_style(sl, "Service level and abandon rate by interval", "Share of offered calls", "0%", 1)
    sl.show_blanks_as("gap")

    agents = wb.add_chart({"type": "column"})
    agents.add_series({"name": name(16), "categories": cats, "values": rng(16),
                       "fill": {"color": SLOT[0]}, "border": {"none": True}, "gap": 90})
    needed = wb.add_chart({"type": "line"})
    needed.add_series({"name": name(13), "categories": cats, "values": rng(13),
                       "line": line(SLOT[1]), "marker": {"type": "none"}})
    needed.add_series({"name": name(14), "categories": cats, "values": rng(14),
                       "line": line(SLOT[2]), "marker": {"type": "none"}})
    agents.combine(needed)
    _chart_style(agents, "Agents: Erlang C need vs agents taking calls", "Agents", "0")

    row = layout.charts - 1
    ws.write(row - 1, 0, "Charts update when the macro rebuilds the tables above.",
             wb.add_format({"font_name": "Arial", "font_size": 9, "italic": True, "font_color": MUTED}))
    ws.insert_chart(row, 0, calls, {"x_offset": 2, "y_offset": 4})
    ws.insert_chart(row, 4, sl, {"x_offset": 30, "y_offset": 4})
    ws.insert_chart(row, 11, agents, {"x_offset": 30, "y_offset": 4})


def _write_data(ws, F, raw: pd.DataFrame):
    head = F(bold=True, bg_color=HEAD, bottom=1, bottom_color=RULE)
    for c, name in enumerate(raw.columns):
        ws.write_string(0, c, name, head)
    text, time_f, num = F(), F(num_format="h:mm:ss", align="right"), F(num_format="0")
    for r, rec in enumerate(raw.itertuples(index=False), start=1):
        for c, value in enumerate(rec):
            if value is None or (isinstance(value, float) and pd.isna(value)):
                continue
            if isinstance(value, dt.time):
                ws.write_datetime(r, c, value, time_f)
            elif isinstance(value, str):
                ws.write_string(r, c, value, text)
            else:
                ws.write_number(r, c, float(value), num)
    ws.set_column(0, 0, 9)
    ws.set_column(1, 1, 10)
    ws.set_column(2, 3, 11)
    ws.set_column(4, 4, 18)
    ws.set_column(5, 6, 13)
    ws.set_column(7, 7, 24)
    ws.set_column(8, 9, 17)
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, len(raw), len(raw.columns) - 1)


def _write_plan(ws, F, plan: pd.DataFrame):
    cols = ["Date", "Interval", "Skill", "Plan calls", "Plan AHT talk (s)", "Week start", "Published"]
    head = F(bold=True, bg_color=HEAD, bottom=1, bottom_color=RULE)
    for c, name in enumerate(cols):
        ws.write_string(0, c, name, head)
    date_f, time_f = F(num_format="yyyy-mm-dd"), F(num_format="hh:mm")
    calls_f, aht_f = F(num_format="0.0000"), F(num_format="0.0")
    for r, rec in enumerate(plan.itertuples(index=False), start=1):
        ws.write_datetime(r, 0, rec.date.to_pydatetime(), date_f)
        ws.write_number(r, 1, rec.interval_start_s / 86400, time_f)
        ws.write_string(r, 2, rec.skill)
        ws.write_number(r, 3, rec.plan_calls, calls_f)
        ws.write_number(r, 4, rec.plan_aht_talk_s, aht_f)
        ws.write_datetime(r, 5, rec.week_start.to_pydatetime(), date_f)
        ws.write_datetime(r, 6, rec.published.to_pydatetime(), date_f)
    ws.set_column(0, 1, 11)
    ws.set_column(2, 2, 18)
    ws.set_column(3, 6, 16)
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, len(plan), len(cols) - 1)
    ws.write(0, 8, "Forecast method", F(bold=True))
    notes = [
        "Published every Sunday for the coming Monday to Sunday week.",
        "Daily calls per skill = average of the same weekday over the previous 4 full weeks.",
        "Interval calls = daily calls x that interval's share of all calls in those 4 weeks.",
        "Plan AHT talk = mean talk time of answered calls for the skill in those 4 weeks.",
        "Built by wfm/forecast.py; values are rounded before use (calls 4 dp, AHT 0.1 s).",
    ]
    for i, note in enumerate(notes):
        ws.write(1 + i, 8, note, F(font_color=MUTED))
    ws.set_column(8, 8, 80)


CONFIG_ROWS = [
    # label, settings attribute, number format, editable, note
    ("SL target", "sl_target", "0%", True, "Share of offered calls to answer within the threshold (the 80 in 80/20)."),
    ("SL threshold (s)", "sl_seconds", "0", True, "Answer-time threshold for the service level (the 20 in 80/20)."),
    ("Abandon target", "abandon_target", "0.0%", True,
     "Highest acceptable share of abandoned calls. The data has no abandon time, so every unanswered call counts."),
    ("ACW (s)", "acw_seconds", "0", True,
     "After-call work per call, added to talk time to get AHT. Assumption: not in the dataset, so 0 by default."),
    ("Shrinkage", "shrinkage", "0%", True,
     "Assumption: breaks, training, meetings and absence (typical 30-35%). Heads to schedule = needed / (1 - shrinkage)."),
    ("Max occupancy", "max_occupancy", "0%", True, "Erlang C sizing also keeps agent occupancy at or below this."),
    ("Variance tolerance", "variance_tolerance", "0%", True, "Deviations from plan beyond plus or minus this are flagged."),
    ("Open time", "open_time", "hh:mm", False, "First interval of the day. Fixed when the workbook is generated."),
    ("Interval (minutes)", "interval_minutes", "0", False, "Interval length. Fixed when the workbook is generated."),
    ("Intervals per day", "n_intervals", "0", False, "Rows in the interval view. Fixed when the workbook is generated."),
]


def _write_config(ws, F, settings):
    ws.hide_gridlines(2)
    ws.set_column("A:A", 22)
    ws.set_column("B:B", 12)
    ws.set_column("C:C", 100)
    ws.write("A1", "Settings", F(bold=True, font_size=16))
    ws.write("A2", "Yellow cells are inputs used by the macro. Grey cells are fixed by the template: change them in "
                   "config.yaml and re-run the pipeline.", F(font_color=MUTED))
    head = F(bold=True, bg_color=HEAD, bottom=1, bottom_color=RULE)
    for c, text in enumerate(["Setting", "Value", "Notes"]):
        ws.write(3, c, text, head)
    for i, (label, attr, fmt, editable, note) in enumerate(CONFIG_ROWS):
        r = 4 + i
        style = dict(bg_color=INPUT_FILL, font_color=INPUT_INK) if editable else dict(bg_color=FIXED_FILL)
        ws.write(r, 0, label, F(bold=True))
        value = getattr(settings, attr)
        if attr == "open_time":
            value = settings.open_seconds / 86400
        ws.write_number(r, 1, float(value), F(num_format=fmt, align="center", border=1, border_color=RULE, **style))
        ws.write(r, 2, note, F(font_color=MUTED))


def _write_calculator(ws, F, settings):
    ws.hide_gridlines(2)
    ws.set_column("A:A", 34)
    ws.set_column("B:G", 14)
    ws.set_column("H:H", 3)
    ws.set_column("I:I", 70)
    ws.write("A1", "Erlang C staffing calculator", F(bold=True, font_size=16))
    ws.write("A2", "Plain Excel formulas, no macros needed. Erlang B = POISSON(N,A,FALSE)/POISSON(N,A,TRUE); "
                   "Erlang C, service level and ASA follow from it.", F(font_color=MUTED))
    head = F(bold=True, bg_color=HEAD, bottom=1, bottom_color=RULE)
    inputs = [  # label, value, format, note
        ("Calls per interval", 100, "0.0", "Example: the classic 100 calls per 30 minutes. This centre averages about 3."),
        ("AHT (s)", 180, "0", "Talk time plus after-call work. This centre: about 226 s, no ACW in the data."),
        ("Interval length (s)", settings.interval_seconds, "0", "1800 = 30 minutes"),
        ("SL target", settings.sl_target, "0%", ""),
        ("Answer within (s)", settings.sl_seconds, "0", ""),
        ("Max occupancy", settings.max_occupancy, "0%", ""),
        ("Shrinkage", settings.shrinkage, "0%", "Assumption, as on the Config sheet"),
    ]
    ws.write_row(3, 0, ["Input", "Value"], head)
    for i, (label, value, fmt, note) in enumerate(inputs):
        ws.write(4 + i, 0, label, F(bold=True))
        ws.write_number(4 + i, 1, float(value), F(num_format=fmt, align="center", bg_color=INPUT_FILL,
                                                  font_color=INPUT_INK, border=1, border_color=RULE))
        if note:
            ws.write(4 + i, 2, note, F(font_color=MUTED))
    calls, aht, ivs, target, t_s, occ, shrink = (v for _, v, _, _ in inputs)
    traffic = calls * aht / ivs
    n_rows = 100
    table = []
    for n in range(1, n_rows + 1):
        b = erlang_b(n, traffic)
        c = erlang_c(n, traffic)
        sl = service_level(n, traffic, aht, t_s)
        asa = average_speed_of_answer(n, traffic, aht)
        meets = n > traffic and sl >= target and traffic / n <= occ
        table.append((n, b, c, sl, None if n <= traffic else asa, traffic / n, meets))
    need = agents_required(calls, aht, target, t_s, ivs, occ)
    first, last = 23, 22 + n_rows  # 1-based rows of the table body

    ws.write_row(12, 0, ["Result", "Value"], head)
    results = [
        ("Traffic (Erlangs)", "=B5*B6/B7", traffic, "0.00"),
        ("Agents needed", f'=IF(B5<=0,0,IFERROR(INDEX($A${first}:$A${last},MATCH(TRUE,$G${first}:$G${last},0)),"over {n_rows}"))',
         need, "0"),
        ("Service level with that many agents", f'=IFERROR(INDEX($D${first}:$D${last},B15),"")',
         table[need - 1][3], "0.0%"),
        ("ASA (s)", f'=IFERROR(INDEX($E${first}:$E${last},B15),"")', table[need - 1][4], "0.0"),
        ("Occupancy", '=IFERROR(B14/B15,"")', traffic / need, "0.0%"),
        ("Heads to schedule after shrinkage", '=IFERROR(ROUNDUP(ROUND(B15/(1-B11),9),0),"")',
         scheduled_agents(need, shrink), "0"),
    ]
    for i, (label, formula, value, fmt) in enumerate(results):
        ws.write(13 + i, 0, label, F(bold=True))
        ws.write_formula(13 + i, 1, formula, F(num_format=fmt, align="center", bold=(i == 1),
                                                border=1, border_color=RULE), value)
    ws.write("A21", "Service level by number of agents", F(bold=True, font_size=12))
    ws.write_row(21, 0, ["Agents (N)", "Erlang B", "P(wait), Erlang C", "Service level", "ASA (s)", "Occupancy",
                         "Meets SLA and occupancy?"], F(bold=True, bg_color=HEAD, text_wrap=True, align="center",
                                                         bottom=1, bottom_color=RULE))
    ws.set_row(21, 30)
    fmts = ["0", "0.0000", "0.0000", "0.0%", "0.0", "0.0%", "General"]
    for i, (n, b, c, sl, asa, occ_n, meets) in enumerate(table):
        r = first + i  # 1-based
        cells = [
            (None, n),
            (f"=IF($B$14<=0,0,POISSON(A{r},$B$14,FALSE)/POISSON(A{r},$B$14,TRUE))", b),
            (f"=IF(A{r}<=$B$14,1,A{r}*B{r}/(A{r}-$B$14*(1-B{r})))", c),
            (f"=IF(A{r}<=$B$14,0,1-C{r}*EXP(-(A{r}-$B$14)*$B$9/$B$6))", sl),
            (f'=IF(A{r}<=$B$14,"",C{r}*$B$6/(A{r}-$B$14))', asa if asa is not None else ""),
            (f"=$B$14/A{r}", occ_n),
            (f"=AND(A{r}>$B$14,D{r}>=$B$8,F{r}<=$B$10)", meets),
        ]
        for c_idx, (formula, value) in enumerate(cells):
            fmt = F(num_format=fmts[c_idx], align="center", bottom=1, bottom_color=HAIR)
            if formula is None:
                ws.write_number(r - 1, c_idx, value, fmt)
            else:
                ws.write_formula(r - 1, c_idx, formula, fmt, value)
    ws.conditional_format(f"A{first}:G{last}", {
        "type": "formula", "criteria": f"=$A{first}=$B$15",
        "format": F(bold=True, bg_color=STATUS["good"][0], font_color=STATUS["good"][1]),
    })


def _write_lists(ws, F, dates):
    ws.write("A1", "Report dates", F(bold=True))
    for i, d in enumerate(dates, start=1):
        ws.write_datetime(i, 0, d.to_pydatetime(), F(num_format="ddd d mmm yyyy"))
    ws.set_column("A:A", 18)
    ws.hide()


# --------------------------------------------------------------------------- #
def vba_sources() -> dict[str, str]:
    return {path.stem: path.read_text(encoding="utf-8") for path in sorted(VBA_DIR.glob("*.bas"))}


WORKBOOK_CODE = """
Private Sub Workbook_Open()
    ' Refresh the calculator once macros are enabled
    On Error Resume Next
    Me.Worksheets("Erlang Calculator").Calculate
End Sub
"""


def build_workbook(path: Path, raw: pd.DataFrame, plan: pd.DataFrame, report: dict, plan_text: str,
                   settings: Settings, default_date: pd.Timestamp) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(str(path), {"default_format_properties": {"font_name": "Arial", "font_size": 10}})
    wb.set_properties({
        "title": "Call-centre daily WFM / RTA report",
        "subject": "Interval KPIs, Erlang C staffing and forecast vs actual for the PwC call-centre dataset",
        "author": "Farah Norhisham",
        "comments": f"Built by run_pipeline.py. Source: {REPO_URL}",
        "created": dt.datetime(2026, 12, 6),
    })
    F = Formats(wb)
    sheets = {name: wb.add_worksheet(name) for name in SHEETS}
    wb.set_vba_name("ThisWorkbook")
    codenames = []
    for i, name in enumerate(SHEETS, start=1):
        sheets[name].set_vba_name(f"Sheet{i}")
        codenames.append(f"Sheet{i}")

    dates = sorted(pd.to_datetime(raw["Date"]).dt.normalize().unique())
    dates = [pd.Timestamp(d) for d in dates]
    plan_dates = sorted(plan["date"].unique())
    plan_dates = [pd.Timestamp(d) for d in plan_dates]
    plan = plan.assign(interval_start_s=settings.open_seconds + plan["interval"] * settings.interval_seconds)

    _write_control(sheets["Control"], F, settings, dates, plan_dates, default_date)
    _write_report(wb, sheets["Daily Report"], F, report, plan_text, settings, Layout(settings.n_intervals))
    _write_data(sheets["Data"], F, raw)
    _write_plan(sheets["Plan"], F, plan)
    _write_config(sheets["Config"], F, settings)
    _write_calculator(sheets["Erlang Calculator"], F, settings)
    _write_lists(sheets["Lists"], F, dates)

    vba = build_vba_project(vba_sources(), codenames, workbook_code=WORKBOOK_CODE)
    wb.add_vba_project(io.BytesIO(vba), is_stream=True)
    wb.close()
    return path
