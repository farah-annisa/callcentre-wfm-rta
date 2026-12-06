# Call-centre WFM & RTA analytics

[![CI](https://github.com/Farah-Annisa/callcentre-wfm-rta/actions/workflows/ci.yml/badge.svg)](https://github.com/Farah-Annisa/callcentre-wfm-rta/actions/workflows/ci.yml)
[![Live dashboard](https://img.shields.io/badge/dashboard-live-257de0)](https://farah-annisa.github.io/callcentre-wfm-rta/)

PwC's call-centre dataset worked the way a workforce management (WFM) team and a real-time analyst (RTA) would: service level and abandon rate per skill every 30 minutes, Erlang C staffing for an 80/20 SLA, forecast vs actual reported as deviations from plan, and an Excel macro that builds the daily report.

**[Open the live dashboard](https://farah-annisa.github.io/callcentre-wfm-rta/)** · [Download the Excel workbook](excel/WFM_Daily_Report.xlsm) · [Method](#method) · [Run it yourself](#run-it-yourself)

![Dashboard: day at a glance and the intraday charts](docs/img/dashboard.png)

## Why this project

The Forage task (PwC Switzerland's Power BI job simulation) asks for a KPI dashboard of 5,000 calls, and plenty of people have built that one. Contact centres are run at a finer grain: 30-minute intervals, one queue per skill, a published forecast and the staffing it implies. This project adds the four things a WFM or RTA role works with every day:

| Addition | What it answers | Where |
|---|---|---|
| **Interval KPIs per skill** | Calls, service level (80/20), abandon rate, ASA and AHT for each topic, every 30 minutes | `outputs/interval_kpis.csv`, dashboard |
| **Erlang C staffing** | Agents each interval needed for 80/20, on the plan and on the calls that actually arrived; pooled vs separate skill queues | `wfm/erlang.py`, `outputs/interval_staffing_vs_plan.csv` |
| **Forecast vs actual** | A weekly plan, then volume and talk-time deviations by interval, day and week, plus forecast accuracy | `wfm/forecast.py`, `outputs/daily_vs_plan.csv`, `outputs/weekly_vs_plan.csv` |
| **Excel macro daily report** | One click builds the day's RTA report from the raw ACD call log and the plan | `excel/WFM_Daily_Report.xlsm`, `excel/vba/` |

## Findings

1. **Service level is far off target.** 7.5% of calls were answered within 20 seconds against an 80% target, and 18.9% were abandoned (target 5%).
2. **Headcount does not explain the miss.** At about 3 calls per 30 minutes and 225 s of talk time, Erlang C says a pooled team of 2 agents meets 80/20 in every interval. An average interval had 2.4 agents taking calls, and all 8 agents took calls on 89 of 90 days. In a live centre that gap sends the RTA after lost capacity: agents not in Ready state (adherence), routing, or ACD ring time. In this synthetic dataset, answer times are random (evenly spread from 10 to 125 s), so no staffing level would fix it.
3. **The plan is about as good as this data allows.** The four-week weekday-average forecast misses daily volume by 16.9% (WAPE), where randomness alone would cause 14.9%. At interval level the miss is 65.3% against a 63.5% floor. Calls arrive in pairs with identical timestamps, which doubles interval noise, so interval variance is best judged by its staffing impact, not by percentages.
4. **Cross-skilling is the biggest lever.** Five separate skill queues need 5.0 agents per interval; one shared queue needs 2.0, which is 60% fewer agent-hours for the same service level.

![Forecast vs actual: daily deviations from plan](docs/img/forecast_vs_actual.png)

## The Excel daily report

`excel/WFM_Daily_Report.xlsm` is the tool a real-time analyst would use at the end of a shift. Pick a date on the **Control** sheet and click **Build Daily Report**. The macro reads the raw ACD log (**Data**, exactly as PwC ships it) and the published forecast (**Plan**), then rebuilds the **Daily Report** sheet:

- **KPI summary**: plan vs actual for calls offered, AHT, service level, abandon rate, ASA, agent-hours and peak agents, each with a status.
- **Interval view**: all 18 intervals with plan vs actual calls and AHT, SL, abandon rate, ASA, the Erlang C agents needed on the plan and on actual calls, and a staffing flag (UNDER / OVER / ON PLAN).
- **Skill view** and a **pooling check** (separate queues vs one cross-skilled queue).
- Three charts that refresh with the tables, and an **Export PDF** button.

![Excel daily report built by the macro](docs/img/excel_daily_report.png)

**To use it**

1. Download the file, right-click it, choose **Properties** and tick **Unblock** (Windows blocks macros in downloaded files).
2. Open it and click **Enable Content**.
3. On **Control**, pick a date (the plan covers 1 Feb to 31 Mar 2021) and click **Build Daily Report**.
4. For a new day, paste the ACD export into **Data** (same 10 columns) and the new forecast into **Plan**, then build again.

The **Config** sheet holds the SLA, abandon target, ACW, shrinkage, occupancy cap and variance tolerance. The **Erlang Calculator** sheet does Erlang C in plain formulas (Erlang B = `POISSON(N,A,FALSE)/POISSON(N,A,TRUE)`), so it works even with macros off.

**How the workbook is built.** The VBA lives as plain text in [`excel/vba/`](excel/vba), so it can be read and diffed on GitHub. `run_pipeline.py` generates the `.xlsm` from those files: [`wfm/vba_project.py`](wfm/vba_project.py) writes the VBA project directly from Microsoft's published file-format specs (MS-OVBA, MS-CFB), so the workbook can be rebuilt on any OS without Excel. The test suite runs the macro in headless LibreOffice for five dates, with and without a plan, and checks every cell of the report against the Python version. To rebuild the macros by hand instead, open the Visual Basic editor (Alt+F11), choose File > Import File for each `.bas` file, and save the workbook as `.xlsm`.

## Method

### Data preparation

- **Skill** = the call's topic (Admin Support, Contract related, Payment related, Streaming, Technical Support). The centre view pools all five into one queue.
- **Interval** = 30 minutes from 09:00 to 18:00 (18 intervals). The 14 calls stamped exactly 18:00:00 join the 17:30 interval.
- Checks run before anything else are in `outputs/data_quality.csv`: 5,000 unique calls, every day from 1 Jan to 31 Mar 2021, wait and talk time blank exactly when a call was abandoned, and none of the abandoned calls marked resolved.

### Interval KPIs

| KPI | Definition |
|---|---|
| Service level | calls answered within 20 s ÷ calls offered. Abandoned calls count against it (the strict convention), since the data has no abandon time |
| Abandon rate | unanswered calls ÷ calls offered |
| ASA | mean speed of answer of answered calls |
| AHT | mean talk time + after-call work (ACW is an assumption, 0 s by default) |

### Erlang C staffing

Traffic A = calls × AHT ÷ 1,800 s. With N agents, Erlang C gives the probability that a call waits, computed with the stable Erlang B recursion:

```
B(0) = 1,  B(k) = A·B(k-1) / (k + A·B(k-1))
C(N) = N·B(N) / (N - A·(1 - B(N)))
Service level = 1 - C(N)·exp(-(N - A)·20 / AHT)      ASA = C(N)·AHT / (N - A)
```

The agents needed are the smallest N that meets 80/20 with occupancy at or below 85%. Heads to schedule = agents needed ÷ (1 − shrinkage), rounded up. Each interval is sized twice: on the plan (planned calls and AHT) and on the calls that actually arrived. The difference is the **staffing impact** behind each UNDER / OVER flag. If nobody answered in an interval, its actual workload is sized with that skill's AHT for the day.

### Forecast (the plan)

Published every Sunday for the next Monday to Sunday, from the previous four full weeks:

1. Daily calls per skill = average of the same weekday over those four weeks.
2. Intraday profile = each interval's share of all calls in those weeks.
3. Interval plan = daily calls × interval share; plan AHT = mean talk time per skill.

The first plan week starts Monday 1 Feb 2021, so the forecast-vs-actual period has 59 days. The published plan is rounded (calls to 4 dp, AHT to 0.1 s) before anything else uses it, so Python, the Excel macro and the dashboard all start from identical numbers.

### Deviations and accuracy

Deviation = actual − plan, reported as a share of plan for calls, AHT and Erlang C agent-hours, at interval, day and week level. Days beyond ±15% are flagged. Accuracy is WAPE (sum of |actual − plan| ÷ sum of actual) and bias. Each WAPE sits next to a **noise floor**: the error that a perfect forecast of the mean would still show. 94% of timestamps carry exactly two calls, so the floor models paired arrivals (X = 2 × Poisson(λ/2)).

### Assumptions

| Setting | Value | Why |
|---|---|---|
| SLA | 80% in 20 s | the brief's target |
| Abandon target | 5% | common industry target |
| ACW | 0 s | not in the data; set your centre's value in `config.yaml` |
| Shrinkage | 30% | assumption (typical range 30 to 35%) |
| Max occupancy | 85% | common planning cap |
| Variance tolerance | ±15% | flag threshold for deviations |

All of them live in [`config.yaml`](config.yaml) (and on the workbook's Config sheet). The dashboard lets you change them in the browser.

## Data caveats

- The dataset is synthetic. Arrivals are flat across hours and weekdays, talk time is evenly spread from 30 to 420 s and speed of answer from 10 to 125 s. Real centres show strong intraday and weekday patterns; the method is the same.
- There are no shift, login or adherence records, so "active agents" means agents who took at least one call in the interval, a lower bound on agents logged in.
- At about 3 calls per interval (0.6 per skill), interval-level percentages swing widely. That is why the flags use Erlang C staffing impact rather than raw variance.

## Run it yourself

```bash
git clone https://github.com/Farah-Annisa/callcentre-wfm-rta.git
cd callcentre-wfm-rta
python -m venv .venv && source .venv/bin/activate    # Windows: .venv\Scripts\activate
pip install -r requirements.txt -r requirements-dev.txt
python run_pipeline.py      # writes outputs/*.csv, the .xlsm and the dashboard data
pytest                      # 55 tests
python -m http.server -d docs 8000    # dashboard at http://localhost:8000
```

Change a value in `config.yaml` and run `python run_pipeline.py` again. Use `--date 2021-03-15` to choose the day the workbook opens on.

## Testing

| Test | What it proves |
|---|---|
| `tests/test_erlang.py` | Erlang C matches the closed-form factorial formula and the textbook example (100 calls, 180 s: 14 agents, 88.8%) |
| `tests/test_kpis_and_forecast.py` | interval boundaries, SL and abandon definitions, a plan that only uses earlier weeks, headline numbers |
| `tests/test_vba_project.py` | the VBA writer: compression round trips, decrypts values Excel itself wrote, valid compound file |
| `tests/test_excel_macro.py` | runs the VBA macro in LibreOffice and compares its report with Python, cell by cell |
| `tests/js/check_dashboard.js` | the dashboard's JavaScript engine reproduces 154,515 values from the Python outputs |

GitHub Actions runs all of them on every push.

## Repository layout

```
├── run_pipeline.py              # one command: data -> CSVs, workbook, dashboard data
├── config.yaml                  # SLA and staffing assumptions
├── wfm/
│   ├── load.py                  # load, clean, data-quality checks
│   ├── kpis.py                  # interval KPIs per skill
│   ├── erlang.py                # Erlang B/C, service level, ASA, agents, shrinkage
│   ├── forecast.py              # weekly plan
│   ├── plan_vs_actual.py        # deviations, staffing, accuracy, pooling
│   ├── report.py                # the one-day report the macro rebuilds
│   ├── excel_book.py            # writes the .xlsm
│   ├── vba_project.py           # writes vbaProject.bin from the .bas files
│   └── dashboard.py             # exports docs/assets/data.js
├── excel/
│   ├── WFM_Daily_Report.xlsm    # the macro-enabled workbook
│   └── vba/                     # modDailyReport.bas, modErlangC.bas
├── docs/                        # GitHub Pages dashboard (HTML, CSS, JS)
├── outputs/                     # CSV results
├── tests/
├── tools/libreoffice_uno.py     # runs macros in headless LibreOffice for the tests
└── data/raw/                    # the original PwC file
```

## Data source and credit

`01 Call-Center-Dataset.xlsx` from PwC Switzerland's Power BI job simulation on [Forage](https://www.theforage.com/), Task 1 "Call Centre Trends". It is included unmodified so the results can be reproduced; the data belongs to PwC. See [`data/raw/README.md`](data/raw/README.md).

## Author

**Farah Norhisham**, Master of Data Science student at Universiti Malaya · [LinkedIn](https://www.linkedin.com/in/farahannisa-norhisham) · [GitHub](https://github.com/Farah-Annisa)

The code is MIT-licensed (see [LICENSE](LICENSE)).
