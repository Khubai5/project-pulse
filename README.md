# ProjectPulse: project tracking & KPI dashboard

ProjectPulse turns one Excel project tracker into a live dashboard and a weekly status report. It covers schedule, earned value, RAG status and risks. A project manager updates the workbook on Friday. The dashboard, the Excel and PDF status reports and the risk early warnings all follow from it.

I built it to practise the reporting side of project management: tracking a plan against its baseline, picking KPIs that show trouble early, and writing a status report that tells stakeholders what changed and what needs a decision.

![Overview](docs/screenshots/overview.png)

## What it does

| Area | What you get |
|---|---|
| **Project plan** | Baseline vs forecast dates, % complete, dependencies and milestones for every task, in an Excel Table |
| **Schedule** | Gantt chart of forecast bars coloured by status, with baseline-finish markers, milestones and a status-date line |
| **KPIs** | SPI, CPI, EAC, % complete vs planned, forecast finish slip, task burn-up, open-defect trend |
| **RAG status** | Overall, schedule, cost and risk ratings from simple, written-down rules (see below), per workstream as well |
| **Risk register** | 5x5 probability x impact scoring, heat map, and **early-warning flags** that fire before a risk becomes an issue |
| **Status report** | One click (or one scheduled job) produces a formatted Excel and PDF weekly report |
| **Excel version** | The same logic built with Excel formulas, conditional formatting, data validation and native charts, so it works without Python |

## Screenshots

| Schedule | KPI trends |
|---|---|
| ![Gantt](docs/screenshots/schedule.png) | ![KPIs](docs/screenshots/kpi_trends.png) |

| Risk register | Weekly status report |
|---|---|
| ![Risks](docs/screenshots/risk_register.png) | ![Report](docs/screenshots/status_report.png) |

**Excel dashboard** (`data/sample_project.xlsx`, Dashboard sheet: formulas and native charts only):

![Excel dashboard](docs/screenshots/excel_dashboard.png)

**Generated PDF report** ([full file](reports/sample/status_report_2026-12-11.pdf)):

![PDF report](docs/screenshots/pdf_report-1.png)

## Sample project

The sample is a fictional 7-month release of the firmware and companion app for a patient-monitoring device. It has seven workstreams (Requirements & Design, Firmware, Mobile App, Verification & Validation, Regulatory & Quality, Manufacturing Readiness and Launch), 24 tasks, 5 milestones, 12 risks and 15 weeks of KPI history. The status date is 11 Dec 2026. All names and numbers are made up.

On that date the dashboard shows the project as **Red** overall:

* SPI 0.89 and CPI 0.94, with 54% earned against 61% planned
* the alarm-management module is 21 days late, which pushes *Firmware code complete* out by 5 days and the release date by 7 days
* risk R03 (a test rig delay squeezing the V&V window) is High, and its mitigation was due on 4 Dec and has not started. That alone makes the project Red under the rules, even though no milestone has slipped more than 10 days yet. This is the early warning the tool is built to raise.

## How the numbers work

All rules are in [`pulse/metrics.py`](pulse/metrics.py) and [`pulse/risks.py`](pulse/risks.py), and the Excel workbook repeats them as formulas. The two agree on the sample data. I checked this by recalculating the workbook in LibreOffice and comparing the results with the Python output.

**Earned value**

* Planned % = share of the task's baseline duration elapsed on the status date
* PV = budget x planned %, EV = budget x % complete, AC = actual cost
* SPI = EV / PV (below 1 means behind schedule), CPI = EV / AC (below 1 means over budget), EAC = budget / CPI

**Task status** (checked in this order)

1. Complete: 100% done
2. Overdue: forecast finish has passed and the task is not done
3. At Risk: more than 10 points behind the planned %
4. Not Started: start date is in the future and nothing is done yet
5. At Risk: work has started and the forecast finish is later than the baseline
6. On Track: anything else

**RAG**

* SPI and CPI: Green at 0.95 or above, Amber at 0.85 or above, Red below that
* Milestones: Red if a milestone is overdue or slips more than 10 days, Amber if any milestone slips
* Risk: Red if a High risk has an overdue mitigation, Amber if any High risk is open
* Overall: the worst of the four

**Risk early warnings** (only for risks that are not closed)

* High exposure: score of 15 or more
* Mitigation overdue
* Mitigation due within 14 days and still *Open*, meaning nobody has started on it
* The linked task is Overdue or At Risk
* The owner has marked the trend as *Rising*

## Run it

```bash
git clone https://github.com/Khubai5/project-pulse.git
cd project-pulse
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt

streamlit run app.py                 # dashboard at http://localhost:8501
python scripts/generate_report.py    # writes reports/status_report_<date>.xlsx and .pdf
```

To use your own project, download the sample workbook from the sidebar, replace the rows, and upload it. You can also pass a workbook path to `generate_report.py`.

```bash
python scripts/generate_report.py my_project.xlsx --as-of 2026-12-18 --out reports/
```

To rebuild the sample workbook: `python scripts/build_sample_workbook.py`
To run the tests: `pip install -r requirements-dev.txt && pytest`

## Automation

`scripts/generate_report.py` needs no input, so it can be scheduled:

* **GitHub Actions**: [`.github/workflows/weekly-report.yml`](.github/workflows/weekly-report.yml) runs the tests on every push. Every Friday at 17:00 IST it also builds the status report and attaches it to the run as a downloadable artifact.
* **Windows Task Scheduler or cron**: point the job at the team's tracker on a shared drive.
* **Power BI / Power Automate**: the workbook keeps its data in named Excel Tables (`tblTasks`, `tblRisks`, `tblKPI`) and the status date in a named cell (`StatusDate`). Power BI and Power Automate can read them without any reshaping.

## Workbook layout

| Sheet | Contents |
|---|---|
| `Dashboard` | KPI tiles, overall RAG, workstream summary (COUNTIFS / SUMIFS), risk heat map, 3 charts |
| `Settings` | Project name, **status date** (drives every formula), RAG thresholds |
| `Tasks` | Input columns plus formula columns: Planned %, Slip, Status, PV, EV |
| `Risks` | Input columns plus Score, Rating and Early Warning formulas |
| `KPI_History` | One row per week: PV, EV, AC, tasks planned/done, defects, SPI/CPI |

## Project structure

```
app.py                          Streamlit dashboard (5 tabs)
pulse/data.py                   load and validate the workbook
pulse/metrics.py                planned %, task status, earned value, RAG
pulse/risks.py                  risk scoring, early warnings, heat map
pulse/report.py                 weekly status report -> Excel and PDF
scripts/build_sample_workbook.py builds the formula-driven sample tracker
scripts/generate_report.py      command-line / scheduled report
tests/                          25 pytest tests for the rules and exports
```

## Tech

Python, pandas, Streamlit, Plotly, openpyxl (Excel formulas, tables, conditional formatting, charts), ReportLab (PDF), pytest, GitHub Actions.

## Ideas for next steps

* Critical-path calculation from the `Depends On` column
* A change log that compares this week's snapshot with last week's
* Email the PDF to stakeholders from the scheduled job
