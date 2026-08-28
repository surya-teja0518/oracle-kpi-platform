# CLAUDE.md

Guidance for Claude Code (and other agents) working in this repository.

## What this is

Oracle DB KPI Automation Platform — a Flask web app that monitors 8 Oracle
database instances (currently simulated via mock data) and generates KPI
dashboards, Excel reports, and PowerPoint decks on a daily schedule.

## Stack

- **Language**: Python 3.11
- **Web framework**: Flask 3.0 (`flask`)
- **Scheduler**: APScheduler 3.10 (`apscheduler`) — runs a background cron job
  daily at 07:00 to generate reports
- **Excel generation**: openpyxl 3.1
- **PowerPoint generation**: python-pptx 0.6
- **Frontend**: server-rendered Jinja2 templates + Chart.js (loaded via CDN
  in the templates, not vendored)
- **Data source**: mock/simulated data (`app/mock_data.py`); designed to be
  swapped for real Oracle queries via `cx_Oracle`/`oracledb` in production

No database, no build step, no frontend bundler. Single Flask process.

## Folder structure

```
oracle-kpi-platform/
├── run.py                 # Entry point — `python run.py` starts the app
├── Dockerfile              # Container build
├── requirements.txt        # Python dependencies
├── .env.example             # Example environment variables
├── app/
│   ├── main.py              # Flask app: routes, scheduler wiring, entry point
│   ├── mock_data.py         # Simulated Oracle DB metrics for 8 instances
│   ├── excel_exporter.py    # Builds the multi-sheet .xlsx KPI report
│   ├── pptx_exporter.py     # Builds the .pptx KPI slide deck
│   └── templates/
│       ├── index.html       # Main dashboard (all 8 DBs, summary view)
│       └── db_detail.html   # Per-database drill-down view
└── outputs/                 # Generated reports land here (gitignored, created at runtime)
```

## What each module does

- **`app/main.py`** — Creates the Flask app, registers routes, starts the
  APScheduler background job. Routes:
  - `/` — dashboard (renders `index.html`)
  - `/db/<db_name>` — per-DB detail page
  - `/api/summary`, `/api/db/<db_name>`, `/api/db/<db_name>/workload` — JSON
    endpoints
  - `/download/excel`, `/download/pptx` — generate and stream a report
    on demand
  - Scheduled job (`scheduled_report`) generates both reports daily at 07:00
    and writes them to `outputs/`.

- **`app/mock_data.py`** — Generates deterministic, per-day-seeded fake
  Oracle metrics: tablespace usage, long-running queries, failed/broken
  jobs, 24-hour workload trend, and per-user read/write stats, for the 8
  hardcoded `DB_INSTANCES`. `get_summary()` is the top-level aggregate used
  by both the dashboard and the report generators. **This is the module to
  replace with real `cx_Oracle`/`oracledb` queries in production** — keep
  the same function signatures (`get_summary()`, `get_db_snapshot(db_name)`)
  so the rest of the app doesn't need to change.

- **`app/excel_exporter.py`** — `generate_excel_report(summary, output_path)`
  builds a 5-sheet workbook (Summary, Tablespace Usage, Long Running
  Queries, Job Status, User R/W Stats) with conditional status
  colour-coding and a bar chart.

- **`app/pptx_exporter.py`** — `generate_pptx_report(summary, output_path)`
  builds a 5-slide deck (Title, Executive Summary, Tablespace, Jobs,
  User R/W) mirroring the Excel report for management-facing review.

- **`app/templates/`** — Jinja2 templates for the dashboard and per-DB
  drill-down; pull data from the context passed by `main.py`'s routes.

## Running locally

```bash
pip install -r requirements.txt
python run.py
```

`run.py` is a thin shortcut that execs `app/main.py` (which is where the
Flask app, routes, and `if __name__ == "__main__":` startup block actually
live — imports inside `app/` are relative to that directory, so run either
`python run.py` from the repo root or `python main.py` from inside `app/`,
not `python app/main.py` from the root).

Config is via environment variables (`PORT`, `FLASK_DEBUG`) — see
`.env.example`. The app runs fully on mock data with no `.env` required.

## Running in Docker

```bash
docker build -t oracle-kpi-platform .
docker run -p 5000:5000 oracle-kpi-platform
```

## Conventions / notes for future changes

- Keep `mock_data.py`'s public function signatures stable
  (`get_summary`, `get_db_snapshot`, `get_all_snapshots`) — both exporters
  and the routes depend on the exact dict shape they return.
- Status values used throughout (`CRITICAL` / `WARNING` / `OK`,
  `FAILED` / `BROKEN` / `SUCCESS` / `RUNNING`) are matched by string in the
  exporters and templates for colour-coding — if you add a new status
  value, update the colour maps in `excel_exporter.py` and
  `pptx_exporter.py` too.
- Generated reports go to `outputs/`, which is gitignored — don't commit
  anything from there.
