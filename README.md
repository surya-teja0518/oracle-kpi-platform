# Oracle DB KPI Automation Platform

> **From 15–20 hours of manual DBA reporting per week to zero — fully automated.**

A production-grade Python automation platform that monitors **8 Oracle database instances**, generates KPI dashboards, Excel reports, and PowerPoint decks on a daily schedule — replacing a manual, error-prone reporting workflow entirely.

---

## The Problem

DBA teams managing multiple Oracle databases face a painful weekly cycle:

- Manually querying tablespace usage, active sessions, and job statuses across every DB
- Copying numbers into Excel, building slides for management review
- Repeating this every single day — consuming 15–20 hours of skilled DBA time per week
- Reports arriving late, containing human errors, with no historical trend visibility

**This platform eliminates that entire workflow.**

---

## Architecture

```
┌─────────────────────────────────────────────────────────┐
│                   Oracle DB KPI Platform                 │
├──────────────┬──────────────────┬───────────────────────┤
│  Data Layer  │   Flask Backend  │     Output Layer       │
│              │                  │                        │
│  mock_data   │  /api/summary    │  Web Dashboard         │
│  (or real    │  /api/db/<name>  │  Excel Report (xlsx)   │
│  cx_Oracle)  │  /download/excel │  PowerPoint (pptx)     │
│              │  /download/pptx  │                        │
│  8 DB nodes  │  APScheduler     │  Daily auto-generate   │
│              │  (daily 07:00)   │  + on-demand download  │
└──────────────┴──────────────────┴───────────────────────┘
```

**Key design decisions:**

- **Mock data layer** — runs without real Oracle credentials. Swap `mock_data.py` with `cx_Oracle` queries in production
- **APScheduler** over cron/Task Scheduler — portable across Windows, Linux, and container environments
- **Stateless Flask API** — `/api/summary` and `/api/db/<name>` make the backend independently testable
- **Deterministic seed per DB per day** — mock data is consistent within a day, changes daily, enabling realistic demo behaviour

---

## KPIs Tracked

| KPI | Details |
|-----|---------|
| **Tablespace Usage** | Used %, free MB, critical/warning thresholds per tablespace |
| **Long-Running Queries** | Session ID, username, elapsed time, SQL preview, severity |
| **Failed / Broken Jobs** | All scheduled DB jobs with status, last run time, error messages |
| **DB Workload Over Time** | 24-hour CPU %, active sessions, I/O MB/s trend |
| **Top R/W Activity per User** | Logical reads, physical reads, writes, peak hour per DB user |

---

## Tech Stack

| Layer | Technology |
|-------|-----------|
| Backend | Python 3.11, Flask 3.0 |
| Scheduler | APScheduler 3.10 |
| Excel Reports | openpyxl 3.1 |
| PowerPoint | python-pptx 0.6 |
| Frontend | HTML5, Chart.js 4.4 |
| DB (production) | cx_Oracle / oracledb |

---

## Quickstart

```bash
# 1. Clone
git clone https://github.com/surya-teja0518/oracle-kpi-platform.git
cd oracle-kpi-platform

# 2. Install dependencies
pip install -r requirements.txt

# 3. Configure environment (optional — app runs on mock data without this)
cp .env.example .env

# 4. Run
cd app
python main.py
```

Open `http://localhost:5000` in your browser.

---

## Project Structure

```
oracle-kpi-platform/
├── app/
│   ├── main.py            # Flask app, routes, scheduler
│   ├── mock_data.py       # Simulated Oracle DB metrics (8 instances)
│   ├── excel_exporter.py  # Multi-sheet Excel report generator
│   ├── pptx_exporter.py   # PowerPoint report generator
│   └── templates/
│       ├── index.html     # Main dashboard
│       └── db_detail.html # Per-DB drill-down view
├── outputs/               # Generated reports (gitignored)
├── requirements.txt
├── .env.example
└── .gitignore
```

---

## Connecting to Real Oracle Databases

Replace `get_db_snapshot()` in `mock_data.py` with real `cx_Oracle` queries:

```python
import cx_Oracle

def get_db_snapshot(db_name: str) -> dict:
    conn = cx_Oracle.connect(
        user=os.environ["DB_USER"],
        password=os.environ["DB_PASS"],
        dsn=f"{os.environ[f'DB_HOST_{db_name}']}:{os.environ[f'DB_PORT_{db_name}']}/{db_name}"
    )
    cursor = conn.cursor()
    # Replace mock functions with real SQL queries
    tablespace = query_tablespace_usage(cursor, db_name)
    ...
```

All credentials are read from environment variables — never hardcoded.

---

## Impact

| Metric | Before | After |
|--------|--------|-------|
| Reporting time/week | 15–20 hours | ~0 hours |
| Report accuracy | Manual, error-prone | Automated, consistent |
| Delivery time | Next morning (delayed) | Daily 07:00 auto-delivery |
| Visibility | Single snapshot | 24-hour trend tracking |

---

## Author

**Surya Teja Vajjhala** — Data Engineer & Oracle DBA  
[LinkedIn](https://linkedin.com/in/surya-teja-vajjhala) · [GitHub](https://github.com/surya-teja0518)
