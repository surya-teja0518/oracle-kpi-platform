"""
mock_data.py
------------
Simulates Oracle DB metrics for 8 generic database instances.
In production, replace generate_*() functions with real cx_Oracle queries.
"""

import random
from datetime import datetime, timedelta

# 8 generic DB instances
DB_INSTANCES = [
    "PRODDB01", "PRODDB02", "PRODDB03", "PRODDB04",
    "DRDB01",   "DRDB02",   "REPORTDB", "ARCHIVEDB"
]

DB_ENVIRONMENTS = {
    "PRODDB01": "Production",
    "PRODDB02": "Production",
    "PRODDB03": "Production",
    "PRODDB04": "Production",
    "DRDB01":   "Disaster Recovery",
    "DRDB02":   "Disaster Recovery",
    "REPORTDB": "Reporting",
    "ARCHIVEDB":"Archive",
}

# ── Tablespace Usage ─────────────────────────────────────────────────────────

TABLESPACE_NAMES = ["SYSTEM", "SYSAUX", "USERS", "TEMP", "UNDOTBS1", "APP_DATA", "APP_IDX", "AUDIT_DATA"]

def generate_tablespace_usage(db_name: str) -> list[dict]:
    random.seed(hash(db_name + str(datetime.now().date())))
    rows = []
    for ts in TABLESPACE_NAMES:
        total_mb = random.choice([10240, 20480, 51200, 102400])
        used_pct = random.uniform(30, 98) if ts in ("APP_DATA", "UNDOTBS1") else random.uniform(10, 70)
        used_mb = round(total_mb * used_pct / 100, 1)
        rows.append({
            "db": db_name,
            "tablespace": ts,
            "total_mb": total_mb,
            "used_mb": used_mb,
            "free_mb": round(total_mb - used_mb, 1),
            "used_pct": round(used_pct, 1),
            "status": "CRITICAL" if used_pct >= 90 else "WARNING" if used_pct >= 75 else "OK"
        })
    return rows


# ── Long-Running Queries ─────────────────────────────────────────────────────

SAMPLE_SQL = [
    "SELECT /*+ FULL(t) */ COUNT(*) FROM transactions t WHERE ...",
    "UPDATE account_balances SET balance = balance + :delta WHERE ...",
    "DELETE FROM audit_log WHERE log_date < SYSDATE - 90",
    "INSERT INTO report_staging SELECT * FROM daily_summary WHERE ...",
    "SELECT a.*, b.details FROM orders a JOIN order_items b ON ...",
    "MERGE INTO dim_customer USING staging_customer ON (id = src_id) ...",
    "CALL reconcile_accounts(:start_dt, :end_dt)",
    "SELECT MAX(seq_no) FROM event_log WHERE source_system = :sys",
]

def generate_long_running_queries(db_name: str) -> list[dict]:
    random.seed(hash(db_name + "lrq" + str(datetime.now().hour)))
    count = random.randint(0, 6)
    rows = []
    for i in range(count):
        elapsed = random.randint(300, 14400)          # 5 min – 4 hrs in seconds
        rows.append({
            "db": db_name,
            "session_id": random.randint(100, 9999),
            "username": random.choice(["APP_USER", "BATCH_USER", "REPORT_USER", "DBA_USER", "ETL_USER"]),
            "elapsed_sec": elapsed,
            "elapsed_hms": str(timedelta(seconds=elapsed)),
            "sql_text": random.choice(SAMPLE_SQL),
            "status": "CRITICAL" if elapsed > 7200 else "WARNING" if elapsed > 1800 else "INFO",
            "machine": f"APP-SRV-{random.randint(1,5):02d}",
        })
    return sorted(rows, key=lambda x: x["elapsed_sec"], reverse=True)


# ── Failed Jobs / Alerts ─────────────────────────────────────────────────────

JOB_NAMES = [
    "NIGHTLY_ARCHIVE", "STATS_GATHER", "BACKUP_VERIFY",
    "PURGE_AUDIT_LOG", "ETL_DAILY_LOAD", "INDEX_REBUILD",
    "REPORT_REFRESH", "ALERT_LOG_ROTATE"
]

def generate_failed_jobs(db_name: str) -> list[dict]:
    random.seed(hash(db_name + "jobs" + str(datetime.now().date())))
    rows = []
    for job in JOB_NAMES:
        status = random.choices(["SUCCESS", "FAILED", "RUNNING", "BROKEN"],
                                weights=[70, 10, 15, 5])[0]
        last_run = datetime.now() - timedelta(hours=random.randint(1, 24))
        rows.append({
            "db": db_name,
            "job_name": job,
            "status": status,
            "last_run": last_run.strftime("%Y-%m-%d %H:%M"),
            "duration_sec": random.randint(10, 3600) if status != "BROKEN" else None,
            "error_msg": "ORA-12345: Job execution failed" if status == "FAILED" else
                         "ORA-23421: Job broken, manual intervention required" if status == "BROKEN" else None,
        })
    return rows


# ── DB Workload Over Time (last 24 hrs) ──────────────────────────────────────

def generate_workload_trend(db_name: str) -> list[dict]:
    random.seed(hash(db_name + "wl"))
    now = datetime.now().replace(minute=0, second=0, microsecond=0)
    rows = []
    base_load = random.randint(20, 60)
    for h in range(24):
        ts = now - timedelta(hours=23 - h)
        # Simulate business-hours spike
        hour = ts.hour
        if 9 <= hour <= 18:
            load = min(100, base_load + random.randint(20, 45))
        elif 0 <= hour <= 5:
            load = max(5, base_load - random.randint(10, 30))
        else:
            load = base_load + random.randint(-10, 15)
        rows.append({
            "db": db_name,
            "timestamp": ts.strftime("%H:%M"),
            "active_sessions": random.randint(5, 80),
            "cpu_pct": max(0, min(100, load + random.randint(-5, 5))),
            "io_mbps": round(random.uniform(10, 500), 1),
            "wait_events": random.randint(0, 50),
        })
    return rows


# ── Top R/W Hours per User ───────────────────────────────────────────────────

DB_USERS = ["APP_USER", "BATCH_USER", "REPORT_USER", "ETL_USER", "DBA_USER",
            "READ_ONLY", "ARCHIVE_USER", "API_USER"]

def generate_user_rw_stats(db_name: str) -> list[dict]:
    random.seed(hash(db_name + "rw" + str(datetime.now().date())))
    rows = []
    for user in DB_USERS:
        reads = random.randint(1000, 500000)
        writes = random.randint(100, 200000)
        peak_hour = random.randint(0, 23)
        rows.append({
            "db": db_name,
            "username": user,
            "logical_reads": reads,
            "physical_reads": int(reads * random.uniform(0.05, 0.4)),
            "writes": writes,
            "peak_hour": f"{peak_hour:02d}:00",
            "sessions_today": random.randint(1, 50),
            "top_operation": random.choice(["SELECT", "INSERT", "UPDATE", "DELETE", "MERGE"]),
        })
    return sorted(rows, key=lambda x: x["logical_reads"], reverse=True)


# ── Aggregate: full snapshot for one DB ──────────────────────────────────────

def get_db_snapshot(db_name: str) -> dict:
    tablespace = generate_tablespace_usage(db_name)
    jobs = generate_failed_jobs(db_name)
    long_queries = generate_long_running_queries(db_name)

    critical_ts = sum(1 for t in tablespace if t["status"] == "CRITICAL")
    warning_ts  = sum(1 for t in tablespace if t["status"] == "WARNING")
    failed_jobs = sum(1 for j in jobs if j["status"] in ("FAILED", "BROKEN"))
    critical_queries = sum(1 for q in long_queries if q["status"] == "CRITICAL")

    overall = "CRITICAL" if (critical_ts or failed_jobs or critical_queries) else \
              "WARNING"  if warning_ts else "OK"

    return {
        "db_name":       db_name,
        "environment":   DB_ENVIRONMENTS.get(db_name, "Unknown"),
        "overall_status": overall,
        "tablespace":    tablespace,
        "jobs":          jobs,
        "long_queries":  long_queries,
        "workload":      generate_workload_trend(db_name),
        "user_rw":       generate_user_rw_stats(db_name),
        "generated_at":  datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def get_all_snapshots() -> list[dict]:
    return [get_db_snapshot(db) for db in DB_INSTANCES]


def get_summary() -> dict:
    snapshots = get_all_snapshots()
    return {
        "total_dbs":    len(snapshots),
        "critical":     sum(1 for s in snapshots if s["overall_status"] == "CRITICAL"),
        "warning":      sum(1 for s in snapshots if s["overall_status"] == "WARNING"),
        "healthy":      sum(1 for s in snapshots if s["overall_status"] == "OK"),
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "snapshots":    snapshots,
    }
