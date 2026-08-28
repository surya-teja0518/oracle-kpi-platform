"""
main.py
-------
Flask application for Oracle DB KPI Automation Platform.
Serves the web dashboard and triggers report generation.
"""

from flask import Flask, render_template, jsonify, send_file, redirect, url_for
from apscheduler.schedulers.background import BackgroundScheduler
from datetime import datetime
import os
import logging

from mock_data import get_summary, get_db_snapshot, DB_INSTANCES
from excel_exporter import generate_excel_report
from pptx_exporter import generate_pptx_report

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = Flask(__name__)

OUTPUT_DIR = os.path.join(os.path.dirname(__file__), "..", "outputs")
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ── Scheduled Jobs ────────────────────────────────────────────────────────────

def scheduled_report():
    logger.info(f"[{datetime.now()}] Running scheduled KPI report generation...")
    summary = get_summary()
    excel_path = os.path.join(OUTPUT_DIR, f"kpi_report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
    pptx_path  = os.path.join(OUTPUT_DIR, f"kpi_report_{datetime.now().strftime('%Y%m%d_%H%M')}.pptx")
    generate_excel_report(summary, excel_path)
    generate_pptx_report(summary, pptx_path)
    logger.info(f"Reports saved: {excel_path}, {pptx_path}")

scheduler = BackgroundScheduler()
scheduler.add_job(scheduled_report, "cron", hour=7, minute=0)   # Daily 07:00
scheduler.start()

# ── Routes ────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    summary = get_summary()
    return render_template("index.html", summary=summary, db_instances=DB_INSTANCES)


@app.route("/db/<db_name>")
def db_detail(db_name):
    if db_name not in DB_INSTANCES:
        return "Database not found", 404
    snapshot = get_db_snapshot(db_name)
    return render_template("db_detail.html", snapshot=snapshot)


# ── API Endpoints (JSON) ──────────────────────────────────────────────────────

@app.route("/api/summary")
def api_summary():
    return jsonify(get_summary())


@app.route("/api/db/<db_name>")
def api_db(db_name):
    if db_name not in DB_INSTANCES:
        return jsonify({"error": "Not found"}), 404
    return jsonify(get_db_snapshot(db_name))


@app.route("/api/db/<db_name>/workload")
def api_workload(db_name):
    snapshot = get_db_snapshot(db_name)
    return jsonify(snapshot["workload"])


# ── Report Download Triggers ──────────────────────────────────────────────────

@app.route("/download/excel")
def download_excel():
    summary = get_summary()
    path = os.path.join(OUTPUT_DIR, "kpi_report_latest.xlsx")
    generate_excel_report(summary, path)
    return send_file(path, as_attachment=True, download_name="Oracle_KPI_Report.xlsx")


@app.route("/download/pptx")
def download_pptx():
    summary = get_summary()
    path = os.path.join(OUTPUT_DIR, "kpi_report_latest.pptx")
    generate_pptx_report(summary, path)
    return send_file(path, as_attachment=True, download_name="Oracle_KPI_Report.pptx")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    debug = os.environ.get("FLASK_DEBUG", "false").lower() == "true"
    app.run(host="0.0.0.0", port=port, debug=debug)
