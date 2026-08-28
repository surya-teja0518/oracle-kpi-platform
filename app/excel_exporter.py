"""
excel_exporter.py
-----------------
Generates a multi-sheet Excel KPI report from DB snapshots.
Sheets: Summary | Tablespace | Long Queries | Failed Jobs | User R/W Stats
"""

import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from datetime import datetime


# ── Colour palette ────────────────────────────────────────────────────────────
CLR = {
    "header_bg":   "1F3864",   # dark navy
    "header_fg":   "FFFFFF",
    "critical_bg": "FF4444",
    "critical_fg": "FFFFFF",
    "warning_bg":  "FFA500",
    "warning_fg":  "FFFFFF",
    "ok_bg":       "00B050",
    "ok_fg":       "FFFFFF",
    "alt_row":     "EBF1DE",
    "title_bg":    "2F5496",
    "title_fg":    "FFFFFF",
}

def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)

def _font(bold=False, color="000000", size=11) -> Font:
    return Font(bold=bold, color=color, size=size, name="Calibri")

def _border() -> Border:
    thin = Side(style="thin", color="CCCCCC")
    return Border(left=thin, right=thin, top=thin, bottom=thin)

def _status_fill(status: str):
    mapping = {"CRITICAL": "critical_bg", "WARNING": "warning_bg", "OK": "ok_bg",
               "FAILED": "critical_bg", "BROKEN": "critical_bg",
               "SUCCESS": "ok_bg", "RUNNING": "warning_bg"}
    key = mapping.get(status, "ok_bg")
    return _fill(CLR[key])

def _status_font(status: str):
    mapping = {"CRITICAL": "critical_fg", "WARNING": "warning_fg", "OK": "ok_fg",
               "FAILED": "critical_fg", "BROKEN": "critical_fg",
               "SUCCESS": "ok_fg", "RUNNING": "warning_fg"}
    key = mapping.get(status, "ok_fg")
    return _font(bold=True, color=CLR[key])

def _write_header(ws, headers: list, row: int = 1):
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col, value=h)
        cell.fill = _fill(CLR["header_bg"])
        cell.font = _font(bold=True, color=CLR["header_fg"])
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _border()

def _auto_width(ws, min_w=10, max_w=40):
    for col in ws.columns:
        length = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = \
            max(min_w, min(length + 2, max_w))

def _title_row(ws, title: str, cols: int):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols)
    c = ws.cell(row=1, column=1, value=title)
    c.fill = _fill(CLR["title_bg"])
    c.font = _font(bold=True, color=CLR["title_fg"], size=13)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28


# ── Sheet builders ────────────────────────────────────────────────────────────

def _sheet_summary(wb, summary: dict):
    ws = wb.active
    ws.title = "Summary"
    _title_row(ws, f"Oracle DB KPI Summary — {summary['generated_at']}", 6)

    headers = ["Database", "Environment", "Overall Status", "Critical TS",
               "Failed Jobs", "Long Queries"]
    _write_header(ws, headers, row=2)

    for r, snap in enumerate(summary["snapshots"], 3):
        ts_crit = sum(1 for t in snap["tablespace"] if t["status"] == "CRITICAL")
        job_fail = sum(1 for j in snap["jobs"] if j["status"] in ("FAILED", "BROKEN"))
        lrq = len([q for q in snap["long_queries"] if q["status"] in ("CRITICAL", "WARNING")])

        row_data = [snap["db_name"], snap["environment"], snap["overall_status"],
                    ts_crit, job_fail, lrq]
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = _border()
            cell.alignment = Alignment(horizontal="center")
            if c == 3:
                cell.fill = _status_fill(snap["overall_status"])
                cell.font = _status_font(snap["overall_status"])
            elif r % 2 == 0:
                cell.fill = _fill(CLR["alt_row"])

    _auto_width(ws)


def _sheet_tablespace(wb, summary: dict):
    ws = wb.create_sheet("Tablespace Usage")
    headers = ["Database", "Tablespace", "Total (MB)", "Used (MB)", "Free (MB)",
               "Used %", "Status"]
    _title_row(ws, "Tablespace Usage — All Databases", len(headers))
    _write_header(ws, headers, row=2)

    r = 3
    for snap in summary["snapshots"]:
        for ts in snap["tablespace"]:
            row_data = [ts["db"], ts["tablespace"], ts["total_mb"],
                        ts["used_mb"], ts["free_mb"], ts["used_pct"], ts["status"]]
            for c, val in enumerate(row_data, 1):
                cell = ws.cell(row=r, column=c, value=val)
                cell.border = _border()
                cell.alignment = Alignment(horizontal="center")
                if c == 7:
                    cell.fill = _status_fill(ts["status"])
                    cell.font = _status_font(ts["status"])
                elif r % 2 == 0:
                    cell.fill = _fill(CLR["alt_row"])
            r += 1

    # Bar chart: used % by tablespace for first DB
    first_snap = summary["snapshots"][0]
    chart_start_row = 3
    chart_end_row   = chart_start_row + len(first_snap["tablespace"]) - 1
    chart = BarChart()
    chart.title = f"Tablespace Used % — {first_snap['db_name']}"
    chart.style = 10
    chart.y_axis.title = "Used %"
    chart.y_axis.scaling.max = 100
    data_ref = Reference(ws, min_col=6, min_row=2, max_row=chart_end_row)
    cats_ref = Reference(ws, min_col=2, min_row=chart_start_row, max_row=chart_end_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.shape = 4
    ws.add_chart(chart, f"I3")

    _auto_width(ws)


def _sheet_long_queries(wb, summary: dict):
    ws = wb.create_sheet("Long Running Queries")
    headers = ["Database", "Session ID", "Username", "Elapsed", "SQL Preview",
               "Machine", "Status"]
    _title_row(ws, "Long Running Queries (>5 min)", len(headers))
    _write_header(ws, headers, row=2)

    r = 3
    for snap in summary["snapshots"]:
        for q in snap["long_queries"]:
            row_data = [q["db"], q["session_id"], q["username"], q["elapsed_hms"],
                        q["sql_text"][:80] + "...", q["machine"], q["status"]]
            for c, val in enumerate(row_data, 1):
                cell = ws.cell(row=r, column=c, value=val)
                cell.border = _border()
                cell.alignment = Alignment(horizontal="left" if c == 5 else "center",
                                           wrap_text=(c == 5))
                if c == 7:
                    cell.fill = _status_fill(q["status"])
                    cell.font = _status_font(q["status"])
                elif r % 2 == 0:
                    cell.fill = _fill(CLR["alt_row"])
            ws.row_dimensions[r].height = 30
            r += 1

    if r == 3:
        ws.cell(row=3, column=1, value="✓ No long-running queries detected across all databases.")

    _auto_width(ws)


def _sheet_failed_jobs(wb, summary: dict):
    ws = wb.create_sheet("Job Status")
    headers = ["Database", "Job Name", "Status", "Last Run", "Duration (sec)", "Error"]
    _title_row(ws, "Scheduled Job Status — All Databases", len(headers))
    _write_header(ws, headers, row=2)

    r = 3
    for snap in summary["snapshots"]:
        for j in snap["jobs"]:
            row_data = [j["db"], j["job_name"], j["status"], j["last_run"],
                        j["duration_sec"] or "—", j["error_msg"] or "—"]
            for c, val in enumerate(row_data, 1):
                cell = ws.cell(row=r, column=c, value=val)
                cell.border = _border()
                cell.alignment = Alignment(horizontal="center")
                if c == 3:
                    cell.fill = _status_fill(j["status"])
                    cell.font = _status_font(j["status"])
                elif r % 2 == 0:
                    cell.fill = _fill(CLR["alt_row"])
            r += 1

    _auto_width(ws)


def _sheet_user_rw(wb, summary: dict):
    ws = wb.create_sheet("User R-W Stats")
    headers = ["Database", "Username", "Logical Reads", "Physical Reads",
               "Writes", "Peak Hour", "Sessions Today", "Top Operation"]
    _title_row(ws, "Top Read / Write Activity per User", len(headers))
    _write_header(ws, headers, row=2)

    r = 3
    for snap in summary["snapshots"]:
        for u in snap["user_rw"]:
            row_data = [u["db"], u["username"], u["logical_reads"], u["physical_reads"],
                        u["writes"], u["peak_hour"], u["sessions_today"], u["top_operation"]]
            for c, val in enumerate(row_data, 1):
                cell = ws.cell(row=r, column=c, value=val)
                cell.border = _border()
                cell.alignment = Alignment(horizontal="center")
                if isinstance(val, int) and val > 100000:
                    cell.font = _font(bold=True)
                elif r % 2 == 0:
                    cell.fill = _fill(CLR["alt_row"])
            r += 1

    _auto_width(ws)


# ── Public entry point ────────────────────────────────────────────────────────

def generate_excel_report(summary: dict, output_path: str) -> str:
    wb = openpyxl.Workbook()
    _sheet_summary(wb, summary)
    _sheet_tablespace(wb, summary)
    _sheet_long_queries(wb, summary)
    _sheet_failed_jobs(wb, summary)
    _sheet_user_rw(wb, summary)
    wb.save(output_path)
    return output_path
