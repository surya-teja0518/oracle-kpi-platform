"""
pptx_exporter.py
----------------
Generates a PowerPoint KPI report from DB snapshots.
Slides: Title | Executive Summary | Tablespace | Long Queries | Job Status | User R/W
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from datetime import datetime


# ── Colour helpers ────────────────────────────────────────────────────────────
NAVY   = RGBColor(0x1F, 0x38, 0x64)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
RED    = RGBColor(0xFF, 0x44, 0x44)
ORANGE = RGBColor(0xFF, 0xA5, 0x00)
GREEN  = RGBColor(0x00, 0xB0, 0x50)
LGREY  = RGBColor(0xF2, 0xF2, 0xF2)
DKGREY = RGBColor(0x40, 0x40, 0x40)

STATUS_COLOR = {"CRITICAL": RED, "WARNING": ORANGE, "OK": GREEN,
                "FAILED": RED, "BROKEN": RED, "SUCCESS": GREEN, "RUNNING": ORANGE}

def _rgb(status): return STATUS_COLOR.get(status, GREEN)


def _add_textbox(slide, text, left, top, width, height,
                 font_size=12, bold=False, color=None, bg=None,
                 align=PP_ALIGN.LEFT, wrap=True):
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = color
    if bg:
        txBox.fill.solid()
        txBox.fill.fore_color.rgb = bg
    return txBox


def _slide_title(prs, title_text: str, subtitle_text: str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])   # blank
    # Background
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = NAVY

    _add_textbox(slide, "ORACLE DB KPI PLATFORM",
                 0.3, 0.3, 9, 0.5, font_size=11, color=RGBColor(0xAA, 0xC4, 0xFF))
    _add_textbox(slide, title_text,
                 0.3, 1.0, 9, 1.4, font_size=36, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    _add_textbox(slide, subtitle_text,
                 0.3, 2.5, 9, 0.5, font_size=14, color=RGBColor(0xCC, 0xCC, 0xCC))
    _add_textbox(slide, f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}",
                 0.3, 6.8, 9, 0.4, font_size=9, color=RGBColor(0x99, 0x99, 0x99))


def _slide_executive_summary(prs, summary: dict):
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    _add_textbox(slide, "Executive Summary", 0.3, 0.2, 9, 0.5,
                 font_size=22, bold=True, color=NAVY)
    _add_textbox(slide, f"As of {summary['generated_at']} — monitoring {summary['total_dbs']} databases",
                 0.3, 0.75, 9, 0.3, font_size=10, color=DKGREY)

    # KPI cards
    cards = [
        (str(summary["total_dbs"]), "Databases Monitored", NAVY,   0.3),
        (str(summary["critical"]),  "Critical",            RED,    2.7),
        (str(summary["warning"]),   "Warning",             ORANGE, 5.1),
        (str(summary["healthy"]),   "Healthy",             GREEN,  7.5),
    ]
    for val, label, color, left in cards:
        _add_textbox(slide, val,   left, 1.3, 2.0, 1.0, font_size=48, bold=True, color=color, align=PP_ALIGN.CENTER)
        _add_textbox(slide, label, left, 2.3, 2.0, 0.4, font_size=11, color=DKGREY, align=PP_ALIGN.CENTER)

    # Per-DB status table
    _add_textbox(slide, "Database Health at a Glance", 0.3, 3.0, 9, 0.35,
                 font_size=13, bold=True, color=NAVY)

    col_headers = ["Database", "Environment", "Status", "TS Critical", "Failed Jobs"]
    col_widths  = [1.8, 1.8, 1.4, 1.4, 1.4]
    col_starts  = [0.3, 2.1, 3.9, 5.3, 6.7]

    for i, (h, w, l) in enumerate(zip(col_headers, col_widths, col_starts)):
        _add_textbox(slide, h, l, 3.4, w, 0.3, font_size=9, bold=True,
                     color=WHITE, bg=NAVY, align=PP_ALIGN.CENTER)

    for row_idx, snap in enumerate(summary["snapshots"]):
        top = 3.75 + row_idx * 0.33
        ts_crit  = sum(1 for t in snap["tablespace"] if t["status"] == "CRITICAL")
        job_fail = sum(1 for j in snap["jobs"] if j["status"] in ("FAILED", "BROKEN"))
        row_vals = [snap["db_name"], snap["environment"], snap["overall_status"],
                    str(ts_crit), str(job_fail)]
        bg_row = LGREY if row_idx % 2 == 0 else WHITE
        for i, (val, w, l) in enumerate(zip(row_vals, col_widths, col_starts)):
            bg = _rgb(snap["overall_status"]) if i == 2 else bg_row
            fg = WHITE if i == 2 else DKGREY
            _add_textbox(slide, val, l, top, w, 0.3, font_size=9,
                         color=fg, bg=bg, align=PP_ALIGN.CENTER)


def _slide_tablespace(prs, summary: dict):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_textbox(slide, "Tablespace Usage — Critical & Warning", 0.3, 0.2, 9, 0.5,
                 font_size=22, bold=True, color=NAVY)

    headers = ["DB", "Tablespace", "Total MB", "Used MB", "Used %", "Status"]
    widths  = [1.4, 1.6, 1.2, 1.2, 1.0, 1.2]
    starts  = [0.2, 1.6, 3.2, 4.4, 5.6, 6.6]

    for h, w, l in zip(headers, widths, starts):
        _add_textbox(slide, h, l, 0.8, w, 0.28, font_size=9, bold=True,
                     color=WHITE, bg=NAVY, align=PP_ALIGN.CENTER)

    alerts = [t for snap in summary["snapshots"]
              for t in snap["tablespace"] if t["status"] in ("CRITICAL", "WARNING")]
    alerts.sort(key=lambda x: x["used_pct"], reverse=True)

    for i, ts in enumerate(alerts[:18]):
        top = 1.15 + i * 0.29
        row_vals = [ts["db"], ts["tablespace"], str(ts["total_mb"]),
                    str(ts["used_mb"]), f"{ts['used_pct']}%", ts["status"]]
        bg_row = LGREY if i % 2 == 0 else WHITE
        for j, (val, w, l) in enumerate(zip(row_vals, widths, starts)):
            bg = _rgb(ts["status"]) if j == 5 else bg_row
            fg = WHITE if j == 5 else DKGREY
            _add_textbox(slide, val, l, top, w, 0.27, font_size=8.5,
                         color=fg, bg=bg, align=PP_ALIGN.CENTER)

    if not alerts:
        _add_textbox(slide, "✓ All tablespaces are within healthy thresholds.",
                     0.3, 2.0, 9, 0.5, font_size=14, color=GREEN)


def _slide_jobs(prs, summary: dict):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_textbox(slide, "Scheduled Job Failures & Alerts", 0.3, 0.2, 9, 0.5,
                 font_size=22, bold=True, color=NAVY)

    headers = ["DB", "Job Name", "Status", "Last Run", "Error"]
    widths  = [1.4, 2.0, 1.2, 1.6, 3.4]
    starts  = [0.2, 1.6, 3.6, 4.8, 6.4]

    for h, w, l in zip(headers, widths, starts):
        _add_textbox(slide, h, l, 0.8, w, 0.28, font_size=9, bold=True,
                     color=WHITE, bg=NAVY, align=PP_ALIGN.CENTER)

    problems = [j for snap in summary["snapshots"]
                for j in snap["jobs"] if j["status"] in ("FAILED", "BROKEN")]

    for i, j in enumerate(problems[:18]):
        top = 1.15 + i * 0.29
        row_vals = [j["db"], j["job_name"], j["status"],
                    j["last_run"], j["error_msg"] or "—"]
        bg_row = LGREY if i % 2 == 0 else WHITE
        for k, (val, w, l) in enumerate(zip(row_vals, widths, starts)):
            bg = _rgb(j["status"]) if k == 2 else bg_row
            fg = WHITE if k == 2 else DKGREY
            _add_textbox(slide, str(val)[:60], l, top, w, 0.27, font_size=8,
                         color=fg, bg=bg, align=PP_ALIGN.CENTER)

    if not problems:
        _add_textbox(slide, "✓ All scheduled jobs completed successfully.",
                     0.3, 2.0, 9, 0.5, font_size=14, color=GREEN)


def _slide_user_rw(prs, summary: dict):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_textbox(slide, "Top Read / Write Hours per User", 0.3, 0.2, 9, 0.5,
                 font_size=22, bold=True, color=NAVY)

    headers = ["DB", "Username", "Logical Reads", "Writes", "Peak Hour", "Top Op"]
    widths  = [1.4, 1.6, 1.8, 1.4, 1.2, 1.2]
    starts  = [0.2, 1.6, 3.2, 5.0, 6.4, 7.6]

    for h, w, l in zip(headers, widths, starts):
        _add_textbox(slide, h, l, 0.8, w, 0.28, font_size=9, bold=True,
                     color=WHITE, bg=NAVY, align=PP_ALIGN.CENTER)

    all_users = sorted(
        [u for snap in summary["snapshots"] for u in snap["user_rw"]],
        key=lambda x: x["logical_reads"], reverse=True
    )

    for i, u in enumerate(all_users[:18]):
        top = 1.15 + i * 0.29
        row_vals = [u["db"], u["username"], f"{u['logical_reads']:,}",
                    f"{u['writes']:,}", u["peak_hour"], u["top_operation"]]
        bg_row = LGREY if i % 2 == 0 else WHITE
        for j, (val, w, l) in enumerate(zip(row_vals, widths, starts)):
            _add_textbox(slide, str(val), l, top, w, 0.27, font_size=8.5,
                         color=DKGREY, bg=bg_row, align=PP_ALIGN.CENTER)


# ── Public entry point ────────────────────────────────────────────────────────

def generate_pptx_report(summary: dict, output_path: str) -> str:
    prs = Presentation()
    prs.slide_width  = Inches(10)
    prs.slide_height = Inches(7.5)

    _slide_title(prs,
                 "Oracle DB KPI Automation Report",
                 f"Daily Health Summary — {datetime.now().strftime('%d %B %Y')}")
    _slide_executive_summary(prs, summary)
    _slide_tablespace(prs, summary)
    _slide_jobs(prs, summary)
    _slide_user_rw(prs, summary)

    prs.save(output_path)
    return output_path
