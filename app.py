# -*- coding: utf-8 -*-
import calendar
import datetime
import functools
import csv
import io
import json
import math
import os
import re
import secrets
import shutil
import sqlite3
import uuid
import zipfile

import openpyxl

import employment_letter
import letter_render
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.page import PageMargins
from xml.sax.saxutils import escape as xml_escape

from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen import canvas as pdfcanvas
from reportlab.platypus import Image as RLImage, KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from PIL import Image as PILImage

# Built-in CJK CID font (no font file to bundle/deploy) - needed so a
# candidate's Chinese name/text renders correctly in the generated PDF
# instead of as missing-glyph boxes, which the base Helvetica font can't
# show at all. Registered once at import time, aliased to itself for
# bold/italic since no separate CJK bold face is available here - a <b>
# tag just renders as regular weight rather than erroring.
pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
pdfmetrics.registerFontFamily(
    "STSong-Light", normal="STSong-Light", bold="STSong-Light", italic="STSong-Light", boldItalic="STSong-Light",
)


def _set_a4_one_page(ws):
    """Configures a worksheet's print setup so it fits on one A4 page:
    landscape, shrunk to 1 page wide x 1 page tall, narrow margins."""
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.4, bottom=0.4, header=0.2, footer=0.2)
    ws.print_options.horizontalCentered = True


def _hrd_levy_payable(db, rows):
    """What HRD Corp's e-Slip asks you to pay: the levy rate on the TOTAL wages,
    rounded once. (Adding up each person's rounded levy can differ by a sen.)"""
    rate = db.execute("SELECT value FROM payroll_settings WHERE key='hrd_levy_rate'").fetchone()
    rate = float(rate["value"]) if rate and rate["value"] not in (None, "") else 0.01
    return round(sum((r["gross_pay"] or 0) for r in rows if (r["hrd_levy_employer"] or 0) > 0) * rate + 1e-9, 2)


def statutory_due_hint(year, month):
    """Plain-English due date for a payroll month's statutory payments: the 15th
    of the following month, moved back to the Friday before when it falls on a
    weekend (e.g. "Due by Tue 15 Dec 2026")."""
    y, m = (year + 1, 1) if month == 12 else (year, month + 1)
    due = datetime.date(y, m, 15)
    if due.weekday() >= 5:
        fri = due - datetime.timedelta(days=due.weekday() - 4)
        return (f"Due by the 15th of the following month: {due.strftime('%d %b %Y')} falls on a "
                f"{due.strftime('%A')}, so use Fri {fri.strftime('%d %b %Y')} or earlier.")
    return f"Due by the 15th of the following month: {due.strftime('%a %d %b %Y')}."


def _hrd_rounding_note(rows, payable):
    """One-line explanation when the per-person HRD levies (each rounded) add up
    to a few sen more/less than what HRD Corp's e-Slip charges (1% of the total
    wages, rounded once). Returns None when they agree."""
    per_person = round(sum((r["hrd_levy_employer"] or 0) for r in rows), 2)
    if abs(per_person - payable) < 0.005:
        return None
    return (f"Total levy = HRD rate x total wages, rounded once (same as the HRD Corp e-Slip): RM{payable:,.2f}. "
            f"The individual levies above, each rounded, add up to RM{per_person:,.2f} - a rounding difference of "
            f"RM{abs(per_person - payable):,.2f}.")


def _add_headcount_block(ws, start_row, totals, employee_count, paid_count=None):
    """Head count + statutory contribution (Employee/Employer/Total) summary
    box, written starting at start_row in columns A-E. Shared by both
    payroll export routes so the block stays identical in each.
    SOCSO/SKBBK/EIS are grouped with a brace and combined total (all three
    go to PERKESO in one combined submission - see the SOCSO+EIS text
    file); EPF/PCB/HRDCORP each go to a different body, so they're listed
    separately with no combined figure."""
    hc_row = start_row
    ws.cell(row=hc_row, column=1, value="Head count").font = Font(bold=True)
    headcount_text = f"{employee_count} employees"
    if paid_count is not None and paid_count != employee_count:
        headcount_text += f" ({paid_count} with payment, {employee_count - paid_count} net pay zero)"
    ws.cell(row=hc_row, column=2, value=headcount_text)

    header_row = hc_row + 2
    for col_idx, label in [(3, "E'yee"), (4, "E'yer"), (5, "Total")]:
        ws.cell(row=header_row, column=col_idx, value=label).font = Font(bold=True)

    perkeso_rows = [
        ("SOCSO", totals["socso_employee"], totals["socso_employer"]),
        ("SKBBK", totals["skbbk_employee"], None),
        ("EIS", totals["eis_employee"], totals["eis_employer"]),
    ]
    other_rows = [
        ("EPF", totals["epf_employee"], totals["epf_employer"]),
        ("PCB", totals["pcb"], None),
        ("HRDCORP", None, totals.get("hrd_levy_payable", totals["hrd_levy_employer"])),
    ]

    def _write_row(r_idx, label, eyee, eyer):
        ws.cell(row=r_idx, column=1, value=label).font = Font(color="1D4ED8")
        eyee_val = eyee if eyee is not None else 0
        eyer_val = eyer if eyer is not None else 0
        for col_idx, val in [(3, eyee_val), (4, eyer_val), (5, round(eyee_val + eyer_val, 2))]:
            cell = ws.cell(row=r_idx, column=col_idx, value=val)
            cell.number_format = "#,##0.00"
        return round(eyee_val + eyer_val, 2)

    r_idx = header_row + 1
    # Net pay to staff (after all deductions incl. salary advances) - the bank payment total.
    ws.cell(row=r_idx, column=1, value="NET PAY").font = Font(bold=True)
    net_cell = ws.cell(row=r_idx, column=5, value=round(totals.get("net_pay") or 0, 2))
    net_cell.number_format = "#,##0.00"
    net_cell.font = Font(bold=True)
    r_idx += 2
    perkeso_first_row = r_idx
    perkeso_total = 0
    for label, eyee, eyer in perkeso_rows:
        perkeso_total += _write_row(r_idx, label, eyee, eyer)
        r_idx += 1
    perkeso_last_row = r_idx - 1

    # SOCSO + SKBBK: a small brace (column F) over those two rows, pointing to
    # their subtotal (column G) - the combined contribution PERKESO collects
    # as one amount. Then a second brace (column H) over SOCSO/SKBBK/EIS
    # pointing to the grand PERKESO total (column I); EIS is added there.
    socso_row, skbbk_row = perkeso_first_row, perkeso_first_row + 1

    def _brace(col, first_row, last_row, size):
        cell = ws.cell(row=first_row, column=col, value="}")
        cell.font = Font(size=size)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=first_row, start_column=col, end_row=last_row, end_column=col)

    def _total(col, first_row, last_row, value):
        cell = ws.cell(row=first_row, column=col, value=value)
        cell.font = Font(bold=True)
        cell.number_format = "#,##0.00"
        cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.merge_cells(start_row=first_row, start_column=col, end_row=last_row, end_column=col)

    _brace(6, socso_row, skbbk_row, 20)
    _total(7, socso_row, skbbk_row, f"=E{socso_row}+E{skbbk_row}")
    _brace(8, perkeso_first_row, perkeso_last_row, 28)
    _total(9, perkeso_first_row, perkeso_last_row, round(perkeso_total, 2))

    r_idx += 1  # blank row between groups
    other_total = 0
    for label, eyee, eyer in other_rows:
        other_total += _write_row(r_idx, label, eyee, eyer)
        r_idx += 1

    # TOTAL of the Total column: net pay + every statutory payment = all money paid out for the month.
    grand = round((totals.get("net_pay") or 0) + perkeso_total + other_total, 2)
    ws.cell(row=r_idx, column=1, value="TOTAL").font = Font(bold=True)
    gcell = ws.cell(row=r_idx, column=5, value=grand)
    gcell.number_format = "#,##0.00"
    gcell.font = Font(bold=True)
    r_idx += 1

    box_last_row = r_idx - 1
    box_last_col = 5
    thin = Side(style="thin", color="1F7A3D")
    for row in ws.iter_rows(min_row=hc_row, max_row=box_last_row, min_col=1, max_col=box_last_col):
        for cell in row:
            top = thin if cell.row == hc_row else None
            bottom = thin if cell.row == box_last_row else None
            left = thin if cell.column == 1 else None
            right = thin if cell.column == box_last_col else None
            cell.border = Border(top=top, bottom=bottom, left=left, right=right)
    ws.cell(row=box_last_row, column=5).border = Border(top=Side(style="thin"), bottom=Side(style="double"), right=thin)

    return box_last_row


# Which pay components go into each statutory contribution's wage base -
# matches calculate_payroll() in payroll_calc.py exactly: EPF's wage base is
# gross_pay minus OT and Transport (epf_wage_base = gross_pay - ot_pay -
# transport_allowance); SOCSO, SKBBK, EIS, and PCB all use gross_pay as-is
# (every component included). Kept here as a single source of truth for the
# export's reference table below - if the wage-base formula in
# calculate_payroll() ever changes, update this to match.
WAGE_BASE_COMPONENTS = ["Basic", "Fixed Allow.", "Var. Allow.", "OT", "Transport", "Meal", "CEWI"]
WAGE_BASE_INCLUSION = {
    "EPF": {"Basic", "Fixed Allow.", "Var. Allow.", "Meal", "CEWI"},
    "SOCSO": set(WAGE_BASE_COMPONENTS),
    "SKBBK": set(WAGE_BASE_COMPONENTS),
    "EIS": set(WAGE_BASE_COMPONENTS),
    "PCB": set(WAGE_BASE_COMPONENTS),
    "HRD": set(WAGE_BASE_COMPONENTS),   # 1% HRD levy is charged on the full gross pay
}


def _add_wage_base_composition_block(ws, start_row, results):
    """Reference table: which pay components (Basic/Fixed Allow./Var.
    Allow./OT/Transport/Meal/CEWI) count toward each statutory
    contribution's wage base - a fixed policy fact, not employee data,
    so the Y/- part is the same every month. The Amount (RM) column is
    this month's actual company-wide total of that wage base, computed
    from gross_pay/ot_pay/transport_allowance (the only wage-base
    inputs guaranteed present whether `results` came from a live
    calculation or a Finalized month's frozen payroll_runs snapshot,
    which doesn't store epf_wage_base or the SOCSO/SKBBK/EIS gate-reason
    fields) - so it doesn't separately exclude the rare employee exempt
    from one particular scheme (e.g. SKBBK-exempt, EIS age out of
    range); their RM0 contribution just means that scheme's total above
    already reflects the exemption even though this wage-base total
    doesn't subtract their pay out of it. EPF excludes OT and Transport;
    SOCSO/SKBBK/EIS/PCB all use the full gross. gross_pay already
    excludes unpaid leave (it's the actual reduced wage, not the
    pre-deduction reference figure shown in the Gross column), so it's
    only Other Ded. that needs subtracting separately here. Returns the
    last row written."""
    epf_wage_base_total = round(
        sum((r.get("gross_pay") or 0) - (r.get("ot_pay") or 0) - (r.get("transport_allowance") or 0)
            - (r.get("other_deduction") or 0)
            for r in results), 2
    )
    gross_pay_total = round(
        sum((r.get("gross_pay") or 0) - (r.get("other_deduction") or 0) for r in results), 2
    )
    hrd_base_total = round(sum((r.get("gross_pay") or 0) for r in results), 2)
    amounts = {"EPF": epf_wage_base_total, "SOCSO": gross_pay_total, "SKBBK": gross_pay_total,
               "EIS": gross_pay_total, "PCB": gross_pay_total, "HRD": hrd_base_total}

    title_row = start_row
    ws.cell(row=title_row, column=1, value="Wage Base for Statutory Calculations").font = Font(bold=True)

    header_row = title_row + 2
    ws.cell(row=header_row, column=1, value="Included in wage base?").font = Font(bold=True)
    for col_idx, comp in enumerate(WAGE_BASE_COMPONENTS, start=2):
        cell = ws.cell(row=header_row, column=col_idx, value=comp)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
    amount_col = 2 + len(WAGE_BASE_COMPONENTS)
    ws.cell(row=header_row, column=amount_col, value="Amount (RM)").font = Font(bold=True)

    r_idx = header_row + 1
    for label in ("EPF", "SOCSO", "SKBBK", "EIS", "PCB", "HRD"):
        ws.cell(row=r_idx, column=1, value=label).font = Font(color="1D4ED8")
        included = WAGE_BASE_INCLUSION[label]
        for col_idx, comp in enumerate(WAGE_BASE_COMPONENTS, start=2):
            cell = ws.cell(row=r_idx, column=col_idx, value="Y" if comp in included else "-")
            cell.alignment = Alignment(horizontal="center")
        amount_cell = ws.cell(row=r_idx, column=amount_col, value=amounts[label])
        amount_cell.number_format = "#,##0.00"
        amount_cell.font = Font(bold=True)
        r_idx += 1

    box_last_row = r_idx - 1
    box_last_col = amount_col
    thin = Side(style="thin", color="1D4ED8")
    for row in ws.iter_rows(min_row=title_row, max_row=box_last_row, min_col=1, max_col=box_last_col):
        for cell in row:
            top = thin if cell.row == title_row else None
            bottom = thin if cell.row == box_last_row else None
            left = thin if cell.column == 1 else None
            right = thin if cell.column == box_last_col else None
            cell.border = Border(top=top, bottom=bottom, left=left, right=right)

    ws.cell(row=box_last_row + 1, column=1).value = (
        "EPF wage base excludes OT and Transport Allowance; SOCSO/SKBBK/EIS/PCB/HRD use the full gross pay."
    )
    ws.cell(row=box_last_row + 1, column=1).font = Font(italic=True, size=9, color="6B7280")

    return box_last_row + 1


def _add_cewi_remark(ws, start_row, db):
    """Remarks block explaining the CEWI column (name, daily rate, how it is
    counted), so anyone reading the exported sheet knows what it is. The rate
    shown is whatever is set on the employees who have CEWI switched on."""
    rates = sorted({round(r["cewi_rate"] or 0, 2) for r in db.execute(
        "SELECT cewi_rate FROM employees WHERE cewi_flag='Y' AND (status IS NULL OR status != 'Inactive')"
    ).fetchall() if (r["cewi_rate"] or 0) > 0})
    rate_text = " / ".join(f"RM{x:g}" for x in rates) if rates else "the rate set per employee"
    ws.cell(row=start_row, column=1, value="Remarks:").font = Font(bold=True)
    ws.cell(row=start_row + 1, column=1, value=(
        f"CEWI = Challenging Environment Workplace Incentive: {rate_text} per eligible day. "
        "Paid for full working days only, not for a half day (0.5 day)."
    )).font = Font(italic=True, color="595959")
    return start_row + 1


def _add_zero_pay_notes(ws, start_row, notes):
    """Writes each zero-pay explanation on its own row starting at
    start_row, in a highlighted amber font. Returns the last row used (or
    start_row - 1 if there were no notes)."""
    if not notes:
        return start_row - 1
    ws.cell(row=start_row, column=1, value="Note:").font = Font(bold=True, color="92400E")
    row = start_row
    for note in notes:
        ws.cell(row=row, column=1, value=f"- {note}").font = Font(color="92400E")
        row += 1
    return row - 1


from flask import Flask, Response, abort, g, jsonify, redirect, render_template, request, send_file, send_from_directory, session, url_for
from werkzeug.datastructures import MultiDict
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename

import payroll_calc

# DATA_DIR points at wherever the real data should live. Locally this is
# just the app folder (unchanged behavior); in production (Render) it's set
# via the DATA_DIR env var to the mounted Persistent Disk, so the database,
# uploads, and secret key all survive restarts/redeploys instead of living
# on the container's throwaway filesystem.
DATA_DIR = os.environ.get("DATA_DIR", os.path.dirname(__file__))
DB_PATH = os.path.join(DATA_DIR, "payroll.db")
UPLOAD_DIR = os.path.join(DATA_DIR, "uploads")

if not os.path.exists(DB_PATH):
    # First run on a fresh environment (e.g. a brand new Render deploy) -
    # build an empty database from schema.sql + seed_reference_data.sql
    # (statutory rate tables only, no employee/payroll data) so the app has
    # something to connect to instead of crashing.
    os.makedirs(DATA_DIR, exist_ok=True)
    _bootstrap_conn = sqlite3.connect(DB_PATH)
    _here = os.path.dirname(__file__)
    with open(os.path.join(_here, "schema.sql"), "r", encoding="utf-8") as _f:
        _bootstrap_conn.executescript(_f.read())
    _seed_path = os.path.join(_here, "seed_reference_data.sql")
    if os.path.exists(_seed_path):
        with open(_seed_path, "r", encoding="utf-8") as _f:
            _bootstrap_conn.executescript(_f.read())
    _bootstrap_conn.commit()
    _bootstrap_conn.close()

# Half-day leave columns, added automatically at startup (idempotent) so this
# feature doesn't depend on someone calling /hr/migrate-schema after deploy.
try:
    _ensure_conn = sqlite3.connect(DB_PATH)
    for _tbl, _col in (("leave_requests", "half_day"), ("attendance_daily", "half_leave_type"),
                       ("attendance_daily", "half_leave_session"),
                       ("tax_profile", "children_study_full"), ("tax_profile", "children_study_half"),
                       ("attendance_daily", "meal_override"), ("attendance_daily", "cewi_override"), ("job_applications", "interview_date"),
                       ("job_applications", "interview_time"), ("job_applications", "interview_notes"),
                       ("job_applications", "interview_interviewer"),
                       ("job_applications", "assess_c1_name"), ("job_applications", "assess_c1_text"), ("job_applications", "assess_c2_name"), ("job_applications", "assess_c2_text"), ("job_applications", "assess_c3_name"), ("job_applications", "assess_c3_text"),
                       ("job_applications", "assess_expected_salary"), ("job_applications", "assess_current_salary"), ("job_applications", "assess_notice_period"), ("job_applications", "assess_available_from"), ("job_applications", "assess_rating_technical"), ("job_applications", "assess_rating_experience"), ("job_applications", "assess_rating_communication"), ("job_applications", "assess_rating_attitude"), ("job_applications", "assess_rating_teamwork"), ("job_applications", "assess_strengths"), ("job_applications", "assess_concerns"), ("job_applications", "assess_recommendation"), ("job_applications", "assess_notes"), ("job_applications", "assess_by"), ("job_applications", "assess_at")):
        _existing = [_r[1] for _r in _ensure_conn.execute(f"PRAGMA table_info({_tbl})").fetchall()]
        if _existing and _col not in _existing:
            _ensure_conn.execute(f"ALTER TABLE {_tbl} ADD COLUMN {_col} " + ("INTEGER DEFAULT 0" if _tbl == "tax_profile" else "TEXT"))
    _ensure_conn.execute("""CREATE TABLE IF NOT EXISTS job_application_assessments (
        id INTEGER PRIMARY KEY AUTOINCREMENT, application_id INTEGER NOT NULL, slot INTEGER NOT NULL,
        interviewer TEXT, expected_salary TEXT, current_salary TEXT, notice_period TEXT, available_from TEXT,
        r_technical TEXT, r_experience TEXT, r_communication TEXT, r_attitude TEXT, r_teamwork TEXT,
        strengths TEXT, concerns TEXT, recommendation TEXT, notes TEXT, saved_by TEXT, saved_at TEXT,
        UNIQUE(application_id, slot))""")
    # Employment Letter details HR enters on a hired candidate's page (one row per candidate),
    # kept so the letter can be edited and downloaded again later.
    _ensure_conn.execute("""CREATE TABLE IF NOT EXISTS job_application_offers (
        application_id INTEGER PRIMARY KEY, position TEXT, join_date TEXT, salary REAL,
        schedule TEXT, include_overseas TEXT, letter_date TEXT, salutation_line TEXT,
        saved_by TEXT, saved_at TEXT)""")
    # Letter of Employment reference numbers: TMB/HR/LOE/<year>-<seq>, running from 01 each year in the
    # order letters are first issued (see _loe_ref).
    _ensure_conn.execute("""CREATE TABLE IF NOT EXISTS loe_refs (
        application_id INTEGER PRIMARY KEY, year INTEGER, seq INTEGER, ref_no TEXT)""")
    for _col, _decl in (("oversea_override", "REAL"), ("oversea_override_reason", "TEXT")):
        _pr_cols = [_r[1] for _r in _ensure_conn.execute("PRAGMA table_info(payroll_runs)").fetchall()]
        if _pr_cols and _col not in _pr_cols:
            _ensure_conn.execute(f"ALTER TABLE payroll_runs ADD COLUMN {_col} {_decl}")
    # Salary advances: paid to the employee ahead of payroll, recovered in full from one month's net pay.
    _ensure_conn.execute("""CREATE TABLE IF NOT EXISTS salary_advances (
        id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL, amount REAL NOT NULL,
        paid_date TEXT, deduct_year INTEGER NOT NULL, deduct_month INTEGER NOT NULL, note TEXT,
        recorded_by TEXT, recorded_at TEXT)""")
    _pr_cols = [_r[1] for _r in _ensure_conn.execute("PRAGMA table_info(payroll_runs)").fetchall()]
    if _pr_cols and "advance_deduction" not in _pr_cols:
        _ensure_conn.execute("ALTER TABLE payroll_runs ADD COLUMN advance_deduction REAL DEFAULT 0")
    _ensure_conn.execute("""CREATE TABLE IF NOT EXISTS payroll_reopen (
        year INTEGER NOT NULL, month INTEGER NOT NULL, reopened_by TEXT, reopened_at TEXT,
        PRIMARY KEY (year, month))""")
    # One-time: October 2026 was finalized early (15 Oct) before the month was complete and is about to be
    # run for real, so leave it open when the lock is introduced; it locks again once it is finalized.
    _ensure_conn.execute("CREATE TABLE IF NOT EXISTS app_flags (name TEXT PRIMARY KEY, set_at TEXT)")
    if _ensure_conn.execute("SELECT 1 FROM app_flags WHERE name='reopen_2026_10_for_run'").fetchone() is None:
        _ensure_conn.execute(
            "INSERT OR IGNORE INTO payroll_reopen (year, month, reopened_by, reopened_at) VALUES (2026, 10, 'system (October run in progress)', datetime('now'))")
        _ensure_conn.execute("INSERT INTO app_flags (name, set_at) VALUES ('reopen_2026_10_for_run', datetime('now'))")
    _ensure_conn.execute("""CREATE TABLE IF NOT EXISTS allowance_history (
        id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL, allowance TEXT NOT NULL,
        amount REAL NOT NULL, valid_from TEXT, valid_to TEXT, recorded_by TEXT, recorded_at TEXT)""")
    _ah_cols = [_r[1] for _r in _ensure_conn.execute("PRAGMA table_info(allowance_history)").fetchall()]
    if "flag" not in _ah_cols:
        _ensure_conn.execute("ALTER TABLE allowance_history ADD COLUMN flag TEXT DEFAULT 'Y'")
    # One-time: give every employee's current allowances a starting row (valid from the allowance's effective
    # date, else the date joined), so the history shows what each person has been getting.
    if _ensure_conn.execute("SELECT 1 FROM app_flags WHERE name='allowance_history_seeded'").fetchone() is None:
        _seed_cols = (("transport_allowance", "transport_allowance_flag", "transport_allowance_effective_date"),
                      ("meal_allowance_rate", "meal_allowance_flag", "meal_allowance_effective_date"),
                      ("position_allowance", "position_allowance_flag", "position_allowance_effective_date"),
                      ("cewi_rate", "cewi_flag", "cewi_effective_date"),
                      ("training_incentive", "training_incentive_flag", "training_incentive_effective_date"),
                      ("oversea_incentive", "oversea_incentive_flag", "oversea_incentive_effective_date"))
        _seed_cur = _ensure_conn.execute("SELECT * FROM employees")
        _seed_names = [d[0] for d in _seed_cur.description]
        for _row in _seed_cur.fetchall():
            _e = dict(zip(_seed_names, _row))
            for _amt, _flag, _date in _seed_cols:
                if _e.get(_flag) == "Y" and (_e.get(_amt) or 0) > 0:
                    _ensure_conn.execute(
                        """INSERT INTO allowance_history (emp_id, allowance, amount, valid_from, valid_to, recorded_by, recorded_at)
                           VALUES (?,?,?,?,?,?,datetime('now'))""",
                        (_e["emp_id"], _amt, _e[_amt], _e.get(_date) or _e.get("date_joined"),
                         _e.get("last_working_day") or None, "system (starting record)"))
        _ensure_conn.execute("INSERT INTO app_flags (name, set_at) VALUES ('allowance_history_seeded', datetime('now'))")
    _ensure_conn.execute("""CREATE TABLE IF NOT EXISTS al_adjustment_documents (
        id INTEGER PRIMARY KEY AUTOINCREMENT, adjustment_id INTEGER NOT NULL,
        original_name TEXT NOT NULL, stored_name TEXT NOT NULL, uploaded_at TEXT NOT NULL)""")
    _ensure_conn.commit()
    _ensure_conn.close()
except sqlite3.Error:
    pass  # /hr/migrate-schema applies the same columns if this ever fails
# The first version of the interview assessment stored one assessment on job_applications itself;
# move any of those into the new per-interviewer table as Interviewer 1 (idempotent).
try:
    _mig_conn = sqlite3.connect(DB_PATH)
    _mig_conn.execute(
        """INSERT INTO job_application_assessments (application_id, slot, interviewer, expected_salary, current_salary,
               notice_period, available_from, r_technical, r_experience, r_communication, r_attitude, r_teamwork,
               strengths, concerns, recommendation, notes, saved_by, saved_at)
           SELECT ja.id, 1, COALESCE(ja.assess_c1_name, ja.interview_interviewer), ja.assess_expected_salary,
               ja.assess_current_salary, ja.assess_notice_period, ja.assess_available_from, ja.assess_rating_technical,
               ja.assess_rating_experience, ja.assess_rating_communication, ja.assess_rating_attitude,
               ja.assess_rating_teamwork, ja.assess_strengths, ja.assess_concerns, ja.assess_recommendation,
               ja.assess_notes, ja.assess_by, ja.assess_at
           FROM job_applications ja
           WHERE ja.assess_by IS NOT NULL
             AND NOT EXISTS (SELECT 1 FROM job_application_assessments x WHERE x.application_id = ja.id AND x.slot = 1)"""
    )
    _mig_conn.commit()
    _mig_conn.close()
except sqlite3.Error:
    pass
DOCUMENT_TYPES =["Job Application Form", "IC / Passport Copy", "Letter of Employment", "Confirmation Letter",
                   "Warning Letter", "Show Cause Letter", "Resignation Letter", "CP22A", "e-Stamping Certificate",
                   "TP3 (Prior Employer Income)", "Transport Allw", "Visa", "Other"]
BUSINESS_TRIP_TYPES = ["Business Trip", "Out-Duty", "Training", "Unrecorded Leave", "Home Leave (Malaysia)"]
# Home Leave (Malaysia) is no longer offered for new notices (existing ones, reports and totals still work).
SELECTABLE_TRIP_TYPES = [t for t in BUSINESS_TRIP_TYPES if t != "Home Leave (Malaysia)"]
# Approving either of these pays the days as Other Paid Leave rather than
# deducting them - "Unrecorded Leave" explains an attendance gap after the
# fact; "Home Leave (Malaysia)" is an overseas-assignment staff member's
# planned trip home (e.g. for a visa renewal/visa-run), per the Long-
# Service Appreciation policy's "5 days of relief" - a paid trip home, not
# unpaid leave, and not an after-the-fact excuse needing supporting proof.
PAID_TRIP_NOTICE_TYPES = ("Unrecorded Leave", "Home Leave (Malaysia)")
# Movement Notice types that can't be submitted without a supporting document.
DOC_REQUIRED_NOTICE_TYPES = ("Unrecorded Leave", "Home Leave (Malaysia)")
BASE_OPTIONS = ["MY", "ZJ", "CD"]  # Malaysia, Zhejiang, Chengdu - which physical site this employee works at
# Malaysia and China are both UTC+8 with no DST, so a fixed offset covers
# every Base without needing an IANA tz database on the server (which runs
# in UTC) - used anywhere a wall-clock time is shown to staff, e.g. mobile
# clock-in, rather than datetime.now()'s server-local (UTC) time.
MYT = datetime.timezone(datetime.timedelta(hours=8))
LEAVE_TYPES = ["Annual Leave", "Medical Leave", "Hospitalisation Leave", "Unpaid Leave", "Maternity/Paternity Leave",
               "School Personal Leave"]
LEAVE_DOC_REQUIRED_TYPES = {"Medical Leave", "Hospitalisation Leave"}
ALLOWED_DOC_EXTENSIONS = {"pdf", "doc", "docx", "jpg", "jpeg", "png"}
ALLOWED_PHOTO_EXTENSIONS = {"jpg", "jpeg", "png"}
RACE_OPTIONS = ["Malay", "Chinese", "Iban", "Kadazan", "Other"]
RELIGION_OPTIONS = ["Islam", "Buddha", "Christian", "Other"]
HOLIDAY_STATE_OPTIONS = ["Johor", "China"]
MONTH_NAMES = ["", "January", "February", "March", "April", "May", "June",
               "July", "August", "September", "October", "November", "December"]

PAYMENT_DAY = 7  # payroll for a month is paid on this day of the following month


def payment_date_for(year, month):
    pay_year, pay_month = (year + 1, 1) if month == 12 else (year, month + 1)
    return datetime.date(pay_year, pay_month, PAYMENT_DAY)


def _default_value_date(year, month):
    """Crediting (value) date for the bank payment files: the usual pay day (the PAYMENT_DAY of the month
    AFTER the payroll month), but never a date already past - OCBC rejects a back-dated value date - so
    it falls back to today."""
    usual = payment_date_for(year, month).isoformat()
    today = datetime.datetime.now(MYT).date().isoformat()
    return usual if usual >= today else today


def payslip_release_date(db, year, month):
    """The date this month's payslip becomes visible to the employee on the
    Staff Portal - a day-of-month setting HR controls (Settings page),
    independent of Payment Day so a payslip can be shown a few days before
    or after actual payment if desired. Defaults to the 7th of the
    following month if never configured."""
    row = db.execute("SELECT value FROM payroll_settings WHERE key='payslip_release_day'").fetchone()
    release_day = int(row["value"]) if row else PAYMENT_DAY
    pay_year, pay_month = (year + 1, 1) if month == 12 else (year, month + 1)
    days_in_release_month = calendar.monthrange(pay_year, pay_month)[1]
    return datetime.date(pay_year, pay_month, min(release_day, days_in_release_month))

app = Flask(__name__)
app.jinja_env.globals["statutory_due_hint"] = statutory_due_hint
# Persisted to a file (under DATA_DIR - the Persistent Disk in production)
# rather than regenerated per process start: the server restarts often
# (crashes, Windows Startup, active development, a Render redeploy), and a
# new random key every time would silently log every logged-in employee out
# of the Staff Portal on every restart, not just after a real security event.
SECRET_KEY_PATH = os.path.join(DATA_DIR, ".secret_key")
if os.path.exists(SECRET_KEY_PATH):
    with open(SECRET_KEY_PATH, "r") as f:
        app.secret_key = f.read().strip()
else:
    app.secret_key = secrets.token_hex(32)
    with open(SECRET_KEY_PATH, "w") as f:
        f.write(app.secret_key)


@app.template_filter("weekday")
def weekday_filter(date_str):
    """Renders an ISO date string's day of week (e.g. 'Sat') - used
    wherever a bare date is shown so it's clear which day it falls on
    without needing to check a calendar."""
    try:
        return datetime.date.fromisoformat(date_str).strftime("%a")
    except (TypeError, ValueError):
        return ""


@app.context_processor
def inject_pending_counts():
    # Available on every HR-side page via base.html's nav, so a pending Leave
    # Request or Business Trip is visible at a glance instead of only showing
    # up after clicking into that page - the closest thing to a notification
    # this local-only app (no email/SMS setup) can offer.
    try:
        db = get_db()
        if session.get("hr_role") == "approver":
            # Scoped to just the employees assigned to this approver (e.g. Mr
            # Kee), matching what leave_requests_admin() itself will show them.
            pending_leave_count = db.execute(
                """SELECT COUNT(*) AS c FROM leave_requests lr
                   JOIN employees e ON e.emp_id = lr.emp_id
                   WHERE lr.status='Pending' AND e.leave_approver_username=?""",
                (session["hr_username"],),
            ).fetchone()["c"]
            pending_trip_count = db.execute(
                """SELECT COUNT(*) AS c FROM business_trips bt
                   JOIN employees e ON e.emp_id = bt.emp_id
                   WHERE bt.status='Pending' AND e.leave_approver_username=?""",
                (session["hr_username"],),
            ).fetchone()["c"]
            pending_medical_claim_count = 0  # Medical Claims is outside an approver's restricted access
            # For an approver (e.g. Mr Kee), the reminder is "how many of my
            # team have never had an appraisal at all" - there's no due-date
            # field to compare against, so "never appraised" is the signal.
            pending_appraisal_count = db.execute(
                """SELECT COUNT(*) AS c FROM employees e
                   WHERE e.appraisal_supervisor_username=? AND e.status != 'Inactive'
                     AND NOT EXISTS (SELECT 1 FROM appraisals a WHERE a.emp_id = e.emp_id)""",
                (session["hr_username"],),
            ).fetchone()["c"]
        else:
            pending_leave_count = db.execute(
                "SELECT COUNT(*) AS c FROM leave_requests WHERE status='Pending'"
            ).fetchone()["c"]
            pending_trip_count = db.execute(
                "SELECT COUNT(*) AS c FROM business_trips WHERE status='Pending'"
            ).fetchone()["c"]
            pending_medical_claim_count = db.execute(
                "SELECT COUNT(*) AS c FROM medical_claims WHERE status='Pending'"
            ).fetchone()["c"]
            pending_appraisal_count = db.execute(
                "SELECT COUNT(*) AS c FROM appraisals WHERE status='Submitted' AND hr_viewed_at IS NULL"
            ).fetchone()["c"]
        pending_profile_update_count = db.execute(
            "SELECT COUNT(*) AS c FROM profile_update_log WHERE hr_viewed_at IS NULL"
        ).fetchone()["c"] if session.get("hr_role") != "approver" else 0
        # can_approve_ot is a single company-wide approver (not a
        # per-employee assignment), so this is the same total for both an
        # approver and full HR admin - no scoping needed.
        pending_ot_claim_count = db.execute(
            "SELECT COUNT(*) AS c FROM ot_claims WHERE status='Pending'"
        ).fetchone()["c"]
        if session.get("hr_role") == "approver":
            # Scoped to just the applications handed to this specific
            # reviewer (a department manager) - never the whole inbox.
            pending_recruitment_count = db.execute(
                "SELECT COUNT(*) AS c FROM job_applications WHERE status='New' AND assigned_reviewer_username=?",
                (session["hr_username"],),
            ).fetchone()["c"]
        else:
            pending_recruitment_count = db.execute(
                "SELECT COUNT(*) AS c FROM job_applications WHERE status='New'"
            ).fetchone()["c"]
        pending_candidate_docs_count = 0
        pending_candidate_docs_list = []
        if session.get("hr_role") != "approver":
            _ensure_candidate_lock_columns(db)
            _ensure_doc_source(db)
            pending_candidate_docs_count = db.execute(
                """SELECT COUNT(*) AS c FROM job_applications ja
                   WHERE (ja.reupload_request IS NOT NULL AND ja.reupload_request != '')
                      OR EXISTS (SELECT 1 FROM job_application_documents d WHERE d.application_id = ja.id AND d.source='candidate'
                                 AND d.uploaded_at > COALESCE(ja.docs_seen_at, ''))"""
            ).fetchone()["c"]
            if pending_candidate_docs_count:
                # who, and what - shown in the menu badge's tooltip and as a note on the Recruitment page
                for ja in db.execute(
                    """SELECT ja.id, ja.full_name, ja.reupload_request FROM job_applications ja
                       WHERE (ja.reupload_request IS NOT NULL AND ja.reupload_request != '')
                          OR EXISTS (SELECT 1 FROM job_application_documents d WHERE d.application_id = ja.id AND d.source='candidate'
                                     AND d.uploaded_at > COALESCE(ja.docs_seen_at, ''))
                       ORDER BY ja.id""").fetchall():
                    what = [r["doc_type"] for r in db.execute(
                        """SELECT DISTINCT d.doc_type FROM job_application_documents d
                           JOIN job_applications x ON x.id = d.application_id
                           WHERE d.application_id=? AND d.source='candidate' AND d.uploaded_at > COALESCE(x.docs_seen_at, '')""",
                        (ja["id"],)).fetchall()]
                    pending_candidate_docs_list.append({
                        "id": ja["id"], "name": ja["full_name"], "what": [w for w in what if w],
                        "reupload": bool((ja["reupload_request"] or "").strip())})
    except sqlite3.OperationalError:
        return {}
    return {"pending_candidate_docs_count": pending_candidate_docs_count,
            "pending_candidate_docs_list": pending_candidate_docs_list,
            "pending_leave_count": pending_leave_count, "pending_trip_count": pending_trip_count,
            "pending_medical_claim_count": pending_medical_claim_count,
            "pending_appraisal_count": pending_appraisal_count,
            "pending_profile_update_count": pending_profile_update_count,
            "pending_ot_claim_count": pending_ot_claim_count,
            "pending_recruitment_count": pending_recruitment_count}


def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
    return g.db


@app.teardown_appcontext
def close_db(exception=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


class PayrollLocked(Exception):
    """Raised when someone tries to change attendance for a month whose payroll is already finalized."""

    def __init__(self, year, month, emp_id=None):
        super().__init__(f"Payroll {year}-{month:02d} is finalized")
        self.year, self.month, self.emp_id = year, month, emp_id


def _payroll_locked(db, emp_id, year, month):
    """True once this employee's payroll for the month is finalized, unless an admin has reopened that month."""
    try:
        done = db.execute(
            "SELECT 1 FROM payroll_runs WHERE emp_id=? AND year=? AND month=? AND finalized_at IS NOT NULL",
            (emp_id, year, month),
        ).fetchone()
        if not done:
            return False
        return db.execute("SELECT 1 FROM payroll_reopen WHERE year=? AND month=?", (year, month)).fetchone() is None
    except sqlite3.OperationalError:
        return False


def _assert_payroll_open(db, emp_id, year, month):
    """Blocks HR/approver edits to a finalized month. (One-off token routes and the employee portal have no
    HR login in the session, so they are unaffected.) Raising rolls back the whole request, since nothing
    is committed until the end of it."""
    if session.get("hr_username") and _payroll_locked(db, emp_id, year, month):
        raise PayrollLocked(year, month, emp_id)


@app.errorhandler(PayrollLocked)
def payroll_locked_page(e):
    name = ""
    try:
        row = get_db().execute("SELECT full_name FROM employees WHERE emp_id=?", (e.emp_id,)).fetchone()
        name = f" for {e.emp_id} - {row['full_name']}" if row else ""
    except Exception:
        pass
    month_label = f"{MONTH_NAMES[e.month]} {e.year}"
    page = (
        "<!doctype html><meta charset=utf-8><title>Payroll is locked</title>"
        "<body style=\"font-family:Arial,sans-serif;max-width:560px;margin:60px auto;padding:0 20px;\">"
        f"<h2 style=\"color:#b91c1c;\">Payroll {month_label} is already finalized{name}</h2>"
        "<p>Attendance, leave and OT for a finalized month can't be changed, so the payslip and the statutory "
        "files stay exactly as they were paid. <strong>Nothing was saved.</strong></p>"
        "<p>If a correction is really needed, an admin can <em>Reopen</em> the month from the Run Payroll page, "
        "make the change, then click <em>Lock again (keep saved figures)</em>.</p>"
        f"<p><a href=\"/payroll/{e.year}/{e.month}\">Go to Run Payroll - {month_label}</a> &nbsp;|&nbsp; "
        "<a href=\"javascript:history.back()\">Go back</a></p></body>"
    )
    return page, 409


# Paths reachable without an HR login. Deny-by-default (checked in
# require_hr_login below) rather than a decorator on every individual HR
# route, since a dozens-of-routes app makes it too easy to forget one.
HR_LOGIN_EXEMPT_PREFIXES = (
    "/static/",
    "/portal",       # Staff Portal has its own separate @portal_login_required gate
    "/where-am-i",   # public no-login GPS helper for staff to send HR their coordinates
    "/careers",      # public no-login online job application form for candidates
    "/api/",         # read-only payroll-export feed consumed by another local process
    "/hr/login",
    "/review-resume-login",  # branded alternate entry point to the same /hr/login form
    "/hr/logout",
    "/hr/setup",     # first-run only - locks itself once any hr_users row exists
    "/hr/restore-database",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/restore-uploads",   # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/migrate-schema",    # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/import-historical-payroll",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/bulk-set-medical-claim-limit",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/backup-database",   # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/backup-uploads",    # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/seed-attendance-daily",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/adjust-attendance",      # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/seed-ot-claims",         # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/seed-approved-ot-claims",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/correct-approved-ot-claim",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/set-pcb-override",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/delete-employee-month",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/backfill-ot-reasons",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/ot-claims-cleanup",      # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/set-work-pattern",       # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/delete-attendance-daily", # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/bulk-set-al-bf",         # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/backfill-leave-attendance-daily",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/backfill-unrecorded-leave-attendance",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/bulk-set-standard-hours",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/bulk-set-base",          # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/bulk-set-base-cd",       # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/bulk-set-standard-hours-cd-zj",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-i001-standard-start",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-zj-hours-and-off-saturdays",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/import-shamsury-august",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-s002-standard-start",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-cewi-flag-non-eligible",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fill-cd-off-saturdays-blanks",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-k002-meal-flag",     # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/replace-i001-ot-with-al",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/shorten-i001-ot-claim-notes",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/split-i001-ot-claim-notes",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-a001-a002-cewi-flag",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/import-halimah-august",   # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/delete-duplicate-m002-doc",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/set-i001-pcb-override-august",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/lock-pcb-l001-n001-s001-august",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/bulk-enable-mobile-clockin",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/add-sept-wecom-payments",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/add-september-ul-a007-m005",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-k002-mc-entitlement",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-h001-l002-september-weekends",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fill-h001-september-full-attendance",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fill-k003-september-full-attendance",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/seed-china-2026-mid-autumn-national-day",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/split-china-zj-cd-holidays",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-manual-pattern-september-weekends",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-i001-september-malaysia-day",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fill-k002-september-sundays",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fill-w001-w002-september-attendance",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fill-s001-september-sundays",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/split-al-bf-and-adjustment",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/fix-n001-may-al-days",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/assign-w001-w002-k004-to-kee",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/clear-k004-pre-join-attendance",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/clear-k004-blank-placeholder-attendance",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/set-base-off-day",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/resync-leave-days-from-daily",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/add-tp3",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/delete-leave-request",  # gated by RESTORE_TOKEN env var, not session - see route
    "/hr/scheduled-backup",  # gated by its own BACKUP_TOKEN env var - see route
)

# role='approver' users (e.g. Mr Kee) get a restricted account: leave
# requests only, plus the housekeeping routes every logged-in user needs.
# Which specific requests they can act on is enforced separately in
# leave_requests_admin/review_leave_request via employees.leave_approver_username.
# Always allowed for a logged-in approver, regardless of which capability
# flags they have.
APPROVER_ALWAYS_ALLOWED_PREFIXES = ("/hr/logout", "/hr/change-password")
# Capability flag (session key) -> path prefixes it unlocks for a
# role='approver' account. Mr Kee has both leave and appraisal; Mr Yang has
# appraisal and (now) OT claims.
APPROVER_CAPABILITY_PREFIXES = {
    # Business Trips reuses the same Leave Approver assignment - it's the
    # same "who's this person's supervisor" relationship, not a separate one.
    "can_approve_leave": ("/leave-requests", "/business-trips"),
    "can_approve_appraisal": ("/appraisals",),
    "can_approve_ot": ("/ot-claims",),
    "can_review_recruitment": ("/hr/recruitment",),
}


def _approver_home():
    """Where to send a role='approver' account after login or when they hit
    a page outside their capabilities - whichever section their flags grant,
    preferring Leave Requests if they have several."""
    if session.get("can_approve_leave") == "Y":
        return url_for("leave_requests_admin")
    if session.get("can_approve_appraisal") == "Y":
        return url_for("appraisal_team")
    if session.get("can_approve_ot") == "Y":
        return url_for("ot_claims_admin")
    if session.get("can_review_recruitment") == "Y":
        return url_for("recruitment_list")
    return url_for("hr_change_password")


@app.before_request
def require_hr_login():
    if request.path.startswith(HR_LOGIN_EXEMPT_PREFIXES):
        return None
    if not session.get("hr_username"):
        return redirect(url_for("hr_login", next=request.path))
    if session.get("hr_role") == "approver":
        allowed_prefixes = APPROVER_ALWAYS_ALLOWED_PREFIXES
        for flag, prefixes in APPROVER_CAPABILITY_PREFIXES.items():
            if session.get(flag) == "Y":
                allowed_prefixes += prefixes
        if not request.path.startswith(allowed_prefixes):
            return redirect(_approver_home())
    return None


def _shift_month(ym, delta):
    """'2026-10' shifted by delta months -> '2026-09'; '' stays ''."""
    if not ym:
        return ""
    y, m = (int(x) for x in ym.split("-"))
    m += delta
    while m < 1:
        y, m = y - 1, m + 12
    while m > 12:
        y, m = y + 1, m - 12
    return f"{y:04d}-{m:02d}"


def _payroll_default_month(db):
    """The month still to be run: a reopened/unlocked month if there is one, else the month after the latest
    finalized one (never later than the current month), else the current month."""
    today = datetime.date.today()
    year, month = today.year, today.month
    try:
        reopened = db.execute("SELECT year, month FROM payroll_reopen ORDER BY year, month LIMIT 1").fetchone()
        last = db.execute(
            "SELECT year, month FROM payroll_runs WHERE finalized_at IS NOT NULL ORDER BY year DESC, month DESC LIMIT 1"
        ).fetchone()
        if reopened:
            year, month = reopened["year"], reopened["month"]
        elif last:
            ny, nm = (last["year"], last["month"] + 1) if last["month"] < 12 else (last["year"] + 1, 1)
            if (ny, nm) <= (today.year, today.month):
                year, month = ny, nm
    except Exception:
        pass
    return year, month


@app.context_processor
def inject_globals():
    today = datetime.date.today()
    # The "Run Payroll" menu opens the month that still needs running, not whatever month it is today.
    try:
        pay_year, pay_month = _payroll_default_month(get_db())
    except Exception:
        pay_year, pay_month = today.year, today.month
    return {"month_names": MONTH_NAMES, "cur_year": today.year, "cur_month": today.month,
            "pay_year": pay_year, "pay_month": pay_month,
            "hr_username": session.get("hr_username"), "hr_role": session.get("hr_role"),
            "can_approve_leave": session.get("can_approve_leave"),
            "can_approve_appraisal": session.get("can_approve_appraisal"),
            "can_approve_ot": session.get("can_approve_ot")}


def employed_this_month(db, year, month, select_cols="emp_id"):
    """Active staff, plus anyone whose last working day falls on/after the
    start of this month - so someone who resigns mid-month still shows up
    for attendance/payroll for the month they actually worked part of.
    Someone with no last_working_day recorded is only included via Active
    status, since there's nothing to say they were still here this month.
    A recorded last_working_day always wins over status: if it's before this
    month they're excluded even if HR forgot to flip status to Inactive
    (same rule as the daily attendance view).
    Excludes anyone whose Date Joined is after the end of this month, so a
    new hire doesn't show up on attendance/payroll for months before they
    actually started (mirrors the Staff Portal's own _was_employed check)."""
    first_of_month = f"{year:04d}-{month:02d}-01"
    last_of_month = f"{year:04d}-{month:02d}-{calendar.monthrange(year, month)[1]:02d}"
    return db.execute(
        f"""SELECT {select_cols} FROM employees
            WHERE ((last_working_day IS NOT NULL AND last_working_day != '' AND last_working_day >= ?)
                   OR ((last_working_day IS NULL OR last_working_day = '') AND status='Active'))
              AND (date_joined IS NULL OR date_joined = '' OR date_joined <= ?)
            ORDER BY emp_id""",
        (first_of_month, last_of_month),
    ).fetchall()


# ---------------- Staff Portal: Auth ----------------

def portal_login_required(view):
    @functools.wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("portal_emp_id"):
            return redirect(url_for("portal_login", next=request.path))
        if request.method == "POST" and session.get("hr_username") and not session.get("portal_self_login"):
            # HR is previewing this employee's portal (portal_preview),
            # not the employee's own real login - block writes so a "just
            # looking" click can't silently overwrite the employee's real
            # data (this is exactly how an HR preview session once saved
            # HR's own email/phone/address onto an employee's record).
            # portal_self_login (set only by portal_login() itself) means
            # this employee's own login legitimately also carries HR access
            # (e.g. Mr Kee), so their own writes are not blocked.
            dest = request.referrer or url_for("portal_dashboard")
            sep = "&" if "?" in dest else "?"
            return redirect(f"{dest}{sep}preview_blocked=1")
        return view(*args, **kwargs)
    return wrapped


@app.route("/hr/go-to-portal")
def hr_go_to_portal():
    """The reverse of the Staff Portal's own merged login: an HR/approver
    user whose account is linked to an employee record (via that
    employee's hr_username, e.g. Linda = L002) jumps straight into their
    own Staff Portal without a second login. Does NOT clear the session
    (hr_username stays), and sets portal_self_login so the write-block
    that protects HR "view as employee" previews doesn't wrongly apply to
    this genuine self-access. Falls back to the normal portal login page
    if this HR account isn't linked to any employee."""
    db = get_db()
    emp = db.execute("SELECT emp_id FROM employees WHERE hr_username=?", (session.get("hr_username"),)).fetchone()
    if emp is None:
        return redirect(url_for("portal_login"))
    session["portal_emp_id"] = emp["emp_id"]
    session["portal_self_login"] = True
    return redirect(url_for("portal_dashboard"))


@app.route("/portal/login", methods=["GET", "POST"])
def portal_login():
    db = get_db()
    error = None
    if request.method == "POST":
        emp_id = request.form.get("emp_id", "").strip().upper()
        password = request.form.get("password", "")
        emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
        if emp is None or not emp["portal_password_hash"]:
            error = "Unknown Employee ID or portal account not yet activated. Contact HR."
        elif not check_password_hash(emp["portal_password_hash"], password):
            error = "Incorrect password."
        else:
            session.clear()
            session["portal_emp_id"] = emp_id
            # If this employee is also linked to an HR/approver account (e.g.
            # Mr Kee = K003 + hr_users 'kee'), one login now grants both -
            # they never need the separate /hr/login. portal_self_login marks
            # this as a genuine self-login (not an HR admin previewing via
            # portal_preview()), so portal_login_required knows not to block
            # their own writes below.
            if emp["hr_username"]:
                hr_user = db.execute("SELECT * FROM hr_users WHERE username=?", (emp["hr_username"],)).fetchone()
                if hr_user:
                    session["hr_username"] = hr_user["username"]
                    session["hr_role"] = hr_user["role"]
                    session["can_approve_leave"] = hr_user["can_approve_leave"]
                    session["can_approve_appraisal"] = hr_user["can_approve_appraisal"]
                    session["can_approve_ot"] = hr_user["can_approve_ot"]
                    session["can_review_recruitment"] = hr_user["can_review_recruitment"]
                    session["portal_self_login"] = True
            next_url = request.form.get("next") or url_for("portal_dashboard")
            return redirect(next_url)
    return render_template("portal_login.html", error=error, next=request.args.get("next", ""))


@app.route("/portal/logout")
def portal_logout():
    session.clear()
    return redirect(url_for("portal_login"))


@app.route("/employees/<emp_id>/portal-preview")
def portal_preview(emp_id):
    """Lets HR (role='admin') see exactly what an employee sees on their
    Staff Portal, without knowing/resetting their password. Sets
    portal_emp_id alongside the existing hr_username/hr_role (does NOT
    clear the session like a real portal login would), so the HR session
    is still there to return to via Exit Preview. Naturally unreachable by
    an 'approver' account since this route sits outside their allowed
    prefixes."""
    db = get_db()
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return "Employee not found", 404
    session["portal_emp_id"] = emp_id
    return redirect(url_for("portal_dashboard"))


@app.route("/portal/exit-preview")
def portal_exit_preview():
    """Ends an HR preview session (pops portal_emp_id only) without
    touching the HR login, unlike portal_logout which clears everything -
    that stays for real employees signing out of their own account."""
    return_emp_id = session.pop("portal_emp_id", None)
    if session.get("hr_username") and return_emp_id:
        return redirect(url_for("edit_employee", emp_id=return_emp_id))
    return redirect(url_for("portal_login"))


@app.route("/portal/forgot-password", methods=["GET", "POST"])
def portal_forgot_password():
    db = get_db()
    error = None
    success = False
    if request.method == "POST":
        emp_id = request.form.get("emp_id", "").strip().upper()
        ic_input = request.form.get("ic_passport_no", "").strip().replace("-", "").replace(" ", "")
        new_password = request.form.get("new_password", "")
        confirm_password = request.form.get("confirm_password", "")
        emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
        stored_ic = (emp["ic_passport_no"] or "").replace("-", "").replace(" ", "") if emp else ""
        # Identity is verified with Employee ID + IC/Passport No. (both already on
        # file with HR) rather than an email link, since this system has no email
        # server set up - matches how a small company without IT infra can still
        # offer genuine self-service instead of "ask HR every time".
        if emp is None or not ic_input or ic_input.upper() != stored_ic.upper():
            error = "Employee ID and IC/Passport No. don't match our records. Contact HR if you're stuck."
        elif len(new_password) < 4:
            error = "New password must be at least 4 characters."
        elif new_password != confirm_password:
            error = "New password and confirmation don't match."
        else:
            db.execute(
                "UPDATE employees SET portal_password_hash=? WHERE emp_id=?",
                (generate_password_hash(new_password), emp_id),
            )
            db.commit()
            success = True
    return render_template("portal_forgot_password.html", error=error, success=success)


def current_portal_employee(db):
    return db.execute("SELECT * FROM employees WHERE emp_id=?", (session["portal_emp_id"],)).fetchone()


def _portal_delete_own_pending(db, table, record_id, emp_id):
    """Lets an employee withdraw their own still-Pending request from any
    of the Staff Portal 'apply' features (Apply Leave, Medical Claim,
    Movement Notice, OT Claim) - never once it's been reviewed, since an
    Approved request may already have side effects elsewhere (attendance,
    leave balance) that deleting the record wouldn't undo. `table` is
    always one of a fixed set of internal literals, never user input."""
    if table == "leave_requests":
        # leave_request_documents.leave_request_id references this row - has
        # to go first, or the DELETE below fails a foreign-key check (PRAGMA
        # foreign_keys=ON) since a leave request now commonly has document(s).
        owns_it = db.execute(
            "SELECT 1 FROM leave_requests WHERE id=? AND emp_id=? AND status='Pending'",
            (record_id, emp_id),
        ).fetchone()
        if owns_it:
            db.execute("DELETE FROM leave_request_documents WHERE leave_request_id=?", (record_id,))
    elif table == "business_trips":
        _ensure_business_trip_documents_table(db)
        db.execute(
            """DELETE FROM business_trip_documents WHERE business_trip_id IN
               (SELECT id FROM business_trips WHERE id=? AND emp_id=? AND status='Pending')""",
            (record_id, emp_id),
        )
    db.execute(f"DELETE FROM {table} WHERE id=? AND emp_id=? AND status='Pending'", (record_id, emp_id))
    db.commit()


@app.route("/")
def index():
    if session.get("hr_role") == "approver":
        return redirect(_approver_home())
    pay_year, pay_month = _payroll_default_month(get_db())
    return redirect(url_for("run_payroll", year=pay_year, month=pay_month))


# ---------------- HR Login ----------------
# Separate from Staff Portal auth above - hr_users grants access to the
# whole HR/payroll side, employees.portal_password_hash only ever grants
# an employee access to their own portal page.

@app.route("/hr/login", methods=["GET", "POST"])
def hr_login():
    db = get_db()
    error = None
    if request.method == "POST":
        username = request.form.get("username", "").strip().lower()
        password = request.form.get("password", "")
        user = db.execute("SELECT * FROM hr_users WHERE username=?", (username,)).fetchone()
        if user is None or not check_password_hash(user["password_hash"], password):
            error = "Incorrect username or password."
        else:
            session.clear()
            session["hr_username"] = user["username"]
            session["hr_role"] = user["role"]
            session["can_approve_leave"] = user["can_approve_leave"]
            session["can_approve_appraisal"] = user["can_approve_appraisal"]
            session["can_approve_ot"] = user["can_approve_ot"]
            session["can_review_recruitment"] = user["can_review_recruitment"]
            next_url = request.form.get("next") or url_for("index")
            # Never redirect off-site or back into the login route itself.
            if not next_url.startswith("/") or next_url.startswith("/hr/login"):
                next_url = url_for("index")
            return redirect(next_url)
    no_hr_users = db.execute("SELECT 1 FROM hr_users LIMIT 1").fetchone() is None
    page_heading = request.values.get("heading") or None
    return render_template("hr_login.html", error=error, next=request.values.get("next", ""),
                            no_hr_users=no_hr_users, page_heading=page_heading)


@app.route("/review-resume-login")
def review_resume_login():
    """Branded alternate entry point to the exact same HR login (same
    hr_users table/session, no separate auth) - for department managers
    given only a Recruitment-reviewer account, so what they see says
    'Review Resume Login' instead of the generic HRMS Login, and lands
    them straight on Recruitment instead of the full payroll dashboard."""
    return render_template(
        "hr_login.html", error=None, next=request.args.get("next") or url_for("recruitment_list"),
        no_hr_users=False, page_heading="Review Resume Login",
    )


@app.route("/hr/logout")
def hr_logout():
    session.clear()
    return redirect(url_for("hr_login"))


@app.route("/hr/setup", methods=["GET", "POST"])
def hr_setup():
    """First-run only: creates the very first HR (role='admin') account on
    a brand new deployment that has no hr_users yet (e.g. right after
    deploying to Railway/Render, where the database bootstraps empty on
    purpose - no employee/payroll data or credentials ever leave the local
    machine via GitHub). Locks itself the moment any hr_users row exists,
    so it can't be used to create extra unauthorized accounts later."""
    db = get_db()
    if db.execute("SELECT 1 FROM hr_users LIMIT 1").fetchone() is not None:
        return redirect(url_for("hr_login"))

    error = None
    if request.method == "POST":
        username = request.form.get("username", "").strip().lower()
        password = request.form.get("password", "")
        full_name = request.form.get("full_name", "").strip()
        if not username or not password or not full_name:
            error = "Username, password, and full name are all required."
        elif len(password) < 4:
            error = "Password must be at least 4 characters."
        else:
            db.execute(
                "INSERT INTO hr_users (username, password_hash, full_name, created_at, role) VALUES (?,?,?,?,'admin')",
                (username, generate_password_hash(password), full_name,
                 datetime.datetime.now().isoformat(timespec="seconds")),
            )
            db.commit()
            session.clear()
            session["hr_username"] = username
            session["hr_role"] = "admin"
            return redirect(url_for("index"))
    return render_template("hr_setup.html", error=error)


@app.route("/hr/change-password", methods=["GET", "POST"])
def hr_change_password():
    db = get_db()
    error = None
    success = False
    if request.method == "POST":
        current_password = request.form.get("current_password", "")
        new_password = request.form.get("new_password", "")
        confirm_password = request.form.get("confirm_password", "")
        user = db.execute("SELECT * FROM hr_users WHERE username=?", (session["hr_username"],)).fetchone()
        if not check_password_hash(user["password_hash"], current_password):
            error = "Current password is incorrect."
        elif len(new_password) < 4:
            error = "New password must be at least 4 characters."
        elif new_password != confirm_password:
            error = "New password and confirmation don't match."
        else:
            db.execute("UPDATE hr_users SET password_hash=? WHERE username=?",
                       (generate_password_hash(new_password), session["hr_username"]))
            db.commit()
            success = True
    return render_template("hr_change_password.html", error=error, success=success)


# ---------------- HR Accounts (restricted logins for approvers/reviewers) ----------------
# role='admin' only (never in APPROVER_CAPABILITY_PREFIXES, so the
# before_request gate already blocks any 'approver' account from reaching
# these routes at all). Lets HR self-service a limited login for e.g. a
# department manager who should only review their own Recruitment
# candidates, without asking a developer to hand-write a one-off script
# each time - same account shape as the existing Kee/Yang approver rows,
# just created through a form instead of a one-off migration.

APPROVER_CAPABILITY_FLAGS = [
    ("can_approve_leave", "Approve Leave Requests / Movement Notices"),
    ("can_approve_appraisal", "Approve Appraisals"),
    ("can_approve_ot", "Approve OT Claims"),
    ("can_review_recruitment", "Review Recruitment candidates"),
]


@app.route("/hr/accounts")
def hr_accounts():
    db = get_db()
    accounts = db.execute(
        "SELECT * FROM hr_users WHERE role='approver' ORDER BY full_name"
    ).fetchall()
    return render_template("hr_accounts.html", accounts=accounts, capability_flags=APPROVER_CAPABILITY_FLAGS)


@app.route("/hr/accounts/create", methods=["POST"])
def hr_accounts_create():
    db = get_db()
    username = request.form.get("username", "").strip().lower()
    full_name = request.form.get("full_name", "").strip()
    password = request.form.get("password", "")
    if not username or not full_name or len(password) < 4:
        return "Username, full name, and a password of at least 4 characters are all required.", 400
    if db.execute("SELECT 1 FROM hr_users WHERE username=?", (username,)).fetchone() is not None:
        return f"Username {username!r} is already taken.", 400
    flags = {flag: ("Y" if request.form.get(flag) else "N") for flag, _label in APPROVER_CAPABILITY_FLAGS}
    db.execute(
        """INSERT INTO hr_users (username, password_hash, full_name, created_at, role,
               can_approve_leave, can_approve_appraisal, can_approve_ot, can_review_recruitment)
           VALUES (?,?,?,?,'approver',?,?,?,?)""",
        (username, generate_password_hash(password), full_name,
         datetime.datetime.now().isoformat(timespec="seconds"),
         flags["can_approve_leave"], flags["can_approve_appraisal"],
         flags["can_approve_ot"], flags["can_review_recruitment"]),
    )
    db.commit()
    return redirect(url_for("hr_accounts"))


@app.route("/hr/accounts/<username>/update", methods=["POST"])
def hr_accounts_update(username):
    db = get_db()
    if db.execute("SELECT 1 FROM hr_users WHERE username=? AND role='approver'", (username,)).fetchone() is None:
        abort(404)
    full_name = request.form.get("full_name", "").strip()
    flags = {flag: ("Y" if request.form.get(flag) else "N") for flag, _label in APPROVER_CAPABILITY_FLAGS}
    db.execute(
        """UPDATE hr_users SET full_name=?, can_approve_leave=?, can_approve_appraisal=?,
               can_approve_ot=?, can_review_recruitment=? WHERE username=?""",
        (full_name, flags["can_approve_leave"], flags["can_approve_appraisal"],
         flags["can_approve_ot"], flags["can_review_recruitment"], username),
    )
    db.commit()
    return redirect(url_for("hr_accounts"))


@app.route("/hr/accounts/<username>/reset-password", methods=["POST"])
def hr_accounts_reset_password(username):
    db = get_db()
    if db.execute("SELECT 1 FROM hr_users WHERE username=? AND role='approver'", (username,)).fetchone() is None:
        abort(404)
    password = request.form.get("password", "")
    if len(password) < 4:
        return "Password must be at least 4 characters.", 400
    db.execute("UPDATE hr_users SET password_hash=? WHERE username=?",
               (generate_password_hash(password), username))
    db.commit()
    return redirect(url_for("hr_accounts"))


# ---------------- Employees ----------------

TEXT_FIELDS = ["full_name", "ic_passport_no", "date_of_birth", "marital_status",
               "race", "religion", "holiday_state", "epf_no", "socso_no", "tax_no", "skbbk_flag", "eis_flag",
               "department", "position", "status", "base", "work_pattern", "bank_name", "bank_account_no",
               "phone_number", "hp_no", "email", "address",
               "emergency_contact_1_name", "emergency_contact_1_phone", "emergency_contact_1_relationship",
               "emergency_contact_2_name", "emergency_contact_2_phone", "emergency_contact_2_relationship",
               "date_joined", "last_working_day", "probation_end_date",
               "passport_expiry", "work_permit_expiry", "termination_notice_period",
               "confirmation_date", "resignation_date", "appraisal_supervisor_username",
               "leave_approver_username", "hr_username", "ot_approval_required",
               "standard_start", "standard_end", "mobile_clockin_enabled", "clockin_location_id"]
NUM_FIELDS = ["basic_salary", "working_days_week", "working_hours_day",
              "additional_epf_employee", "annual_leave_entitlement", "al_bf_days", "mc_entitlement",
              "hospitalisation_leave_entitlement", "medical_claim_limit"]
NULLABLE_NUM_FIELDS = ["confirmed_new_salary"]
ALLOWANCE_FIELDS = [
    ("transport_allowance", "transport_allowance_flag", "transport_allowance_effective_date"),
    ("meal_allowance_rate", "meal_allowance_flag", "meal_allowance_effective_date"),
    ("position_allowance", "position_allowance_flag", "position_allowance_effective_date"),
    ("cewi_rate", "cewi_flag", "cewi_effective_date"),
    ("training_incentive", "training_incentive_flag", "training_incentive_effective_date"),
    ("oversea_incentive", "oversea_incentive_flag", "oversea_incentive_effective_date"),
]


def _employee_fields_from_form(f):
    """Builds a {column: value} dict from the employee_edit.html form,
    shared by both the add and edit routes so the field list only lives
    in one place."""
    fields = {}
    for name in TEXT_FIELDS:
        fields[name] = f.get(name) or None
    # Store IC/passport numbers without dashes/spaces so every record is
    # consistent regardless of how it was typed (e.g. "820613-01-5226" and
    # "820613015226" both save as the latter).
    if fields.get("ic_passport_no"):
        fields["ic_passport_no"] = fields["ic_passport_no"].replace("-", "").replace(" ", "")
    for name in NUM_FIELDS:
        fields[name] = float(f.get(name) or 0)
    for name in NULLABLE_NUM_FIELDS:
        raw = f.get(name)
        fields[name] = float(raw) if raw else None
    for amount_field, flag_field, date_field in ALLOWANCE_FIELDS:
        fields[amount_field] = float(f.get(amount_field) or 0)
        fields[flag_field] = f.get(flag_field, "N")
        fields[date_field] = f.get(date_field) or None

    # Confirming an employee with a new salary immediately becomes their
    # actual Basic Salary for payroll - no separate manual step, and no
    # mid-month blending (matches how the source workbook's Salary
    # Adjustment Log always worked: apply the new figure, whole month).
    if fields.get("confirmed_new_salary") is not None:
        fields["basic_salary"] = fields["confirmed_new_salary"]

    return fields


ALLOWANCE_HISTORY_LABELS = {
    "transport_allowance": "Transport Allowance (RM/month)",
    "meal_allowance_rate": "Meal Allowance (RM/day)",
    "position_allowance": "Position Allowance (RM/month)",
    "cewi_rate": "CEWI (RM/day)",
    "training_incentive": "Training Incentive (RM/month)",
    "oversea_incentive": "Oversea Incentive (RM/month)",
}


def _record_allowance_history(db, emp_id, old, new_fields, form, skip=()):
    """Keeps the Allowance History in step with the Allowances table: when an amount changes (or an allowance is
    switched on/off) the open row is closed the day before the new date and a new row starts. The new date is the
    "New amount valid from" box on the row, else today. `old` is the employee's row before the save (None = a new
    employee). Payroll does not read this table - it is the record of who got what from when to when."""
    who = session.get("hr_username")
    now = datetime.datetime.now().isoformat(timespec="seconds")
    today = datetime.date.today()
    for amount_field, flag_field, date_field in ALLOWANCE_FIELDS:
        if amount_field in skip:
            continue
        new_amt = float(new_fields.get(amount_field) or 0)
        new_on = new_fields.get(flag_field) == "Y" and new_amt > 0
        old_amt = float((old[amount_field] if old is not None else 0) or 0)
        old_on = old is not None and old[flag_field] == "Y" and old_amt > 0
        if new_on == old_on and (not new_on or abs(new_amt - old_amt) < 0.005):
            continue
        valid_from = (form.get(f"{amount_field}_valid_from") or "").strip()
        if not valid_from:
            if old is None:
                valid_from = new_fields.get(date_field) or new_fields.get("date_joined") or today.isoformat()
            else:
                valid_from = today.isoformat()
        try:
            from_day = datetime.date.fromisoformat(valid_from)
        except ValueError:
            from_day = today
            valid_from = today.isoformat()
        for r in db.execute(
                "SELECT id, valid_from FROM allowance_history WHERE emp_id=? AND allowance=? AND valid_to IS NULL",
                (emp_id, amount_field)).fetchall():
            end = (from_day - datetime.timedelta(days=1)).isoformat()
            if r["valid_from"] and end < r["valid_from"]:
                end = r["valid_from"]
            db.execute("UPDATE allowance_history SET valid_to=? WHERE id=?", (end, r["id"]))
        if new_on:
            db.execute(
                """INSERT INTO allowance_history (emp_id, allowance, amount, valid_from, valid_to, recorded_by, recorded_at)
                   VALUES (?,?,?,?,NULL,?,?)""",
                (emp_id, amount_field, new_amt, valid_from, who, now))


_ALLOWANCE_LINE_KEY = re.compile(r"^al__([a-z_]+)__(\d+)__(amount|flag|from|to)$")


def _parse_allowance_lines(form):
    """The Allowances table sends one or more lines per allowance (amount, flag, from, to). Returns
    ({allowance: [line, ...]}, error). An allowance is only handled when its marker (al_present__<key>) is in
    the form, so an old page that still sends the single amount keeps working."""
    present = {k[len("al_present__"):] for k in form.keys() if k.startswith("al_present__")}
    raw = {}
    for k in form.keys():
        m = _ALLOWANCE_LINE_KEY.match(k)
        if m and m.group(1) in present:
            raw.setdefault(m.group(1), {}).setdefault(int(m.group(2)), {})[m.group(3)] = (form.get(k) or "").strip()
    result = {}
    for key in present:
        if key not in ALLOWANCE_HISTORY_LABELS:
            continue
        lines = []
        for _, d in sorted(raw.get(key, {}).items()):
            try:
                _empty_amount = float(d.get("amount") or 0) == 0
            except ValueError:
                _empty_amount = False
            if _empty_amount and not d.get("from"):
                continue  # an empty line
            label = ALLOWANCE_HISTORY_LABELS[key]
            try:
                amount = float(d.get("amount") or 0)
            except ValueError:
                return None, f"{label}: '{d.get('amount')}' is not a number."
            if amount < 0:
                return None, f"{label}: the amount cannot be negative."
            if not d.get("from"):
                return None, f"{label}: every line needs a From date."
            try:
                d_from = datetime.date.fromisoformat(d["from"])
                d_to = datetime.date.fromisoformat(d["to"]) if d.get("to") else None
            except ValueError:
                return None, f"{label}: a date is not valid."
            if d_to and d_to < d_from:
                return None, f"{label}: the To date ({d['to']}) is before the From date ({d['from']})."
            lines.append({"amount": amount, "flag": "N" if d.get("flag") == "N" else "Y",
                          "from": d["from"], "to": d.get("to") or None, "d_from": d_from, "d_to": d_to})
        active = sorted((ln for ln in lines if ln["flag"] == "Y"), key=lambda ln: ln["d_from"])
        for prev, nxt in zip(active, active[1:]):
            if prev["d_to"] is None or nxt["d_from"] <= prev["d_to"]:
                return None, (f"{ALLOWANCE_HISTORY_LABELS[key]}: the lines overlap (one from {prev['from']} to "
                              f"{prev['to'] or 'current'}, the next from {nxt['from']}). Give each line its own dates.")
        result[key] = sorted(lines, key=lambda ln: ln["d_from"])
    return result, None


def _master_from_lines(lines, today):
    """What the single Amount / Flag / Effective Date on the employee record should show for a set of lines:
    the line covering today (else the latest one that has started, else the first)."""
    if not lines:
        return 0.0, "N", None
    cur = None
    for ln in lines:
        if ln["d_from"] <= today and (ln["d_to"] is None or today <= ln["d_to"]):
            cur = ln
    if cur is None:
        started = [ln for ln in lines if ln["d_from"] <= today]
        cur = started[-1] if started else lines[0]
    return cur["amount"], (cur["flag"] if cur["amount"] > 0 else "N"), lines[0]["from"]


def _save_allowance_lines(db, emp_id, lines_map, who):
    now = datetime.datetime.now().isoformat(timespec="seconds")
    for key, lines in lines_map.items():
        db.execute("DELETE FROM allowance_history WHERE emp_id=? AND allowance=?", (emp_id, key))
        for ln in lines:
            db.execute(
                """INSERT INTO allowance_history (emp_id, allowance, amount, flag, valid_from, valid_to, recorded_by, recorded_at)
                   VALUES (?,?,?,?,?,?,?,?)""",
                (emp_id, key, ln["amount"], ln["flag"], ln["from"], ln["to"], who, now))


def _eis_applies(dob_str, eis_flag):
    """Same 18-59 working-age rule as calc_eis() in payroll_calc.py, plus the
    manual eis_flag override, just based on today's date rather than a
    specific payroll month - this is only for the at-a-glance Employee
    Master column, not for actual payroll."""
    if eis_flag == "N":
        return False
    if not dob_str:
        return None
    dob = datetime.date.fromisoformat(dob_str)
    age = (datetime.date.today() - dob).days // 365
    return 18 <= age < 60


def _age_from_dob(dob_str):
    """Completed years as of today from a YYYY-MM-DD date of birth (None if blank/invalid)."""
    try:
        dob = datetime.date.fromisoformat((dob_str or "").strip())
    except ValueError:
        return None
    today = datetime.date.today()
    age = today.year - dob.year - ((today.month, today.day) < (dob.month, dob.day))
    return age if 0 <= age < 110 else None


@app.route("/employees")
def employees():
    db = get_db()
    view = request.args.get("view", "active")
    if view == "inactive":
        rows = db.execute(
            "SELECT * FROM employees WHERE status='Inactive' ORDER BY emp_id"
        ).fetchall()
    else:
        rows = db.execute(
            "SELECT * FROM employees WHERE status != 'Inactive' ORDER BY emp_id"
        ).fetchall()
    inactive_count = db.execute(
        "SELECT COUNT(*) AS c FROM employees WHERE status='Inactive'"
    ).fetchone()["c"]
    eis_applies = {e["emp_id"]: _eis_applies(e["date_of_birth"], e["eis_flag"]) for e in rows}
    depts = sorted({e["department"] for e in rows if e["department"]})
    positions = sorted({e["position"] for e in rows if e["position"]})
    ages = {e["emp_id"]: _age_from_dob(e["date_of_birth"]) for e in rows}
    return render_template("employees.html", employees=rows, view=view,
                            inactive_count=inactive_count, eis_applies=eis_applies,
                            depts=depts, positions=positions, ages=ages)


EMPLOYEE_EXPORT_COLUMNS = [
    ("ID", "emp_id"), ("Name", "full_name"), ("Base", "base"), ("Dept", "department"),
    ("Position", "position"), ("Join Date", "date_joined"), ("Confirm Date", "confirmation_date"),
    ("Resign Date", "last_working_day"), ("EIS", "eis"), ("Basic (RM)", "basic_salary"),
    ("Bank", "bank_name"), ("Account No.", "bank_account_no"), ("IC / Passport No.", "ic_passport_no"),
    ("Date of Birth", "date_of_birth"), ("Age", "age"), ("Race", "race"), ("Religion", "religion"),
    ("Marital Status", "marital_status"), ("Phone Number", "phone_number"), ("HP No.", "hp_no"),
    ("Email", "email"), ("Work Pattern", "work_pattern"), ("Probation End", "probation_end_date"),
    ("SKBBK", "skbbk_flag"), ("Days/Week", "working_days_week"),
    ("AL Entitlement", "annual_leave_entitlement"), ("MC Entitlement", "mc_entitlement"),
    ("Hosp. Entitlement", "hospitalisation_leave_entitlement"),
]


@app.route("/employees/export")
def employees_export():
    """Same rows/columns as the Employee Master page (all of them, not just
    whichever the Columns dropdown currently shows - a full data dump to
    filter/sort in Excel), as a downloadable .xlsx. Active or Inactive
    staff, matching whichever tab's ?view= the download link was clicked
    from."""
    db = get_db()
    view = request.args.get("view", "active")
    if view == "inactive":
        rows = db.execute("SELECT * FROM employees WHERE status='Inactive' ORDER BY emp_id").fetchall()
    else:
        rows = db.execute("SELECT * FROM employees WHERE status != 'Inactive' ORDER BY emp_id").fetchall()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Inactive Staff" if view == "inactive" else "Active Staff"

    ws.cell(row=1, column=1, value="TIANMA PRECISION SDN BHD").font = Font(bold=True, size=16)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(EMPLOYEE_EXPORT_COLUMNS))
    ws.cell(row=2, column=1, value=f"Employee Master - {ws.title}").font = Font(bold=True, size=14)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(EMPLOYEE_EXPORT_COLUMNS))

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1D4ED8")
    for col_idx, (label, _) in enumerate(EMPLOYEE_EXPORT_COLUMNS, start=1):
        cell = ws.cell(row=3, column=col_idx, value=label)
        cell.font = header_font
        cell.fill = header_fill

    row_idx = 4
    for e in rows:
        applies = _eis_applies(e["date_of_birth"], e["eis_flag"])
        eis_value = "?" if applies is None else ("Yes" if applies else "No")
        values = dict(e)
        values["eis"] = eis_value
        values["age"] = _age_from_dob(e["date_of_birth"])
        for col_idx, (label, key) in enumerate(EMPLOYEE_EXPORT_COLUMNS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=values.get(key))
            if label in ("Basic (RM)",) and values.get(key) is not None:
                cell.number_format = "#,##0.00"
        row_idx += 1

    ws.freeze_panes = "C4"
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 26
    for col_idx in range(3, len(EMPLOYEE_EXPORT_COLUMNS) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 14

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Employee_Master_{ws.title.replace(' ', '_')}.xlsx"
    return Response(
        buf.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


def _next_emp_id_suggestions(db):
    """For the Add New Employee page's ID-prefix helper - every existing
    emp_id is a single uppercase letter + 3-digit number (e.g. K002,
    M008), so this groups them by letter and works out the next free
    number per letter (max used + 1, zero-padded), letting HR pick a
    prefix and see the actual next ID instead of checking the Employees
    list by hand. Only covers letters already in use; a brand-new
    letter still just gets typed directly into the ID field."""
    rows = db.execute("SELECT emp_id FROM employees").fetchall()
    by_prefix = {}
    for r in rows:
        emp_id = r["emp_id"] or ""
        m = re.fullmatch(r"([A-Za-z])(\d{3})", emp_id)
        if not m:
            continue
        prefix, num = m.group(1).upper(), int(m.group(2))
        by_prefix[prefix] = max(by_prefix.get(prefix, 0), num)
    return {prefix: f"{prefix}{max_num + 1:03d}" for prefix, max_num in sorted(by_prefix.items())}


@app.route("/employees/new", methods=["GET", "POST"])
def add_employee():
    db = get_db()
    error = None
    if request.method == "POST":
        emp_id = (request.form.get("emp_id") or "").strip()
        if not emp_id:
            error = "Employee ID is required."
        elif db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone():
            error = f"Employee ID '{emp_id}' already exists."
        else:
            fields = _employee_fields_from_form(request.form)
            _record_allowance_history(db, emp_id, None, fields, request.form)
            columns = ["emp_id"] + list(fields.keys())
            placeholders = ",".join(["?"] * len(columns))
            db.execute(
                f"INSERT INTO employees ({','.join(columns)}) VALUES ({placeholders})",
                [emp_id] + list(fields.values()),
            )
            # Seed Salary History with an "Initial" record tied to Date Joined,
            # so every employee's history starts from a known baseline rather
            # than only showing changes made after this feature existed.
            starting_salary = fields.get("basic_salary") or 0
            db.execute(
                """INSERT INTO salary_history (emp_id, effective_date, old_salary, new_salary, increment, reason, recorded_at)
                   VALUES (?,?,?,?,?,?,?)""",
                (emp_id, fields.get("date_joined") or datetime.date.today().isoformat(),
                 starting_salary, starting_salary, 0, "Initial",
                 datetime.datetime.now().isoformat(timespec="seconds")),
            )
            # Same idea for Probation Extension - if a Probation End Date was
            # set at creation, log it as the baseline so the history isn't
            # blank until the first actual extension.
            if fields.get("probation_end_date"):
                db.execute(
                    """INSERT INTO probation_extensions (emp_id, previous_end_date, new_end_date, reason, extended_at)
                       VALUES (?,?,?,?,?)""",
                    (emp_id, "(not set)", fields["probation_end_date"], "Initial",
                     datetime.datetime.now().isoformat(timespec="seconds")),
                )
            # If this employee was created via Create Employee Record on a
            # Recruitment application (source_application_id hidden field),
            # copy that application's uploaded documents over too - see
            # _copy_application_documents_to_employee.
            source_application_id = request.form.get("source_application_id")
            if source_application_id:
                _copy_application_documents_to_employee(db, int(source_application_id), emp_id)
                _set_employee_photo_from_recruitment(db, emp_id)
            db.commit()
            return redirect(url_for("edit_employee", emp_id=emp_id))
    clockin_locations = db.execute(
        "SELECT id, base, label FROM clockin_locations ORDER BY base, id"
    ).fetchall()
    return render_template("employee_edit.html", emp={}, is_new=True, error=error,
                            race_options=RACE_OPTIONS, religion_options=RELIGION_OPTIONS,
                            holiday_state_options=HOLIDAY_STATE_OPTIONS, base_options=BASE_OPTIONS,
                            clockin_locations=clockin_locations,
                            emp_id_suggestions=_next_emp_id_suggestions(db))


@app.route("/employees/<emp_id>/edit", methods=["GET", "POST"])
def edit_employee(emp_id):
    db = get_db()
    if request.method == "POST":
        fields = _employee_fields_from_form(request.form)
        lines_map, lines_error = _parse_allowance_lines(request.form)
        if lines_error:
            return (f"Not saved: {lines_error} Go back, fix it and save again.", 400)
        for key, lines in lines_map.items():
            amount_field, flag_field, date_field = next(a for a in ALLOWANCE_FIELDS if a[0] == key)
            fields[amount_field], fields[flag_field], fields[date_field] = _master_from_lines(lines, datetime.date.today())
        # Normal Start/End Time on an existing employee only changes through
        # the Working Schedule History log (dated, and kept), never by
        # saving this form - a stale form would otherwise overwrite a
        # scheduled change that has since taken effect.
        fields.pop("standard_start", None)
        fields.pop("standard_end", None)
        new_password = request.form.get("portal_password", "").strip()
        if new_password:
            fields["portal_password_hash"] = generate_password_hash(new_password)
        # If Probation End Date is being set for the first time (was empty,
        # now isn't), log it as the Initial baseline in Probation Extension
        # history - same "normal setup now has a starting record" logic as
        # the Salary History Initial row.
        if fields.get("probation_end_date"):
            was_empty = db.execute(
                "SELECT 1 FROM employees WHERE emp_id=? AND (probation_end_date IS NULL OR probation_end_date='')",
                (emp_id,),
            ).fetchone()
            if was_empty:
                db.execute(
                    """INSERT INTO probation_extensions (emp_id, previous_end_date, new_end_date, reason, extended_at)
                       VALUES (?,?,?,?,?)""",
                    (emp_id, "(not set)", fields["probation_end_date"], "Initial",
                     datetime.datetime.now().isoformat(timespec="seconds")),
                )
        old_row = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
        set_clause = ",".join(f"{col}=?" for col in fields)
        db.execute(
            f"UPDATE employees SET {set_clause} WHERE emp_id=?",
            list(fields.values()) + [emp_id],
        )
        _save_allowance_lines(db, emp_id, lines_map, session.get("hr_username"))
        if old_row is not None:
            _record_allowance_history(db, emp_id, old_row, fields, request.form, skip=set(lines_map))
        db.commit()
        return redirect(url_for("edit_employee", emp_id=emp_id))

    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    tax_profile = db.execute("SELECT * FROM tax_profile WHERE emp_id=?", (emp_id,)).fetchone()
    extensions = db.execute(
        "SELECT * FROM probation_extensions WHERE emp_id=? ORDER BY extended_at DESC",
        (emp_id,),
    ).fetchall()
    salary_history = db.execute(
        """SELECT * FROM salary_history WHERE emp_id=?
           ORDER BY (reason = 'Initial') DESC, effective_date DESC, recorded_at DESC""",
        (emp_id,),
    ).fetchall()
    documents = db.execute(
        "SELECT * FROM employee_documents WHERE emp_id=? ORDER BY uploaded_at DESC",
        (emp_id,),
    ).fetchall()
    company_payments = db.execute(
        "SELECT * FROM company_payments WHERE emp_id=? ORDER BY payment_date DESC, recorded_at DESC",
        (emp_id,),
    ).fetchall()
    al_adjustments = db.execute(
        "SELECT * FROM al_adjustments WHERE emp_id=? ORDER BY adj_date DESC, created_at DESC",
        (emp_id,),
    ).fetchall()
    al_adjustment_docs = {}
    for d in db.execute(
        """SELECT d.* FROM al_adjustment_documents d JOIN al_adjustments a ON a.id = d.adjustment_id
           WHERE a.emp_id=? ORDER BY d.uploaded_at""", (emp_id,),
    ).fetchall():
        al_adjustment_docs.setdefault(d["adjustment_id"], []).append(d)
    allowance_lines = {}
    try:
        for r in db.execute("SELECT * FROM allowance_history WHERE emp_id=? ORDER BY valid_from, id", (emp_id,)).fetchall():
            allowance_lines.setdefault(r["allowance"], []).append(
                {"amount": r["amount"], "flag": r["flag"] or "Y", "from": r["valid_from"] or "", "to": r["valid_to"] or ""})
    except sqlite3.OperationalError:
        pass
    for amount_field, flag_field, date_field in ALLOWANCE_FIELDS:
        if amount_field not in allowance_lines:   # no lines yet: show the single amount as the first line
            allowance_lines[amount_field] = [{
                "amount": emp[amount_field] or 0, "flag": emp[flag_field] or "N",
                "from": emp[date_field] or "", "to": ""}]
    overseas_assignments = []
    performance_evaluations = []
    try:
        overseas_assignments = [
            {**dict(r), "months_elapsed": _months_elapsed(
                r["start_date"], r["end_date"] or datetime.date.today().isoformat()
            )}
            for r in db.execute(
                "SELECT * FROM overseas_assignments WHERE emp_id=? ORDER BY start_date DESC", (emp_id,)
            ).fetchall()
        ]
        performance_evaluations = db.execute(
            "SELECT * FROM performance_evaluations WHERE emp_id=? ORDER BY eval_date DESC, uploaded_at DESC",
            (emp_id,),
        ).fetchall()
    except sqlite3.OperationalError:
        pass  # not migrated in on this deploy yet

    eis_applies = _eis_applies(emp["date_of_birth"], emp["eis_flag"])

    al_year = int(emp["last_working_day"][:4]) if emp["last_working_day"] else datetime.date.today().year
    prorated_al, al_note = _prorated_al_note(emp, al_year)
    al_used = db.execute(
        "SELECT COALESCE(SUM(al_days),0) AS al FROM attendance_monthly WHERE emp_id=? AND year=?",
        (emp_id, al_year),
    ).fetchone()["al"]
    # prorated_al is None either because the full year is employed (no
    # proration needed - al_note is also None) or because there isn't
    # enough data on file to prorate reliably (al_note explains why). Only
    # the latter should suppress the entitlement/balance display.
    if prorated_al is not None:
        al_entitlement_effective = prorated_al
    elif not al_note:
        al_entitlement_effective = emp["annual_leave_entitlement"] or 0
    else:
        al_entitlement_effective = None
    al_bf = _al_bf_for_year(emp, al_year)
    al_total_available = round(al_entitlement_effective + al_bf, 2) if al_entitlement_effective is not None else None
    al_balance = round(al_total_available - al_used, 2) if al_total_available is not None else None

    appraisal_supervisors = db.execute(
        "SELECT username, full_name FROM hr_users WHERE can_approve_appraisal='Y' ORDER BY full_name"
    ).fetchall()
    leave_approvers = db.execute(
        "SELECT username, full_name FROM hr_users WHERE can_approve_leave='Y' ORDER BY full_name"
    ).fetchall()
    hr_accounts = db.execute("SELECT username, full_name FROM hr_users ORDER BY full_name").fetchall()
    clockin_locations = db.execute(
        "SELECT id, base, label FROM clockin_locations ORDER BY base, id"
    ).fetchall()
    schedule_log = _schedule_log_rows(db, emp_id=emp_id)

    current_assignment = next((a for a in overseas_assignments if not a["end_date"]), None)
    long_service_milestone = (
        _long_service_milestone(current_assignment["months_elapsed"]) if current_assignment else None
    )
    return render_template("employee_edit.html", emp=emp, is_new=False, extensions=extensions,
                            schedule_log=schedule_log, salary_history=salary_history, eis_applies=eis_applies,
                            documents=documents, document_types=DOCUMENT_TYPES,
                            company_payments=company_payments, al_adjustments=al_adjustments, al_adjustment_docs=al_adjustment_docs,
                            al_note=al_note, al_year=al_year, al_entitlement_effective=al_entitlement_effective,
                            al_used=al_used, al_balance=al_balance, al_bf=al_bf, al_total_available=al_total_available,
                            race_options=RACE_OPTIONS, religion_options=RELIGION_OPTIONS,
                            holiday_state_options=HOLIDAY_STATE_OPTIONS, base_options=BASE_OPTIONS,
                            appraisal_supervisors=appraisal_supervisors, leave_approvers=leave_approvers,
                            hr_accounts=hr_accounts, clockin_locations=clockin_locations,
                            schedule_error=SCHEDULE_ERRORS.get(request.args.get("schedule_err")),
                            allowance_lines=allowance_lines, allowance_history_labels=ALLOWANCE_HISTORY_LABELS,
                            overseas_assignments=overseas_assignments, performance_evaluations=performance_evaluations,
                            current_assignment=current_assignment, long_service_milestone=long_service_milestone,
                            tax_profile=tax_profile, loe_info=_signed_loe_info(db, emp),
                            recruitment_photo=(not emp["photo_path"]) and bool(_recruitment_photo_path(db, emp)))


@app.route("/employees/<emp_id>/tax-profile/update", methods=["POST"])
def update_tax_profile(emp_id):
    db = get_db()
    emp = db.execute("SELECT emp_id FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404
    f = request.form
    tax_category = f.get("tax_category") or "Single"
    children_full = int(f.get("children_full_relief") or 0)
    children_half = int(f.get("children_half_relief") or 0)
    study_full = int(f.get("children_study_full") or 0)
    study_half = int(f.get("children_study_half") or 0)
    tp1_submitted = "Y" if f.get("tp1_submitted") else ""
    tp1_date = f.get("tp1_date") or None
    zakat_paid_ytd = float(f.get("zakat_paid_ytd") or 0)
    tp3_submitted = "Y" if f.get("tp3_submitted") else ""
    tp3_date = f.get("tp3_date") or None
    tp3_prior_gross = float(f.get("tp3_prior_gross") or 0)
    tp3_prior_epf_employee = float(f.get("tp3_prior_epf_employee") or 0)
    tp3_prior_pcb = float(f.get("tp3_prior_pcb") or 0)
    db.execute(
        """INSERT INTO tax_profile (
               emp_id, tax_category, children_full_relief, children_half_relief,
               children_study_full, children_study_half,
               tp1_submitted, tp1_date, zakat_paid_ytd,
               tp3_submitted, tp3_date, tp3_prior_gross, tp3_prior_epf_employee, tp3_prior_pcb
           ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)
           ON CONFLICT(emp_id) DO UPDATE SET
             tax_category=excluded.tax_category,
             children_full_relief=excluded.children_full_relief,
             children_half_relief=excluded.children_half_relief,
             children_study_full=excluded.children_study_full,
             children_study_half=excluded.children_study_half,
             tp1_submitted=excluded.tp1_submitted, tp1_date=excluded.tp1_date,
             zakat_paid_ytd=excluded.zakat_paid_ytd,
             tp3_submitted=excluded.tp3_submitted, tp3_date=excluded.tp3_date,
             tp3_prior_gross=excluded.tp3_prior_gross,
             tp3_prior_epf_employee=excluded.tp3_prior_epf_employee,
             tp3_prior_pcb=excluded.tp3_prior_pcb""",
        (emp_id, tax_category, children_full, children_half, study_full, study_half,
         tp1_submitted, tp1_date, zakat_paid_ytd,
         tp3_submitted, tp3_date, tp3_prior_gross, tp3_prior_epf_employee, tp3_prior_pcb),
    )
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


@app.route("/employees/<emp_id>/extend-probation", methods=["POST"])
def extend_probation(emp_id):
    db = get_db()
    emp = db.execute("SELECT probation_end_date FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404
    new_end_date = request.form.get("new_end_date")
    reason = request.form.get("reason") or None
    if not new_end_date:
        return redirect(url_for("edit_employee", emp_id=emp_id))
    db.execute(
        """INSERT INTO probation_extensions (emp_id, previous_end_date, new_end_date, reason, extended_at)
           VALUES (?,?,?,?,?)""",
        (emp_id, emp["probation_end_date"] or "(not set)", new_end_date, reason,
         datetime.datetime.now().isoformat(timespec="seconds")),
    )
    db.execute("UPDATE employees SET probation_end_date=? WHERE emp_id=?", (new_end_date, emp_id))
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


_MONTH_WORDS = {1: "one", 2: "two", 3: "three", 4: "four", 5: "five", 6: "six", 7: "seven", 8: "eight",
                9: "nine", 10: "ten", 11: "eleven", 12: "twelve"}
EXTENSION_LETTER_DEFAULT_REASON = "your work performance has not yet met the satisfaction of the company"


def _extension_letter_context(db, emp_id):
    """Everything the Letter of Probation Extension needs (page and Word file share this, so they always say the
    same). Returns (context, None) or (None, (message, status))."""
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return None, ("Employee not found", 404)
    ext_id = request.args.get("ext_id", type=int)
    if ext_id:
        ext = db.execute("SELECT * FROM probation_extensions WHERE id=? AND emp_id=? AND COALESCE(reason,'')!='Initial'",
                         (ext_id, emp_id)).fetchone()
    else:   # the 'Initial' row is only the first probation end date being recorded, not an extension
        ext = db.execute("""SELECT * FROM probation_extensions WHERE emp_id=? AND COALESCE(reason,'')!='Initial'
                            ORDER BY extended_at DESC, id DESC LIMIT 1""", (emp_id,)).fetchone()
    if ext is None:
        return None, ("No probation extension is recorded for this employee yet - use Extend Probation on the "
                      "employee page first.", 404)

    def as_date(text):
        try:
            return datetime.date.fromisoformat(text)
        except (TypeError, ValueError):
            return None

    def long_date(d):
        return f"{d.day} {d.strftime('%B %Y')}"

    # "Was due to end on" can be changed on the page (e.g. the very first probation end date when the extension
    # was recorded in two steps); the number of months is then worked out from it unless typed in.
    prev_end = as_date(request.args.get("prev_end")) or as_date(ext["previous_end_date"])
    new_end = as_date(ext["new_end_date"])
    months_typed = request.args.get("months", type=int)
    months = months_typed
    if months is None and prev_end and new_end and new_end > prev_end:
        months = max(1, round((new_end - prev_end).days / 30.44))
    letter_date = as_date(request.args.get("letter_date")) or datetime.date.today()
    reason_text = (request.args.get("reason_text") or "").strip() or EXTENSION_LETTER_DEFAULT_REASON
    first = "This letter is to formally notify you that your probationary period"
    if prev_end:
        first += f", which was due to end on {long_date(prev_end)},"
    first += " has been extended"
    first_parts = [(first, False)]
    if months:
        first_parts += [(" by an additional ", False),
                        (f"{_MONTH_WORDS.get(months, months)} ({months}) month{'s' if months != 1 else ''}", True)]
    first_parts += [(". Your new probation end date will be ", False),
                    (long_date(new_end) if new_end else ext["new_end_date"], True), (".", False)]
    body = [
        first_parts,
        [(f"This extension is given because {reason_text}. During this extension, you are required to improve your "
          "work performance to the standard expected of your position.", False)],
        [("The purpose of this extension is to provide you with the opportunity to demonstrate consistent improvement "
          "in your work performance. Please be advised that a failure to meet the required standards may result in "
          "the termination of your employment.", False)],
        [("We hope to see the necessary improvements so that we may move forward with your permanent appointment.", False)],
        [("Please sign below to acknowledge that you have received and understood this extension.", False)],
    ]
    return {
        "emp": emp, "ext": ext, "prev_end": prev_end, "months": months, "months_typed": months_typed,
        "letter_date": letter_date, "reason_text": reason_text, "body": body, "date_text": long_date(letter_date),
        "full_name": (emp["full_name"] or "").title(),
        "salutation": (request.args.get("salutation") or "").strip() or "Dear Sir/Madam,",
        "signer": (request.args.get("signer") or "").strip() or "Kee Kam Dick",
        "signer_title": (request.args["signer_title"].strip() if "signer_title" in request.args else "Senior Advisor"),
    }, None


@app.route("/probation-extension-letter/<emp_id>")
def probation_extension_letter(emp_id):
    """Printable Letter of Probation Extension for one recorded extension (the latest unless ?ext_id= is given).
    The wording that differs per person (months, reason, salutation, signer, date) can be changed on the page."""
    ctx, error = _extension_letter_context(get_db(), emp_id)
    if error:
        return error
    return render_template("probation_extension_letter.html", **ctx)


def _extension_letter_docx(ctx):
    """The same letter as a Word file (A4, company letterhead picture on top)."""
    import docx
    from docx.enum.text import WD_BREAK
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt

    d = docx.Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin, sec.bottom_margin = Cm(1.5), Cm(1.5)
    normal = d.styles["Normal"]
    normal.font.name, normal.font.size = "Arial", Pt(10)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(8)

    def para(parts, after=None, before=None, align=None):
        p = d.add_paragraph()
        for text, bold in ([(parts, False)] if isinstance(parts, str) else parts):
            run = p.add_run(text)
            run.bold = bool(bold)
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        if before is not None:
            p.paragraph_format.space_before = Pt(before)
        return p

    def border(p, side):
        pPr = p._p.get_or_add_pPr()
        borders = OxmlElement("w:pBdr")
        edge = OxmlElement(f"w:{side}")
        for k, v in (("val", "single"), ("sz", "6"), ("space", "1"), ("color", "444444")):
            edge.set(qn(f"w:{k}"), v)
        borders.append(edge)
        pPr.append(borders)

    d.add_picture(os.path.join(os.path.dirname(os.path.abspath(__file__)), "letter_templates", "letterhead.png"),
                  width=Cm(16.6))
    d.paragraphs[0].paragraph_format.space_after = Pt(14)
    para([("Date: ", True), (ctx["date_text"], False)])
    para([("To: ", True), (ctx["full_name"], False)])
    para([("From: ", True), ("Tianma Precision Sdn Bhd", False)], after=14)
    para(ctx["salutation"])
    p = para("Subject: Extension of Probationary Period", after=10)
    p.runs[0].bold = True
    p.runs[0].underline = True
    for parts in ctx["body"]:
        para(parts)
    para("Best regards,", after=0)
    para("Tianma Precision Sdn Bhd", after=0)
    sign = para("", before=44, after=2)
    border(sign, "bottom")
    sign.paragraph_format.right_indent = Cm(8)
    para(ctx["signer"], after=0)
    if ctx["signer_title"]:
        para(ctx["signer_title"], after=0)
    rule = para("", before=14, after=8)
    border(rule, "bottom")
    p = para("Acknowledgment of Receipt:")
    p.runs[0].bold = True
    para(f"I, {ctx['full_name']}, acknowledge receipt of this letter and understand the terms of my probation extension.")
    p = para("Signature", after=0)
    p.runs[0].bold = True
    line = para("", before=34, after=2)
    border(line, "bottom")
    line.paragraph_format.right_indent = Cm(8)
    para(ctx["full_name"], after=0)
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


@app.route("/probation-extension-letter/<emp_id>/word")
def probation_extension_letter_word(emp_id):
    """The Letter of Probation Extension as a Word file, with whatever is currently typed in the page's top bar."""
    ctx, error = _extension_letter_context(get_db(), emp_id)
    if error:
        return error
    short = re.split(r"\s+(?:BIN|BINTI|BT|B\.|A/L|A/P|ANAK)\s+", ctx["emp"]["full_name"] or emp_id, flags=re.I)[0]
    short = re.sub(r"[^A-Za-z ]+", "", short).strip().title().replace(" ", "_") or emp_id
    return send_file(io.BytesIO(_extension_letter_docx(ctx)), as_attachment=True,
                     download_name=f"Probation_Extension_Letter_{emp_id}_{short}.docx",
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


@app.route("/employees/<emp_id>/probation-extensions/<int:ext_id>/delete", methods=["POST"])
def delete_probation_extension(emp_id, ext_id):
    db = get_db()
    db.execute("DELETE FROM probation_extensions WHERE id=? AND emp_id=?", (ext_id, emp_id))
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


@app.route("/employees/<emp_id>/update-salary", methods=["POST"])
def update_salary(emp_id):
    db = get_db()
    emp = db.execute("SELECT basic_salary FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404
    effective_date = request.form.get("effective_date")
    reason = request.form.get("reason") or None
    new_salary_raw = request.form.get("new_salary")
    if not effective_date or not reason or not new_salary_raw:
        return redirect(url_for("edit_employee", emp_id=emp_id))
    old_salary = emp["basic_salary"]
    new_salary = float(new_salary_raw)
    db.execute(
        """INSERT INTO salary_history (emp_id, effective_date, old_salary, new_salary, increment, reason, recorded_at)
           VALUES (?,?,?,?,?,?,?)""",
        (emp_id, effective_date, old_salary, new_salary, new_salary - old_salary, reason,
         datetime.datetime.now().isoformat(timespec="seconds")),
    )
    db.execute("UPDATE employees SET basic_salary=? WHERE emp_id=?", (new_salary, emp_id))
    if reason == "Confirmation":
        # A salary update logged with Reason=Confirmation also settles the
        # Confirmation Date/Salary fields the Confirmation Letter reads from -
        # one action instead of filling in the same numbers twice.
        db.execute(
            "UPDATE employees SET confirmation_date=?, confirmed_new_salary=? WHERE emp_id=?",
            (effective_date, new_salary, emp_id),
        )
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


def _resync_basic_salary_from_history(db, emp_id):
    """Keeps employees.basic_salary matching whichever salary_history row is
    most recent (by recorded_at), after that history log is corrected or a
    row is removed - so editing/deleting a record doesn't leave Basic
    Salary pointing at a value that's no longer in the log."""
    latest = db.execute(
        "SELECT new_salary FROM salary_history WHERE emp_id=? ORDER BY recorded_at DESC LIMIT 1",
        (emp_id,),
    ).fetchone()
    if latest is not None:
        db.execute("UPDATE employees SET basic_salary=? WHERE emp_id=?", (latest["new_salary"], emp_id))


@app.route("/employees/<emp_id>/salary-history/<int:hist_id>/update", methods=["POST"])
def update_salary_history(emp_id, hist_id):
    db = get_db()
    row = db.execute(
        "SELECT * FROM salary_history WHERE id=? AND emp_id=?", (hist_id, emp_id)
    ).fetchone()
    if row is None:
        return "Salary history record not found", 404
    effective_date = request.form.get("effective_date")
    reason = request.form.get("reason") or None
    new_salary_raw = request.form.get("new_salary")
    old_salary_raw = request.form.get("old_salary")
    if not effective_date or not reason or not new_salary_raw or not old_salary_raw:
        return redirect(url_for("edit_employee", emp_id=emp_id))
    new_salary = float(new_salary_raw)
    old_salary = float(old_salary_raw)
    db.execute(
        """UPDATE salary_history SET effective_date=?, old_salary=?, new_salary=?, increment=?, reason=?
           WHERE id=?""",
        (effective_date, old_salary, new_salary, new_salary - old_salary, reason, hist_id),
    )
    _resync_basic_salary_from_history(db, emp_id)
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


@app.route("/employees/<emp_id>/salary-history/<int:hist_id>/delete", methods=["POST"])
def delete_salary_history(emp_id, hist_id):
    db = get_db()
    db.execute("DELETE FROM salary_history WHERE id=? AND emp_id=?", (hist_id, emp_id))
    _resync_basic_salary_from_history(db, emp_id)
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


# ---------------- Company Payments Log (for-record-only, no payroll impact) ----------------

@app.route("/employees/<emp_id>/company-payments/add", methods=["POST"])
def add_company_payment(emp_id):
    db = get_db()
    payment_date = request.form.get("payment_date")
    reason = (request.form.get("reason") or "").strip()
    amount_raw = request.form.get("amount")
    status = request.form.get("status") or "Approved"
    if not payment_date or not reason or not amount_raw:
        return redirect(url_for("edit_employee", emp_id=emp_id))
    db.execute(
        """INSERT INTO company_payments (emp_id, payment_date, reason, amount, status, recorded_at)
           VALUES (?,?,?,?,?,?)""",
        (emp_id, payment_date, reason, float(amount_raw), status,
         datetime.datetime.now().isoformat(timespec="seconds")),
    )
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


@app.route("/employees/<emp_id>/company-payments/<int:payment_id>/update", methods=["POST"])
def update_company_payment(emp_id, payment_id):
    db = get_db()
    payment_date = request.form.get("payment_date")
    reason = (request.form.get("reason") or "").strip()
    amount_raw = request.form.get("amount")
    status = request.form.get("status") or "Approved"
    if not payment_date or not reason or not amount_raw:
        return redirect(url_for("edit_employee", emp_id=emp_id))
    db.execute(
        "UPDATE company_payments SET payment_date=?, reason=?, amount=?, status=? WHERE id=? AND emp_id=?",
        (payment_date, reason, float(amount_raw), status, payment_id, emp_id),
    )
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


@app.route("/employees/<emp_id>/company-payments/<int:payment_id>/delete", methods=["POST"])
def delete_company_payment(emp_id, payment_id):
    db = get_db()
    db.execute("DELETE FROM company_payments WHERE id=? AND emp_id=?", (payment_id, emp_id))
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


def _save_al_adjustment_docs(db, emp_id, adj_id):
    """Stores any files posted as 'supporting_doc' against an AL Adjustment Log row (e.g. the
    approved replacement-day form or the notice for working a rest day / public holiday)."""
    for f in request.files.getlist("supporting_doc"):
        if not f.filename:
            continue
        original_name = secure_filename(f.filename)
        ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
        if ext not in ALLOWED_DOC_EXTENSIONS:
            continue
        emp_dir = os.path.join(UPLOAD_DIR, emp_id)
        os.makedirs(emp_dir, exist_ok=True)
        stored_name = f"{uuid.uuid4().hex}_{original_name}"
        f.save(os.path.join(emp_dir, stored_name))
        db.execute(
            """INSERT INTO al_adjustment_documents (adjustment_id, original_name, stored_name, uploaded_at)
               VALUES (?,?,?,?)""",
            (adj_id, original_name, stored_name, datetime.datetime.now().isoformat(timespec="seconds")),
        )


@app.route("/employees/<emp_id>/al-adjustments/<int:adj_id>/document/add", methods=["POST"])
def add_al_adjustment_document(emp_id, adj_id):
    db = get_db()
    if db.execute("SELECT 1 FROM al_adjustments WHERE id=? AND emp_id=?", (adj_id, emp_id)).fetchone():
        _save_al_adjustment_docs(db, emp_id, adj_id)
        db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#al-adjustment-log")


@app.route("/al-adjustment-documents/<int:doc_id>")
def al_adjustment_document(doc_id):
    db = get_db()
    doc = db.execute(
        """SELECT d.*, a.emp_id FROM al_adjustment_documents d
           JOIN al_adjustments a ON a.id = d.adjustment_id WHERE d.id=?""", (doc_id,),
    ).fetchone()
    if doc is None:
        abort(404)
    return send_from_directory(os.path.join(UPLOAD_DIR, doc["emp_id"]), doc["stored_name"],
                               as_attachment=False, download_name=doc["original_name"])


@app.route("/al-adjustment-documents/<int:doc_id>/delete", methods=["POST"])
def delete_al_adjustment_document(doc_id):
    db = get_db()
    doc = db.execute(
        """SELECT d.*, a.emp_id FROM al_adjustment_documents d
           JOIN al_adjustments a ON a.id = d.adjustment_id WHERE d.id=?""", (doc_id,),
    ).fetchone()
    if doc is None:
        abort(404)
    db.execute("DELETE FROM al_adjustment_documents WHERE id=?", (doc_id,))
    db.commit()
    try:
        os.remove(os.path.join(UPLOAD_DIR, doc["emp_id"], doc["stored_name"]))
    except OSError:
        pass
    return redirect(url_for("edit_employee", emp_id=doc["emp_id"]) + "#al-adjustment-log")


@app.route("/employees/<emp_id>/al-adjustments/add", methods=["POST"])
def add_al_adjustment(emp_id):
    """Records a specific date as the reason for an AL credit (e.g. a
    replacement day for working a rest day/public holiday) - adding a
    row here also adds the same number of days onto
    employees.al_adjustment_days (separate from al_bf_days, the true
    year-end brought-forward number keyed in directly) so the AL balance
    shown everywhere else updates immediately, without those other pages
    needing to know about this table at all."""
    db = get_db()
    adj_date = request.form.get("adj_date")
    days_raw = request.form.get("days")
    reason = (request.form.get("reason") or "").strip()
    if not adj_date or not days_raw:
        return redirect(url_for("edit_employee", emp_id=emp_id))
    days = float(days_raw)
    cur = db.execute(
        """INSERT INTO al_adjustments (emp_id, adj_date, days, reason, created_at, created_by)
           VALUES (?,?,?,?,?,?)""",
        (emp_id, adj_date, days, reason, datetime.datetime.now().isoformat(timespec="seconds"),
         session.get("hr_username")),
    )
    _save_al_adjustment_docs(db, emp_id, cur.lastrowid)
    db.execute(
        "UPDATE employees SET al_adjustment_days = COALESCE(al_adjustment_days,0) + ? WHERE emp_id=?", (days, emp_id),
    )
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#al-adjustment-log")


@app.route("/employees/<emp_id>/al-adjustments/<int:adj_id>/update", methods=["POST"])
def update_al_adjustment(emp_id, adj_id):
    """Edits an existing AL Adjustment Log entry in place - removes the
    old days value from employees.al_adjustment_days and adds back the
    new one, so a correction (wrong date, wrong day count, typo in
    reason) doesn't require deleting and re-adding."""
    db = get_db()
    row = db.execute(
        "SELECT days FROM al_adjustments WHERE id=? AND emp_id=?", (adj_id, emp_id)
    ).fetchone()
    if row is None:
        return redirect(url_for("edit_employee", emp_id=emp_id))
    adj_date = request.form.get("adj_date")
    days_raw = request.form.get("days")
    reason = (request.form.get("reason") or "").strip()
    if not adj_date or not days_raw:
        return redirect(url_for("edit_employee", emp_id=emp_id))
    new_days = float(days_raw)
    db.execute(
        "UPDATE al_adjustments SET adj_date=?, days=?, reason=? WHERE id=? AND emp_id=?",
        (adj_date, new_days, reason, adj_id, emp_id),
    )
    db.execute(
        "UPDATE employees SET al_adjustment_days = COALESCE(al_adjustment_days,0) - ? + ? WHERE emp_id=?",
        (row["days"], new_days, emp_id),
    )
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


@app.route("/employees/<emp_id>/al-adjustments/<int:adj_id>/delete", methods=["POST"])
def delete_al_adjustment(emp_id, adj_id):
    db = get_db()
    row = db.execute(
        "SELECT days FROM al_adjustments WHERE id=? AND emp_id=?", (adj_id, emp_id)
    ).fetchone()
    if row is None:
        return redirect(url_for("edit_employee", emp_id=emp_id))
    for d in db.execute("SELECT stored_name FROM al_adjustment_documents WHERE adjustment_id=?", (adj_id,)).fetchall():
        try:
            os.remove(os.path.join(UPLOAD_DIR, emp_id, d["stored_name"]))
        except OSError:
            pass
    db.execute("DELETE FROM al_adjustment_documents WHERE adjustment_id=?", (adj_id,))
    db.execute("DELETE FROM al_adjustments WHERE id=? AND emp_id=?", (adj_id, emp_id))
    db.execute(
        "UPDATE employees SET al_adjustment_days = COALESCE(al_adjustment_days,0) - ? WHERE emp_id=?", (row["days"], emp_id),
    )
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


# ---------------- Overseas Assignment Log ----------------
# The Long-Service Appreciation policy's 6/9/12-month milestones run from
# an assignment's own start_date, not Date Joined - see overseas_assignments'
# comment in hr_migrate_schema.

def _months_elapsed(start_date, end_date):
    """Whole calendar months between two ISO dates (e.g. 2026-01-15 to
    2026-07-14 is 5 months, not 6, since the 15th hasn't come round again) -
    matches how the policy's "6/9/12 months" reads, rather than a fixed
    182/273/365-day count."""
    start = datetime.date.fromisoformat(start_date)
    end = datetime.date.fromisoformat(end_date)
    months = (end.year - start.year) * 12 + (end.month - start.month)
    if end.day < start.day:
        months -= 1
    return max(months, 0)


LONG_SERVICE_MILESTONES = [(12, 2400), (9, 1700), (6, 1200)]


def _long_service_milestone(months):
    """Highest Long-Service Appreciation milestone reached, as (months,
    RM amount), or None if under 6 months. Checked highest-first so
    someone past 12 months doesn't also re-show the 6/9-month rows."""
    for milestone_months, amount in LONG_SERVICE_MILESTONES:
        if months >= milestone_months:
            return milestone_months, amount
    return None


@app.route("/employees/<emp_id>/overseas-assignments/add", methods=["POST"])
def add_overseas_assignment(emp_id):
    db = get_db()
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return "Employee not found", 404
    base = request.form.get("base", "")
    start_date = request.form.get("start_date", "")
    end_date = request.form.get("end_date") or None
    notes = (request.form.get("notes") or "").strip() or None
    if base in BASE_OPTIONS and start_date:
        db.execute(
            """INSERT INTO overseas_assignments (emp_id, base, start_date, end_date, notes, created_at, created_by)
               VALUES (?,?,?,?,?,?,?)""",
            (emp_id, base, start_date, end_date, notes,
             datetime.datetime.now().isoformat(timespec="seconds"), session.get("hr_username")),
        )
        db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#overseas-assignment-log")


@app.route("/employees/<emp_id>/overseas-assignments/<int:assignment_id>/update", methods=["POST"])
def update_overseas_assignment(emp_id, assignment_id):
    db = get_db()
    base = request.form.get("base", "")
    start_date = request.form.get("start_date", "")
    end_date = request.form.get("end_date") or None
    notes = (request.form.get("notes") or "").strip() or None
    if base in BASE_OPTIONS and start_date:
        db.execute(
            """UPDATE overseas_assignments SET base=?, start_date=?, end_date=?, notes=?
               WHERE id=? AND emp_id=?""",
            (base, start_date, end_date, notes, assignment_id, emp_id),
        )
        db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#overseas-assignment-log")


@app.route("/employees/<emp_id>/overseas-assignments/<int:assignment_id>/delete", methods=["POST"])
def delete_overseas_assignment(emp_id, assignment_id):
    db = get_db()
    db.execute("DELETE FROM overseas_assignments WHERE id=? AND emp_id=?", (assignment_id, emp_id))
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#overseas-assignment-log")


@app.route("/employees/<emp_id>/allowance-history/add", methods=["POST"])
def add_allowance_history(emp_id):
    db = get_db()
    allowance = request.form.get("allowance", "")
    valid_from = request.form.get("valid_from", "")
    valid_to = request.form.get("valid_to") or None
    try:
        amount = float(request.form.get("amount", ""))
    except ValueError:
        amount = None
    if allowance in ALLOWANCE_HISTORY_LABELS and amount is not None and valid_from \
            and db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone():
        db.execute(
            """INSERT INTO allowance_history (emp_id, allowance, amount, valid_from, valid_to, recorded_by, recorded_at)
               VALUES (?,?,?,?,?,?,?)""",
            (emp_id, allowance, amount, valid_from, valid_to, session.get("hr_username"),
             datetime.datetime.now().isoformat(timespec="seconds")))
        db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#allowance-history")


@app.route("/employees/<emp_id>/allowance-history/<int:row_id>/update", methods=["POST"])
def update_allowance_history(emp_id, row_id):
    db = get_db()
    valid_from = request.form.get("valid_from", "")
    valid_to = request.form.get("valid_to") or None
    try:
        amount = float(request.form.get("amount", ""))
    except ValueError:
        amount = None
    if amount is not None and valid_from:
        db.execute("UPDATE allowance_history SET amount=?, valid_from=?, valid_to=? WHERE id=? AND emp_id=?",
                   (amount, valid_from, valid_to, row_id, emp_id))
        db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#allowance-history")


@app.route("/employees/<emp_id>/allowance-history/<int:row_id>/delete", methods=["POST"])
def delete_allowance_history(emp_id, row_id):
    db = get_db()
    db.execute("DELETE FROM allowance_history WHERE id=? AND emp_id=?", (row_id, emp_id))
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#allowance-history")


# ---------------- Performance Evaluation Log ----------------

@app.route("/employees/<emp_id>/performance-evaluations/add", methods=["POST"])
def add_performance_evaluation(emp_id):
    db = get_db()
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return "Employee not found", 404
    eval_date = request.form.get("eval_date", "")
    mark = (request.form.get("mark") or "").strip() or None
    notes = (request.form.get("notes") or "").strip() or None
    if not eval_date:
        return redirect(url_for("edit_employee", emp_id=emp_id) + "#performance-evaluation-log")
    original_name = stored_name = None
    file = request.files.get("file")
    if file is not None and file.filename != "":
        candidate_name = secure_filename(file.filename)
        ext = candidate_name.rsplit(".", 1)[-1].lower() if "." in candidate_name else ""
        if ext not in ALLOWED_DOC_EXTENSIONS:
            return "File type not allowed. Use PDF, Word, or an image (JPG/PNG).", 400
        emp_dir = os.path.join(UPLOAD_DIR, emp_id)
        os.makedirs(emp_dir, exist_ok=True)
        stored_name = f"{uuid.uuid4().hex}_{candidate_name}"
        file.save(os.path.join(emp_dir, stored_name))
        original_name = candidate_name
    db.execute(
        """INSERT INTO performance_evaluations (emp_id, eval_date, mark, notes, original_name, stored_name,
               uploaded_at, uploaded_by) VALUES (?,?,?,?,?,?,?,?)""",
        (emp_id, eval_date, mark, notes, original_name, stored_name,
         datetime.datetime.now().isoformat(timespec="seconds"), session.get("hr_username")),
    )
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#performance-evaluation-log")


@app.route("/employees/<emp_id>/performance-evaluations/<int:eval_id>/download")
def download_performance_evaluation(emp_id, eval_id):
    db = get_db()
    row = db.execute(
        "SELECT * FROM performance_evaluations WHERE id=? AND emp_id=?", (eval_id, emp_id)
    ).fetchone()
    if row is None or not row["stored_name"]:
        return "File not found", 404
    return send_from_directory(
        os.path.join(UPLOAD_DIR, emp_id), row["stored_name"],
        as_attachment=True, download_name=row["original_name"],
    )


@app.route("/employees/<emp_id>/performance-evaluations/<int:eval_id>/delete", methods=["POST"])
def delete_performance_evaluation(emp_id, eval_id):
    db = get_db()
    db.execute("DELETE FROM performance_evaluations WHERE id=? AND emp_id=?", (eval_id, emp_id))
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#performance-evaluation-log")


# ---------------- Working Schedule History ----------------

SCHEDULE_ERRORS = {
    "time": "Start and End Time must both be filled in, and End must be later than Start.",
    "date": "Effective From date is required.",
    "base": "Choose a Base.",
}


def _parse_schedule_form(f):
    """(start, end, effective_date, reason, error_code) from the schedule
    forms. error_code is a key of SCHEDULE_ERRORS, or None if valid."""
    start = (f.get("standard_start") or "").strip()
    end = (f.get("standard_end") or "").strip()
    effective_date = (f.get("effective_date") or "").strip()
    reason = (f.get("reason") or "").strip() or None
    start_min, end_min = _hhmm_to_minutes(start), _hhmm_to_minutes(end)
    if start_min is None or end_min is None or end_min <= start_min:
        return start, end, effective_date, reason, "time"
    try:
        datetime.date.fromisoformat(effective_date)
    except ValueError:
        return start, end, effective_date, reason, "date"
    return start, end, effective_date, reason, None


@app.route("/work-schedules")
def work_schedules():
    """All staff's Normal Start/End Time in one place: today's hours by
    base, a form to change a whole base from a given date, and the full
    dated history of every change ever logged."""
    db = get_db()
    base_filter = request.args.get("base", "")
    if base_filter not in BASE_OPTIONS:
        base_filter = ""
    employees = db.execute(
        """SELECT emp_id, base, standard_start, standard_end FROM employees
           WHERE status='Active' ORDER BY base, emp_id"""
    ).fetchall()
    summary = {}
    for e in employees:
        key = (e["base"] or "-", e["standard_start"] or "-", e["standard_end"] or "-")
        summary.setdefault(key, []).append(e["emp_id"])
    base_counts = {b: sum(1 for e in employees if e["base"] == b) for b in BASE_OPTIONS}
    done = request.args.get("done", "")
    return render_template(
        "work_schedules.html", summary=sorted(summary.items()), base_options=BASE_OPTIONS,
        base_counts=base_counts, base_filter=base_filter,
        log=_schedule_log_rows(db, base=base_filter or None),
        done=int(done) if done.isdigit() else None,
        done_base=request.args.get("done_base") if request.args.get("done_base") in BASE_OPTIONS else None,
        error=SCHEDULE_ERRORS.get(request.args.get("err")),
        today_iso=datetime.datetime.now(MYT).date().isoformat(),
    )


@app.route("/work-schedules/apply", methods=["POST"])
def work_schedules_apply():
    """Logs the same new Normal Start/End Time, from an effective date, for
    every active employee of one base."""
    db = get_db()
    base = request.form.get("base", "")
    start, end, effective_date, reason, error = _parse_schedule_form(request.form)
    if base not in BASE_OPTIONS:
        error = "base"
    if error:
        return redirect(url_for("work_schedules", err=error))
    employees = db.execute(
        """SELECT emp_id FROM employees WHERE base=? AND status='Active'
           AND (last_working_day IS NULL OR last_working_day = '' OR last_working_day >= ?)
           ORDER BY emp_id""",
        (base, effective_date),
    ).fetchall()
    for e in employees:
        _record_schedule_change(db, e["emp_id"], effective_date, start, end, reason)
    db.commit()
    return redirect(url_for("work_schedules", done=len(employees), done_base=base))


@app.route("/employees/<emp_id>/work-schedule/add", methods=["POST"])
def add_work_schedule(emp_id):
    db = get_db()
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return "Employee not found", 404
    start, end, effective_date, reason, error = _parse_schedule_form(request.form)
    if not error:
        _record_schedule_change(db, emp_id, effective_date, start, end, reason)
        db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id, schedule_err=error) + "#work-schedule-log")


@app.route("/employees/<emp_id>/work-schedule/<int:schedule_id>/delete", methods=["POST"])
def delete_work_schedule(emp_id, schedule_id):
    """Only a change that hasn't taken effect yet can be deleted - once a
    date has passed it's history, and the days since were judged by it."""
    db = get_db()
    today_iso = datetime.datetime.now(MYT).date().isoformat()
    db.execute(
        "DELETE FROM work_schedule_history WHERE id=? AND emp_id=? AND effective_date > ?",
        (schedule_id, emp_id, today_iso),
    )
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#work-schedule-log")


# ---------------- Employee Photo ----------------

@app.route("/employees/<emp_id>/photo/upload", methods=["POST"])
def upload_photo(emp_id):
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404

    file = request.files.get("photo")
    if file is None or file.filename == "":
        return redirect(url_for("edit_employee", emp_id=emp_id))

    original_name = secure_filename(file.filename)
    ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
    if ext not in ALLOWED_PHOTO_EXTENSIONS:
        return "File type not allowed. Use JPG or PNG.", 400

    emp_dir = os.path.join(UPLOAD_DIR, emp_id)
    os.makedirs(emp_dir, exist_ok=True)

    # Replace any previous photo so we don't accumulate old ones.
    if emp["photo_path"]:
        old_path = os.path.join(emp_dir, emp["photo_path"])
        if os.path.exists(old_path):
            os.remove(old_path)

    stored_name = f"photo_{uuid.uuid4().hex}.{ext}"
    file.save(os.path.join(emp_dir, stored_name))
    db.execute("UPDATE employees SET photo_path=? WHERE emp_id=?", (stored_name, emp_id))
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


def _recruitment_photo_path(db, emp):
    """File path of this employee's passport-size photo in Recruitment (matched by IC): the photo on the application
    form first, else the one the candidate uploaded on the documents page. None if there isn't one."""
    for aid in _recruitment_app_ids_for(db, emp):
        a = db.execute("SELECT photo_stored_name FROM job_applications WHERE id=?", (aid,)).fetchone()
        cands = []
        if a and a["photo_stored_name"]:
            cands.append(os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(aid), a["photo_stored_name"]))
        for d in db.execute("SELECT stored_name FROM job_application_documents WHERE application_id=? AND doc_type=? ORDER BY id DESC",
                            (aid, "Passport-size photo")).fetchall():
            cands.append(os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(aid), d["stored_name"]))
        for path in cands:
            if os.path.exists(path) and path.rsplit(".", 1)[-1].lower() in ALLOWED_PHOTO_EXTENSIONS:
                return path
    return None


def _set_employee_photo_from_recruitment(db, emp_id, only_if_missing=True):
    """Copies the candidate's passport-size photo into the employee's profile photo. Returns True if it was set."""
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None or (only_if_missing and emp["photo_path"]):
        return False
    src = _recruitment_photo_path(db, emp)
    if not src:
        return False
    emp_dir = os.path.join(UPLOAD_DIR, emp_id)
    os.makedirs(emp_dir, exist_ok=True)
    if emp["photo_path"]:
        old = os.path.join(emp_dir, emp["photo_path"])
        if os.path.exists(old):
            os.remove(old)
    stored = f"photo_{uuid.uuid4().hex}.{src.rsplit('.', 1)[-1].lower()}"
    shutil.copy2(src, os.path.join(emp_dir, stored))
    db.execute("UPDATE employees SET photo_path=? WHERE emp_id=?", (stored, emp_id))
    return True


@app.route("/employees/<emp_id>/photo/from-recruitment", methods=["POST"])
def photo_from_recruitment(emp_id):
    """Uses the passport-size photo from the candidate's Recruitment record as this employee's profile photo."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        abort(404)
    _set_employee_photo_from_recruitment(db, emp_id, only_if_missing=False)
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


@app.route("/employees/<emp_id>/photo")
def employee_photo(emp_id):
    db = get_db()
    emp = db.execute("SELECT photo_path FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None or not emp["photo_path"]:
        abort(404)
    return send_from_directory(os.path.join(UPLOAD_DIR, emp_id), emp["photo_path"])


# ---------------- Employee Documents ----------------
# Letter of Employment, Confirmation Letter, Resignation Letter, e-Stamping
# Certificate, etc. - uploaded file kept per employee. Files live under
# uploads/<emp_id>/<uuid>_<original filename>; the DB row just indexes them.

@app.route("/employees/<emp_id>/documents/upload", methods=["POST"])
def upload_document(emp_id):
    db = get_db()
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return "Employee not found", 404

    doc_type = request.form.get("doc_type") or "Other"
    notes = request.form.get("notes") or None
    file = request.files.get("file")
    if file is None or file.filename == "":
        return redirect(url_for("edit_employee", emp_id=emp_id))

    original_name = secure_filename(file.filename)
    ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
    if ext not in ALLOWED_DOC_EXTENSIONS:
        return "File type not allowed. Use PDF, Word, or an image (JPG/PNG).", 400

    emp_dir = os.path.join(UPLOAD_DIR, emp_id)
    os.makedirs(emp_dir, exist_ok=True)
    stored_name = f"{uuid.uuid4().hex}_{original_name}"
    file.save(os.path.join(emp_dir, stored_name))

    db.execute(
        """INSERT INTO employee_documents (emp_id, doc_type, original_name, stored_name, notes, uploaded_at)
           VALUES (?,?,?,?,?,?)""",
        (emp_id, doc_type, original_name, stored_name, notes,
         datetime.datetime.now().isoformat(timespec="seconds")),
    )
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


@app.route("/employees/<emp_id>/documents/<int:doc_id>/download")
def download_document(emp_id, doc_id):
    db = get_db()
    doc = db.execute(
        "SELECT * FROM employee_documents WHERE id=? AND emp_id=?", (doc_id, emp_id)
    ).fetchone()
    if doc is None:
        abort(404)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, emp_id), doc["stored_name"],
        as_attachment=True, download_name=doc["original_name"],
    )


@app.route("/employees/<emp_id>/documents/<int:doc_id>/view")
def view_document(emp_id, doc_id):
    # Same file as download, but without as_attachment so the browser renders
    # it inline (PDFs and images) instead of forcing a Save As dialog. File
    # types the browser can't display natively (e.g. .docx) still fall back
    # to a download - that's the browser's own behavior, not ours to change.
    db = get_db()
    doc = db.execute(
        "SELECT * FROM employee_documents WHERE id=? AND emp_id=?", (doc_id, emp_id)
    ).fetchone()
    if doc is None:
        abort(404)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, emp_id), doc["stored_name"],
        as_attachment=False, download_name=doc["original_name"],
    )


@app.route("/employees/<emp_id>/documents/<int:doc_id>/delete", methods=["POST"])
def delete_document(emp_id, doc_id):
    db = get_db()
    doc = db.execute(
        "SELECT * FROM employee_documents WHERE id=? AND emp_id=?", (doc_id, emp_id)
    ).fetchone()
    if doc is not None:
        file_path = os.path.join(UPLOAD_DIR, emp_id, doc["stored_name"])
        if os.path.exists(file_path):
            os.remove(file_path)
        db.execute("DELETE FROM employee_documents WHERE id=?", (doc_id,))
        db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


# ---------------- Attendance ----------------

# Each pattern maps weekday (Monday=0 ... Sunday=6) to how much of a
# working day it counts as. A weekday missing from the map is a day off
# (0). "5.5-day" credits Saturday as a half-day, matching a Mon-Fri full
# day + half-day-every-Saturday schedule (a fixed, calendar-predictable
# rule - unlike an *alternating* Saturday-off schedule, which depends on
# an arrangement the calendar can't know and must stay 'Manual').
WORK_PATTERN_WEEKDAY_WEIGHTS = {
    "5-day (Mon-Fri)": {0: 1, 1: 1, 2: 1, 3: 1, 4: 1},
    "5.5-day (Mon-Fri + half-day Sat)": {0: 1, 1: 1, 2: 1, 3: 1, 4: 1, 5: 0.5},
    "6-day (Mon-Sat)": {0: 1, 1: 1, 2: 1, 3: 1, 4: 1, 5: 1},
}

# Company-wide half-day Saturday knock-off time, for anyone on the
# "5.5-day" pattern - the same for every such employee regardless of
# their own weekday Normal End Time, so this isn't a per-employee field.
HALF_DAY_SATURDAY_END = "13:00"
WORK_PATTERN_SATURDAY_END_OVERRIDE = {
    "5.5-day (Mon-Fri + half-day Sat)": HALF_DAY_SATURDAY_END,
}


def _day_not_yet_applicable(date_iso, date_joined, today_iso):
    """True for a day HR could never have real attendance for - before the
    employee's Date Joined, or still in the future - so those days render
    as plain unhighlighted rows instead of amber "unrecorded", and don't
    get counted in the unrecorded/problem totals. Without this, a brand
    new employee's first month (or just today's not-yet-finished month
    for anyone) shows every pre-join/future day flagged as if HR forgot
    to fill something in, when there was never anything to fill in yet."""
    if date_joined and date_iso < date_joined:
        return True
    return date_iso > today_iso


def _default_day_type_for_pattern(work_pattern, weekday, is_holiday=False):
    """What Daily Attendance should show as the Status default for a day
    with no saved record yet, so a fixed-schedule employee's Sat/Sun don't
    read as WORKED before HR has entered anything. A gazetted public
    holiday (is_holiday=True) always wins first - otherwise an untouched
    holiday defaults to WORKED, and clicking Save Month writes it as a
    real WORKED-with-blank-time row (the same false "problem" pattern as
    the pre-fix Save Month bug, just triggered by a holiday added to the
    calendar after HR had already saved that month, rather than a blank
    weekday). Sunday (weekday 6) is always the statutory REST day,
    regardless of work_pattern - confirmed against every employee's
    actual history this month (K002 included, who's on 'Manual') - so it
    defaults to REST even for 'Manual'/irregular patterns, whose Sat-Fri
    days still can't be predicted (see _calc_working_days_from_pattern)
    and keep defaulting to WORKED."""
    if is_holiday:
        return "PH"
    if weekday == 6:
        return "REST"
    weekday_weights = WORK_PATTERN_WEEKDAY_WEIGHTS.get(work_pattern)
    if weekday_weights is None:
        return "WORKED"
    if weekday not in weekday_weights:
        return "OFF"
    return "WORKED"


def _calc_working_days_from_pattern(db, year, month, work_pattern, base="MY"):
    """Deterministic Working Days in Month and PH count for an employee on a
    fixed weekly schedule - pure calendar math, no guessing - using the
    Public Holidays list, scoped to this employee's own Base (MY/ZJ/CD -
    each site sets its own exact holiday dates, e.g. ZJ and CD's 2026
    Mid-Autumn/National Day arrangements differ by a day; a CD holiday
    should never reduce a ZJ or MY employee's working days, or vice
    versa) as the source of truth. Returns None for 'Manual' (or anything
    not recognized), so the caller falls back to the normal blank/manual
    entry. Alternating/irregular Saturday schedules must stay 'Manual':
    confirmed against a real swipe-card export (Shamsury/S002) that they
    can't be predicted from a calendar alone."""
    weekday_weights = WORK_PATTERN_WEEKDAY_WEIGHTS.get(work_pattern)
    if weekday_weights is None:
        return None

    days_in_month = calendar.monthrange(year, month)[1]
    workdays = {
        datetime.date(year, month, day): weekday_weights[datetime.date(year, month, day).weekday()]
        for day in range(1, days_in_month + 1)
        if datetime.date(year, month, day).weekday() in weekday_weights
    }

    holiday_rows = db.execute(
        "SELECT date FROM public_holidays WHERE date LIKE ? AND state=?",
        (f"{year:04d}-{month:02d}-%", base or "MY"),
    ).fetchall()
    ph_days = 0
    for h in holiday_rows:
        try:
            h_date = datetime.date.fromisoformat(h["date"])
        except ValueError:
            continue
        if h_date in workdays:
            ph_days += workdays.pop(h_date)

    return {"working_days": sum(workdays.values()), "ph_days": ph_days}


@app.route("/attendance/<int:year>/<int:month>", methods=["GET", "POST"])
def attendance(year, month):
    db = get_db()
    if request.method == "POST":
        emp_ids = [r["emp_id"] for r in employed_this_month(db, year, month)]
        fields = ["days_worked", "al_days", "mc_days", "hl_days", "ul_days",
                  "other_paid_leave", "ph_days", "off_days", "rest_days",
                  "absent_days", "working_days_in_month",
                  "ot_hours_1_5", "ot_hours_2_0", "ot_hours_3_0",
                  "meal_eligible_days", "cewi_eligible_days"]
        locked_skipped = 0
        for emp_id in emp_ids:
            if _payroll_locked(db, emp_id, year, month):
                locked_skipped += 1  # finalized: its attendance can't be changed
                continue
            values = [float(request.form.get(f"{f}__{emp_id}", 0) or 0) for f in fields]
            db.execute(
                f"""INSERT INTO attendance_monthly (emp_id, year, month, {", ".join(fields)})
                    VALUES (?,?,?,{",".join(["?"] * len(fields))})
                    ON CONFLICT(emp_id, year, month) DO UPDATE SET
                    {", ".join(f"{f}=excluded.{f}" for f in fields)}""",
                [emp_id, year, month] + values,
            )
            var_amt = float(request.form.get(f"variable_allowance__{emp_id}", 0) or 0)
            var_flag = request.form.get(f"variable_allowance_flag__{emp_id}", "N")
            other_ded = float(request.form.get(f"other_deduction__{emp_id}", 0) or 0)
            other_ded_desc = request.form.get(f"other_deduction_desc__{emp_id}", "") or None
            db.execute(
                """INSERT INTO monthly_adjustments (
                       emp_id, year, month, variable_allowance, variable_allowance_flag,
                       other_deduction, other_deduction_desc)
                   VALUES (?,?,?,?,?,?,?)
                   ON CONFLICT(emp_id, year, month) DO UPDATE SET
                     variable_allowance=excluded.variable_allowance,
                     variable_allowance_flag=excluded.variable_allowance_flag,
                     other_deduction=excluded.other_deduction,
                     other_deduction_desc=excluded.other_deduction_desc""",
                (emp_id, year, month, var_amt, var_flag, other_ded, other_ded_desc),
            )
        db.commit()
        return redirect(url_for("attendance", year=year, month=month, locked=locked_skipped or None))

    emps = employed_this_month(
        db, year, month,
        "emp_id, full_name, meal_allowance_flag, cewi_flag, work_pattern, base",
    )
    att_rows = {
        r["emp_id"]: r for r in db.execute(
            "SELECT * FROM attendance_monthly WHERE year=? AND month=?", (year, month)
        ).fetchall()
    }
    adj_rows = {
        r["emp_id"]: r for r in db.execute(
            "SELECT * FROM monthly_adjustments WHERE year=? AND month=?", (year, month)
        ).fetchall()
    }
    # For anyone on a fixed Work Pattern who doesn't have this month's
    # attendance saved yet, suggest Working Days in Month and PH days
    # automatically instead of leaving them blank - still just a pre-fill,
    # editable/overridable before saving like any other value on this page.
    suggested_working_days = {}
    suggested_ph_days = {}
    for e in emps:
        if e["emp_id"] in att_rows:
            continue
        suggestion = _calc_working_days_from_pattern(
            db, year, month, e["work_pattern"], e["base"]
        )
        if suggestion is not None:
            suggested_working_days[e["emp_id"]] = suggestion["working_days"]
            suggested_ph_days[e["emp_id"]] = suggestion["ph_days"]
    base_counts = {b: 0 for b in BASE_OPTIONS}
    for e in emps:
        if e["base"] in base_counts:
            base_counts[e["base"]] += 1
    return render_template("attendance.html", employees=emps, att=att_rows, adj=adj_rows,
                            year=year, month=month, suggested_working_days=suggested_working_days,
                            suggested_ph_days=suggested_ph_days, base_options=BASE_OPTIONS,
                            base_counts=base_counts,
                            late_personal=_personal_late_early_suggestions(db, year, month),
                            late_desc_marker=LATE_EARLY_DESC_MARKER,
                            locked_ids={e["emp_id"] for e in emps if _payroll_locked(db, e["emp_id"], year, month)},
                            locked_skipped=request.args.get("locked", type=int))


LATE_EARLY_DESC_MARKER = "Late/early (personal)"


def _personal_late_early_suggestions(db, year, month):
    """{emp_id: {minutes, amount, rate, detail, desc}} for everyone with a
    Late in / Early out marked Personal this month. Only the minutes beyond
    the grace buffer count, at the hourly rate payroll already uses for OT
    ((Basic + Fixed Allowance) / 26 / hours per day). It's only a
    suggestion - the Attendance page adds it to Other Ded. when HR clicks,
    and nothing reaches pay until Save All Attendance."""
    try:
        rows = db.execute(
            "SELECT * FROM attendance_daily WHERE date LIKE ? AND late_early_type='Personal' ORDER BY date",
            (f"{year:04d}-{month:02d}-%",),
        ).fetchall()
    except sqlite3.OperationalError:
        return {}
    if not rows:
        return {}
    history = _load_schedule_history(db)
    employees = {
        r["emp_id"]: r for r in db.execute(
            "SELECT emp_id, standard_start, standard_end, work_pattern FROM employees"
        ).fetchall()
    }
    out = {}
    for r in rows:
        emp = employees.get(r["emp_id"])
        if emp is None:
            continue
        late, early = _late_early_minutes(r, _hours_on(history, emp, r["date"]))
        if not late and not early:
            continue
        entry = out.setdefault(r["emp_id"], {"minutes": 0, "parts": []})
        entry["minutes"] += late + early
        bits = ([f"late {late} min"] if late else []) + ([f"early {early} min"] if early else [])
        entry["parts"].append(f"{r['date'][8:]}/{r['date'][5:7]}: " + ", ".join(bits))
    for emp_id, entry in out.items():
        rate = payroll_calc.calculate_payroll(db, emp_id, year, month)["ot_hourly_rate"] or 0
        entry["rate"] = rate
        entry["amount"] = round(entry["minutes"] / 60 * rate, 2)
        entry["detail"] = "; ".join(entry.pop("parts"))
        entry["desc"] = f"{LATE_EARLY_DESC_MARKER} {entry['minutes']} min"
    return out


DAY_TYPES = ["WORKED", "OFF", "REST", "PH", "AL", "MC", "HL", "UL", "OTHER_PAID"]


def _half_leave_type(row):
    """The leave day_type (AL/MC/HL/UL/OTHER_PAID) covering half of this
    attendance_daily row, or None. Only counts while the day is still
    WORKED, so HR switching the day to a full-day status can't leave a
    stale half-day marker behind. Tolerates rows from a database that
    hasn't had the half-day columns migrated in yet."""
    if row is None or "half_leave_type" not in row.keys():
        return None
    if row["day_type"] != "WORKED" or not row["half_leave_type"]:
        return None
    return row["half_leave_type"]


HALF_SATURDAY_PATTERN_PREFIX = "5.5-day"


def _no_meal_day(work_pattern, date_iso, half_type=None):
    """Meal allowance is for full working days only: a half-day leave day (AM/PM) and the half-day
    Saturday of a 5.5-day work pattern never earn it."""
    if half_type:
        return True
    return bool(work_pattern and work_pattern.startswith(HALF_SATURDAY_PATTERN_PREFIX)
                and datetime.date.fromisoformat(date_iso).weekday() == 5)


def _auto_tick_meal(db, emp_id, year, month):
    """Meal allowance is automatic: for an employee who is entitled to it (Meal Allowance switched
    on with a rate), every WORKED day that has both a Time In and a Time Out gets the Meal tick.
    A day HR deliberately unticked on the Daily Attendance page carries meal_override='N' and is
    left alone."""
    emp = db.execute(
        "SELECT meal_allowance_flag, meal_allowance_rate, work_pattern FROM employees WHERE emp_id=?", (emp_id,)
    ).fetchone()
    if emp is None:
        return
    rows = db.execute(
        "SELECT * FROM attendance_daily WHERE emp_id=? AND date LIKE ? AND day_type='WORKED'",
        (emp_id, f"{year:04d}-{month:02d}-%"),
    ).fetchall()
    entitled = emp["meal_allowance_flag"] == "Y" and (emp["meal_allowance_rate"] or 0)
    for r in rows:
        no_meal = _no_meal_day(emp["work_pattern"], r["date"], _half_leave_type(r))
        if no_meal:
            if r["meal_allowance_flag"] == "Y":
                db.execute("UPDATE attendance_daily SET meal_allowance_flag='N' WHERE id=?", (r["id"],))
        elif (entitled and r["meal_allowance_flag"] != "Y" and r["time_in"] and r["time_out"]
              and (r["meal_override"] if "meal_override" in r.keys() else None) != "N"):
            db.execute("UPDATE attendance_daily SET meal_allowance_flag='Y' WHERE id=?", (r["id"],))


def _auto_tick_cewi(db, emp_id, year, month):
    """CEWI is automatic too: for an employee with CEWI switched on (and a daily rate), every
    full WORKED day that has both a Time In and a Time Out gets the CEWI tick - half-day leave
    days earn none. A day HR deliberately unticked on the Daily Attendance page carries
    cewi_override='N' and is left alone."""
    emp = db.execute("SELECT cewi_flag, cewi_rate FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None or emp["cewi_flag"] != "Y" or not (emp["cewi_rate"] or 0):
        return
    rows = db.execute(
        "SELECT * FROM attendance_daily WHERE emp_id=? AND date LIKE ? AND day_type='WORKED'",
        (emp_id, f"{year:04d}-{month:02d}-%"),
    ).fetchall()
    for r in rows:
        if (r["cewi_flag"] != "Y" and r["time_in"] and r["time_out"] and not _half_leave_type(r)
                and (r["cewi_override"] if "cewi_override" in r.keys() else None) != "N"):
            db.execute("UPDATE attendance_daily SET cewi_flag='Y' WHERE id=?", (r["id"],))


def _sync_daily_to_monthly(db, emp_id, year, month):
    """Recomputes attendance_monthly's aggregate columns from this
    employee/month's attendance_daily rows and upserts them - the same
    row payroll already reads, so a daily-entered month feeds payroll
    exactly like a directly-typed monthly total would."""
    _assert_payroll_open(db, emp_id, year, month)
    _auto_tick_meal(db, emp_id, year, month)
    _auto_tick_cewi(db, emp_id, year, month)
    rows = db.execute(
        "SELECT * FROM attendance_daily WHERE emp_id=? AND date LIKE ?",
        (emp_id, f"{year:04d}-{month:02d}-%"),
    ).fetchall()
    counts = {t: 0 for t in DAY_TYPES}
    meal_days = 0.0
    cewi_days = 0.0
    _wp = db.execute("SELECT work_pattern FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    work_pattern = _wp["work_pattern"] if _wp else None
    for r in rows:
        counts[r["day_type"]] = counts.get(r["day_type"], 0) + 1
        # A half-day leave day is half worked, half leave. Meal allowance and
        # CEWI are for full working days only, so a half-day earns neither
        # (nor does the half-day Saturday of a 5.5-day work pattern).
        half_type = _half_leave_type(r)
        if half_type:
            counts["WORKED"] -= 0.5
            counts[half_type] = counts.get(half_type, 0) + 0.5
        if r["meal_allowance_flag"] == "Y" and not _no_meal_day(work_pattern, r["date"], half_type):
            meal_days += 1
        if r["cewi_flag"] == "Y" and not half_type:
            cewi_days += 1
    ot_1_5 = sum(r["ot_hours_1_5"] or 0 for r in rows)
    ot_2_0 = sum(r["ot_hours_2_0"] or 0 for r in rows)
    ot_3_0 = sum(r["ot_hours_3_0"] or 0 for r in rows)
    working_days_in_month = counts["WORKED"] + counts["AL"] + counts["MC"] + counts["HL"] + counts["OTHER_PAID"] + counts["PH"]

    db.execute(
        """INSERT INTO attendance_monthly (
               emp_id, year, month, days_worked, al_days, mc_days, hl_days, ul_days,
               other_paid_leave, ph_days, off_days, rest_days, working_days_in_month,
               ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, meal_eligible_days, cewi_eligible_days
           ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET
             days_worked=excluded.days_worked, al_days=excluded.al_days, mc_days=excluded.mc_days,
             hl_days=excluded.hl_days, ul_days=excluded.ul_days, other_paid_leave=excluded.other_paid_leave,
             ph_days=excluded.ph_days, off_days=excluded.off_days, rest_days=excluded.rest_days,
             working_days_in_month=excluded.working_days_in_month,
             ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
             ot_hours_3_0=excluded.ot_hours_3_0, meal_eligible_days=excluded.meal_eligible_days,
             cewi_eligible_days=excluded.cewi_eligible_days""",
        (emp_id, year, month, counts["WORKED"], counts["AL"], counts["MC"], counts["HL"], counts["UL"],
         counts["OTHER_PAID"], counts["PH"], counts["OFF"], counts["REST"], working_days_in_month,
         ot_1_5, ot_2_0, ot_3_0, meal_days, cewi_days),
    )


def _trip_labels_for_month(db, year, month, emp_id=None):
    """Maps (emp_id, date) -> Movement Notice type (Business Trip,
    Out-Duty, Training, Unrecorded Leave) for every approved notice
    overlapping this month, so Daily Attendance can show the specific
    reason instead of just the payroll day_type - which collapses
    several different reasons into one bucket (e.g. an Unrecorded Leave
    notice and a Maternity/Paternity Leave request both land on
    OTHER_PAID), and doesn't cover Business Trip/Out-Duty/Training at
    all since those don't touch attendance/payroll."""
    month_start = datetime.date(year, month, 1)
    month_end = datetime.date(year, month, calendar.monthrange(year, month)[1])
    params = [month_end.isoformat(), month_start.isoformat()]
    scope = ""
    if emp_id is not None:
        scope = "AND emp_id=?"
        params.append(emp_id)
    trips = db.execute(
        f"""SELECT emp_id, notice_type, start_date, end_date FROM business_trips
            WHERE status='Approved' AND start_date<=? AND end_date>=? {scope}""",
        params,
    ).fetchall()
    labels = {}
    for t in trips:
        start = max(datetime.date.fromisoformat(t["start_date"]), month_start)
        end = min(datetime.date.fromisoformat(t["end_date"]), month_end)
        day = start
        while day <= end:
            labels[(t["emp_id"], day.isoformat())] = t["notice_type"]
            day += datetime.timedelta(days=1)
    return labels


def _daily_attendance_view_data(db, emp, year, month):
    """Builds the per-day list (status, times, late/early flags, trip/
    holiday labels, OT) plus the month's totals and CEWI incentive for one
    employee/month - shared by the HR Daily Attendance page and the Staff
    Portal's read-only view of the same data, so they can never drift."""
    emp_id = emp["emp_id"]
    days_in_month = calendar.monthrange(year, month)[1]
    saved = {
        r["date"]: r for r in db.execute(
            "SELECT * FROM attendance_daily WHERE emp_id=? AND date LIKE ? ORDER BY date",
            (emp_id, f"{year:04d}-{month:02d}-%"),
        ).fetchall()
    }
    trip_labels = _trip_labels_for_month(db, year, month, emp_id)
    holiday_names = {
        r["date"]: r["name"] for r in db.execute(
            "SELECT date, name FROM public_holidays WHERE date LIKE ? AND state=?",
            (f"{year:04d}-{month:02d}-%", emp["base"] or "MY"),
        ).fetchall()
    }
    today_iso = datetime.datetime.now(MYT).date().isoformat()
    schedule_history = _load_schedule_history(db, emp_id)
    days = []
    for day in range(1, days_in_month + 1):
        date_obj = datetime.date(year, month, day)
        date_iso = date_obj.isoformat()
        row = saved.get(date_iso)
        trip_label = trip_labels.get((emp_id, date_iso))
        is_late, is_early = _late_early_flags(row, emp, _hours_on(schedule_history, emp, date_iso))
        late_kind, late_reason = _late_early_decision(row, trip_label) if (is_late or is_early) else (None, None)
        not_yet_applicable = _day_not_yet_applicable(date_iso, emp["date_joined"], today_iso)
        is_problem = (
            bool(row) and row["day_type"] == "WORKED"
            and (not row["time_in"] or not row["time_out"]) and not trip_label
        )
        days.append({
            "day": day, "date": date_iso, "weekday": date_obj.strftime("%a"),
            "row": row, "unrecorded": row is None and not trip_label and not not_yet_applicable,
            "problem": is_problem, "half_leave": _half_leave_type(row),
            "late_in": is_late, "early_out": is_early,
            "late_kind": late_kind, "excuse": late_reason,
            "trip_label": trip_label, "holiday_name": holiday_names.get(date_iso),
            "default_day_type": _default_day_type_for_pattern(
                emp["work_pattern"], date_obj.weekday(), is_holiday=date_iso in holiday_names
            ),
        })
    monthly = db.execute(
        "SELECT * FROM attendance_monthly WHERE emp_id=? AND year=? AND month=?",
        (emp_id, year, month),
    ).fetchone()
    cewi_incentive = None
    if monthly is not None:
        factor = payroll_calc.per_day_allowance_factor(emp["cewi_effective_date"], year, month) if emp["cewi_flag"] == "Y" else 0.0
        cewi_incentive = round((monthly["cewi_eligible_days"] or 0) * (emp["cewi_rate"] or 0) * factor, 2)
    return days, monthly, cewi_incentive


ATT_DL_DAY_LABELS = {"WORKED": "Worked", "OFF": "Off day", "REST": "Rest day", "PH": "Public holiday",
                     "AL": "Annual leave", "MC": "Medical leave", "HL": "Hospitalisation leave",
                     "UL": "Unpaid leave", "OTHER_PAID": "Other paid leave"}
ATT_DL_TOTAL_COLUMNS = [
    ("Days Worked", "days_worked"), ("Worked on PH / Rest / Off", "hol_worked"), ("AL", "al_days"), ("MC", "mc_days"), ("HL", "hl_days"), ("UL", "ul_days"),
    ("Other Paid", "other_paid_leave"), ("PH", "ph_days"), ("OFF", "off_days"), ("REST", "rest_days"),
    ("Absent", "absent_days"), ("Work Days", "working_days_in_month"),
    ("OT 1.5x", "ot_hours_1_5"), ("OT 2.0x", "ot_hours_2_0"), ("OT 3.0x", "ot_hours_3_0"),
    ("Meal Days", "meal_eligible_days"), ("CEWI Days", "cewi_eligible_days"),
]


def _att_dl_month_values(db, emp_id, year, month):
    """attendance_monthly row as a dict (zeros if none) plus 'hol_worked': days actually worked on a public holiday,
    rest day or off day. The system books those under PH/REST/OFF (with the OT hours), not under Days Worked, so they
    would otherwise look like days not worked."""
    m = db.execute("SELECT * FROM attendance_monthly WHERE emp_id=? AND year=? AND month=?", (emp_id, year, month)).fetchone()
    vals = {k: ((m[k] or 0) if m is not None else 0) for _l, k in ATT_DL_TOTAL_COLUMNS if k != "hol_worked"}
    vals["hol_worked"] = db.execute(
        """SELECT COUNT(*) FROM attendance_daily WHERE emp_id=? AND date LIKE ? AND day_type IN ('PH','REST','OFF')
           AND (COALESCE(time_in,'')!='' OR COALESCE(ot_hours_1_5,0)+COALESCE(ot_hours_2_0,0)+COALESCE(ot_hours_3_0,0) > 0)""",
        (emp_id, f"{year:04d}-{month:02d}-%")).fetchone()[0]
    return vals, m is not None


def _att_dl_selection(db, year, month):
    """(employees, selected_ids) for the attendance download pages: ?emps=A001&emps=... (or ?base=CD for a whole base),
    in Emp ID order, limited to people employed that month."""
    emps = employed_this_month(
        db, year, month, "emp_id, full_name, base, department, position, standard_start, standard_end, work_pattern, "
                         "meal_allowance_flag, cewi_flag, cewi_effective_date, cewi_rate, date_joined")
    wanted = set(request.args.getlist("emps"))
    base = request.args.get("base", "")
    chosen = [e for e in emps if e["emp_id"] in wanted or (base and e["base"] == base and not wanted)]
    chosen.sort(key=lambda e: e["emp_id"])
    return emps, chosen


def _att_dl_daily_rows(db, emp, year, month):
    """[(date, weekday, status, time_in, time_out, late_early, meal, cewi, ot15, ot20, ot30, ot_reason_or_note)] for one
    employee-month, plus the monthly totals row (or None)."""
    days, monthly, _cewi = _daily_attendance_view_data(db, emp, year, month)
    rows = []
    for d in days:
        r = d["row"]
        if r is not None:
            status = ATT_DL_DAY_LABELS.get(r["day_type"], r["day_type"])
            if r["day_type"] in ("PH", "REST", "OFF") and (r["time_in"] or (r["ot_hours_1_5"] or 0) + (r["ot_hours_2_0"] or 0) + (r["ot_hours_3_0"] or 0) > 0):
                status += " - WORKED"
            if d["half_leave"]:
                status += f" + half-day {ATT_DL_DAY_LABELS.get(d['half_leave'], d['half_leave']).lower()}"
        elif d["trip_label"]:
            status = d["trip_label"]
        elif d["holiday_name"]:
            status = "Public holiday"
        elif d["unrecorded"]:
            status = "No record"
        else:
            status = ""
        late_early = ", ".join(x for x in ["Late in" if d["late_in"] else "", "Early out" if d["early_out"] else ""] if x)
        if late_early and r is not None and r["late_early_type"]:
            late_early += f" ({r['late_early_type']})"
        note_bits = [x for x in [r["ot_reason"] if r is not None else None, d["trip_label"] if r is not None else None,
                                 d["holiday_name"], (r["late_early_remark"] if r is not None else None)] if x]
        rows.append((
            d["date"], d["weekday"], status, (r["time_in"] if r is not None else "") or "",
            (r["time_out"] if r is not None else "") or "", late_early,
            "Y" if r is not None and r["meal_allowance_flag"] == "Y" else "",
            "Y" if r is not None and r["cewi_flag"] == "Y" else "",
            (r["ot_hours_1_5"] or 0) if r is not None else 0, (r["ot_hours_2_0"] or 0) if r is not None else 0,
            (r["ot_hours_3_0"] or 0) if r is not None else 0, "; ".join(dict.fromkeys(note_bits)),
        ))
    return rows, monthly


@app.route("/attendance-download/<int:year>/<int:month>")
def attendance_download(year, month):
    """Pick any staff and download their attendance for the month: day-by-day (PDF one page per person, Excel one sheet
    per person) or the monthly totals table (one PDF / one Excel sheet)."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    emps, chosen = _att_dl_selection(db, year, month)
    bases = sorted({e["base"] for e in emps if e["base"]})
    prev_y, prev_m = (year, month - 1) if month > 1 else (year - 1, 12)
    next_y, next_m = (year, month + 1) if month < 12 else (year + 1, 1)
    month_like = f"{year:04d}-{month:02d}-%"
    # who took each kind of leave this month: the daily records (half-days count 0.5) or the monthly totals, whichever is higher
    cats = {"UL": ("Unpaid Leave", "ul_days"), "AL": ("Annual Leave", "al_days"),
            "MC": ("Medical Leave", "mc_days"), "ABSENT": ("Absent", "absent_days")}
    leave_days = {k: {} for k in cats}
    for r in db.execute(
            """SELECT emp_id, day_type, SUM(CASE WHEN day_type IN ('UL','AL','MC') THEN 1 ELSE 0 END) AS full_days
               FROM attendance_daily WHERE date LIKE ? AND day_type IN ('UL','AL','MC') GROUP BY emp_id, day_type""", (month_like,)):
        leave_days[r["day_type"]][r["emp_id"]] = r["full_days"] or 0
    for r in db.execute(
            """SELECT emp_id, half_leave_type AS t, COUNT(*) * 0.5 AS d FROM attendance_daily
               WHERE date LIKE ? AND day_type='WORKED' AND half_leave_type IN ('UL','AL','MC') GROUP BY emp_id, half_leave_type""", (month_like,)):
        leave_days[r["t"]][r["emp_id"]] = leave_days[r["t"]].get(r["emp_id"], 0) + r["d"]
    for r in db.execute("SELECT * FROM attendance_monthly WHERE year=? AND month=?", (year, month)):
        for k, (_label, col) in cats.items():
            leave_days[k][r["emp_id"]] = max(leave_days[k].get(r["emp_id"], 0), r[col] or 0)
    leave_days = {k: {e: v for e, v in d.items() if v > 0} for k, d in leave_days.items()}
    return render_template("attendance_download.html", year=year, month=month, emps=emps, bases=bases,
                           picked={e["emp_id"] for e in chosen}, prev=(prev_y, prev_m), nxt=(next_y, next_m),
                           cats=[(k, cats[k][0]) for k in cats], leave_days=leave_days)


def _att_dl_fmt(v):
    return f"{v:g}" if isinstance(v, (int, float)) else (v or "")


@app.route("/attendance-download/<int:year>/<int:month>/daily.xlsx")
def attendance_download_daily_xlsx(year, month):
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    _emps, chosen = _att_dl_selection(db, year, month)
    if not chosen:
        return redirect(url_for("attendance_download", year=year, month=month))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    head_fill = PatternFill("solid", fgColor="1D4ED8")
    thin = Side(style="thin", color="BFBFBF")
    for e in chosen:
        rows, monthly = _att_dl_daily_rows(db, e, year, month)
        ws = wb.create_sheet(e["emp_id"])
        ws.append([f"{e['emp_id']} - {e['full_name']}"])
        ws.append([f"{MONTH_NAMES[month]} {year}   |   Base: {e['base'] or '-'}   |   Normal hours: {e['standard_start'] or '-'} - {e['standard_end'] or '-'}"])
        ws["A1"].font = Font(bold=True, size=13)
        ws.append([])
        ws.append(["Date", "Day", "Status", "Time In", "Time Out", "Late / Early", "Meal", "CEWI",
                   "OT 1.5x", "OT 2.0x", "OT 3.0x", "OT Reason / Remark"])
        for c in ws[4]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = head_fill; c.alignment = Alignment(horizontal="center")
        for r in rows:
            ws.append([r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7],
                       r[8] or None, r[9] or None, r[10] or None, r[11]])
        ws.append([])
        vals, has_monthly = _att_dl_month_values(db, e["emp_id"], year, month)
        if has_monthly:
            ws.append(["Monthly totals"])
            ws.cell(ws.max_row, 1).font = Font(bold=True)
            for label, key in ATT_DL_TOTAL_COLUMNS:
                ws.append([label, vals[key]])
        for row in ws.iter_rows(min_row=4, max_row=4 + len(rows)):
            for c in row:
                c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
        for col, w in zip("ABCDEFGHIJKL", (12, 6, 22, 9, 9, 22, 6, 6, 9, 9, 9, 40)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A5"
    buf = io.BytesIO()
    wb.save(buf)
    name = f"Attendance_Daily_{MONTH_NAMES[month]}_{year}.xlsx"
    return Response(buf.getvalue(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename={name}"})


@app.route("/attendance-download/<int:year>/<int:month>/daily.pdf")
def attendance_download_daily_pdf(year, month):
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    _emps, chosen = _att_dl_selection(db, year, month)
    if not chosen:
        return redirect(url_for("attendance_download", year=year, month=month))
    styles = getSampleStyleSheet()
    small = ParagraphStyle("adl", parent=styles["Normal"], fontSize=7.2, leading=8.6)
    title = ParagraphStyle("adt", parent=styles["Title"], fontSize=13, spaceAfter=2, alignment=0)
    hdr_small = ParagraphStyle("adh", parent=styles["Normal"], fontSize=6, leading=7, alignment=1)
    story = []
    for idx, e in enumerate(chosen):
        rows, monthly = _att_dl_daily_rows(db, e, year, month)
        story.append(Paragraph("TIANMA PRECISION SDN BHD - Attendance Record", title))
        story.append(Paragraph(f"<b>{xml_escape(e['emp_id'])} &mdash; {xml_escape(e['full_name'])}</b> &nbsp; | &nbsp; "
                               f"{MONTH_NAMES[month]} {year} &nbsp; | &nbsp; Base: {xml_escape(e['base'] or '-')} &nbsp; | &nbsp; "
                               f"Normal hours: {xml_escape(e['standard_start'] or '-')}-{xml_escape(e['standard_end'] or '-')}", styles["Normal"]))
        story.append(Spacer(1, 6))
        data = [["Date", "Day", "Status", "In", "Out", "Late / Early", "Meal", "CEWI", "OT 1.5", "OT 2.0", "OT 3.0", "Remark"]]
        for r in rows:
            data.append([r[0][5:], r[1], Paragraph(xml_escape(r[2]), small), r[3], r[4], Paragraph(xml_escape(r[5]), small),
                         r[6], r[7], _att_dl_fmt(r[8]) if r[8] else "", _att_dl_fmt(r[9]) if r[9] else "",
                         _att_dl_fmt(r[10]) if r[10] else "", Paragraph(xml_escape(r[11]), small)])
        tbl = Table(data, colWidths=[1.3 * cm, 0.9 * cm, 3.2 * cm, 1.1 * cm, 1.1 * cm, 2.2 * cm, 0.9 * cm, 1.0 * cm,
                                      1.1 * cm, 1.1 * cm, 1.1 * cm, 3.6 * cm], repeatRows=1)
        style_cmds = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 7.2),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#BFBFBF")),
            ("TOPPADDING", (0, 0), (-1, -1), 1.6), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.6),
        ]
        for i, r in enumerate(rows, start=1):
            if r[2] in ("Rest day", "Off day", "Public holiday"):
                style_cmds.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F3F4F6")))
            elif r[2] == "No record":
                style_cmds.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#FEF3C7")))
        tbl.setStyle(TableStyle(style_cmds))
        story.append(tbl)
        story.append(Spacer(1, 6))
        vals, has_monthly = _att_dl_month_values(db, e["emp_id"], year, month)
        if has_monthly:
            tot = [[Paragraph(label.replace(" / ", "/<br/>"), hdr_small) for label, _k in ATT_DL_TOTAL_COLUMNS],
                   [_att_dl_fmt(vals[k]) for _l, k in ATT_DL_TOTAL_COLUMNS]]
            tt = Table(tot, repeatRows=0)
            tt.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E0E7FF")),
                                    ("FONTSIZE", (0, 0), (-1, -1), 6.6), ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                                    ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#BFBFBF"))]))
            story.append(Paragraph("<b>Monthly totals</b>", styles["Normal"]))
            story.append(tt)
        story.append(Spacer(1, 22))
        sig = Table([["Employee's signature & date:", "", "Checked by HR (name, signature & date):", ""]],
                    colWidths=[4.2 * cm, 4.2 * cm, 5.8 * cm, 3.6 * cm])
        sig.setStyle(TableStyle([("FONTSIZE", (0, 0), (-1, -1), 7.5), ("LINEBELOW", (1, 0), (1, 0), 0.5, colors.black),
                                 ("LINEBELOW", (3, 0), (3, 0), 0.5, colors.black)]))
        story.append(sig)
        if idx < len(chosen) - 1:
            story.append(PageBreak())
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=A4, leftMargin=1.3 * cm, rightMargin=1.3 * cm, topMargin=1.2 * cm,
                      bottomMargin=1.0 * cm, title=f"Attendance {MONTH_NAMES[month]} {year}").build(story)
    name = f"Attendance_Daily_{MONTH_NAMES[month]}_{year}.pdf"
    return Response(buf.getvalue(), mimetype="application/pdf",
                    headers={"Content-Disposition": f"attachment; filename={name}"})


def _att_dl_totals_table(db, chosen, year, month):
    head = ["Emp ID", "Name", "Base"] + [label for label, _k in ATT_DL_TOTAL_COLUMNS]
    body = []
    for e in chosen:
        vals, _has = _att_dl_month_values(db, e["emp_id"], year, month)
        body.append([e["emp_id"], e["full_name"], e["base"] or ""] + [vals[k] for _l, k in ATT_DL_TOTAL_COLUMNS])
    return head, body


@app.route("/attendance-download/<int:year>/<int:month>/totals.xlsx")
def attendance_download_totals_xlsx(year, month):
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    _emps, chosen = _att_dl_selection(db, year, month)
    if not chosen:
        return redirect(url_for("attendance_download", year=year, month=month))
    head, body = _att_dl_totals_table(db, chosen, year, month)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{MONTH_NAMES[month][:3]} {year}"
    ws.append([f"Attendance totals - {MONTH_NAMES[month]} {year}"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([])
    ws.append(head)
    for c in ws[3]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1D4ED8"); c.alignment = Alignment(horizontal="center")
    for r in body:
        ws.append(r)
    ws.append(["", "TOTAL", ""] + [round(sum(r[i] for r in body), 2) for i in range(3, len(head))])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    ws.column_dimensions["A"].width = 9
    ws.column_dimensions["B"].width = 42
    ws.freeze_panes = "D4"
    buf = io.BytesIO()
    wb.save(buf)
    name = f"Attendance_Totals_{MONTH_NAMES[month]}_{year}.xlsx"
    return Response(buf.getvalue(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename={name}"})


@app.route("/attendance-download/<int:year>/<int:month>/totals.pdf")
def attendance_download_totals_pdf(year, month):
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    _emps, chosen = _att_dl_selection(db, year, month)
    if not chosen:
        return redirect(url_for("attendance_download", year=year, month=month))
    head, body = _att_dl_totals_table(db, chosen, year, month)
    styles = getSampleStyleSheet()
    small = ParagraphStyle("atd", parent=styles["Normal"], fontSize=7, leading=8.2)
    hdr = ParagraphStyle("atdh", parent=styles["Normal"], fontSize=6.2, leading=7.2, alignment=1, textColor=colors.white,
                         fontName="Helvetica-Bold")
    data = [[Paragraph(h.replace(" / ", "/<br/>").replace("Worked on", "Worked<br/>on").replace(" Days", "<br/>Days")
                       .replace("Days Worked", "Days<br/>Worked"), hdr) for h in head]]
    for r in body:
        data.append([r[0], Paragraph(xml_escape(r[1]), small), r[2]] + [_att_dl_fmt(v) for v in r[3:]])
    data.append(["", "TOTAL", ""] + [_att_dl_fmt(round(sum(r[i] for r in body), 2)) for i in range(3, len(head))])
    tbl = Table(data, colWidths=[1.1 * cm, 3.8 * cm, 1.1 * cm] + [(27.0 - 6.0) / (len(head) - 3) * cm] * (len(head) - 3), repeatRows=1)
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7), ("ALIGN", (3, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#BFBFBF")), ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E0E7FF")),
    ]))
    story = [Paragraph("TIANMA PRECISION SDN BHD", styles["Title"]),
             Paragraph(f"<b>Attendance totals - {MONTH_NAMES[month]} {year}</b>", styles["Normal"]), Spacer(1, 8), tbl]
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.2 * cm, rightMargin=1.2 * cm, topMargin=1.2 * cm,
                      bottomMargin=1.2 * cm, title=f"Attendance totals {MONTH_NAMES[month]} {year}").build(story)
    name = f"Attendance_Totals_{MONTH_NAMES[month]}_{year}.pdf"
    return Response(buf.getvalue(), mimetype="application/pdf",
                    headers={"Content-Disposition": f"attachment; filename={name}"})


@app.route("/portal/daily-attendance")
@portal_login_required
def portal_daily_attendance():
    """Read-only day-by-day view of the logged-in employee's own
    attendance (status, Time In/Out, Meal/CEWI, OT hours) - lets staff
    check everything looks right before HR finalizes/runs payroll for the
    month, using the exact same data the HR Daily Attendance page and
    payroll itself read."""
    db = get_db()
    emp = current_portal_employee(db)
    today = datetime.date.today()
    year = request.args.get("year", type=int) or today.year
    month = request.args.get("month", type=int) or today.month
    days, monthly, cewi_incentive = _daily_attendance_view_data(db, emp, year, month)
    return render_template("portal_daily_attendance.html", emp=emp, year=year, month=month,
                            days=days, monthly=monthly, cewi_incentive=cewi_incentive)


@app.route("/attendance-daily/<emp_id>/<int:year>/<int:month>", methods=["GET", "POST"])
def attendance_daily(emp_id, year, month):
    """Day-by-day attendance entry for one employee - HR fills in each
    day's Time In/Out, meal allowance, and OT hours, matching the layout
    of a real daily attendance sheet, instead of typing straight-to-
    monthly totals. Saving recomputes this month's attendance_monthly row
    from the daily entries (see _sync_daily_to_monthly), so it feeds
    payroll exactly like the bulk Attendance page would."""
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404
    days_in_month = calendar.monthrange(year, month)[1]

    if request.method == "POST":
        existing_rows = {
            r["date"]: r for r in db.execute(
                "SELECT * FROM attendance_daily WHERE emp_id=? AND date LIKE ?",
                (emp_id, f"{year:04d}-{month:02d}-%"),
            ).fetchall()
        }
        existing_dates = set(existing_rows)
        for day in range(1, days_in_month + 1):
            date_str = f"{year:04d}-{month:02d}-{day:02d}"
            day_type = request.form.get(f"day_type__{day}") or "WORKED"
            if day_type not in DAY_TYPES:
                day_type = "WORKED"
            time_in = request.form.get(f"time_in__{day}") or None
            time_out = request.form.get(f"time_out__{day}") or None
            # A day that's never had a row before, still sitting on the
            # untouched "WORKED" default with no punch time entered, isn't
            # a real record - saving it anyway is exactly how a Save Month
            # ends up writing a "WORKED" row for every blank day, including
            # ones HR never looked at (weekends, days before the employee
            # even joined). Skipping it here leaves it correctly unrecorded
            # instead of turning it into a false, stale WORKED entry.
            if date_str not in existing_dates and day_type == "WORKED" and not time_in and not time_out:
                continue
            meal_flag = "Y" if request.form.get(f"meal__{day}") else "N"
            # The page ticks Meal by itself once both times are in, so an unticked Meal on a
            # complete WORKED day of an entitled employee is HR's deliberate "no meal" - keep it.
            meal_override = "N" if (
                meal_flag == "N" and day_type == "WORKED" and time_in and time_out
                and emp["meal_allowance_flag"] == "Y"
                and not _no_meal_day(emp["work_pattern"], date_str,
                                     _half_leave_type(existing_rows[date_str]) if date_str in existing_rows else None)
            ) else None
            cewi_flag = "Y" if request.form.get(f"cewi__{day}") else "N"
            # Same as Meal: the system ticks CEWI by itself, so an unticked CEWI on a complete full
            # WORKED day of a CEWI employee is HR's deliberate "no CEWI" - keep it.
            cewi_override = "N" if (
                cewi_flag == "N" and day_type == "WORKED" and time_in and time_out
                and emp["cewi_flag"] == "Y"
                and not (_half_leave_type(existing_rows[date_str]) if date_str in existing_rows else None)
            ) else None
            ot_1_5 = float(request.form.get(f"ot_1_5__{day}", 0) or 0)
            ot_2_0 = float(request.form.get(f"ot_2_0__{day}", 0) or 0)
            ot_3_0 = float(request.form.get(f"ot_3_0__{day}", 0) or 0)
            ot_reason = request.form.get(f"ot_reason__{day}") or None
            late_early_remark = (request.form.get(f"late_early_remark__{day}") or "").strip() or None
            late_early_type = request.form.get(f"late_early_type__{day}")
            if late_early_type not in LATE_EARLY_TYPES:
                late_early_type = None
            db.execute(
                """INSERT INTO attendance_daily (
                       emp_id, date, day_type, time_in, time_out, meal_allowance_flag, cewi_flag,
                       ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_reason, late_early_remark, late_early_type,
                       meal_override, cewi_override
                   ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                   ON CONFLICT(emp_id, date) DO UPDATE SET
                     day_type=excluded.day_type, time_in=excluded.time_in, time_out=excluded.time_out,
                     meal_allowance_flag=excluded.meal_allowance_flag, cewi_flag=excluded.cewi_flag,
                     meal_override=excluded.meal_override, cewi_override=excluded.cewi_override,
                     ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
                     ot_hours_3_0=excluded.ot_hours_3_0, ot_reason=excluded.ot_reason,
                     late_early_remark=excluded.late_early_remark, late_early_type=excluded.late_early_type""",
                (emp_id, date_str, day_type, time_in, time_out, meal_flag, cewi_flag,
                 ot_1_5, ot_2_0, ot_3_0, ot_reason, late_early_remark, late_early_type, meal_override, cewi_override),
            )
        _sync_daily_to_monthly(db, emp_id, year, month)
        db.commit()
        if request.args.get("back") == "all":
            # Opened from the All Staff problems view: go back there (same filters), not to this page,
            # so HR can carry on down the list of problems.
            return redirect(url_for("attendance_daily_all", year=year, month=month,
                                    problems=request.args.get("problems", "0"), base=request.args.get("base", "")))
        return redirect(url_for("attendance_daily", emp_id=emp_id, year=year, month=month))

    days, monthly, cewi_incentive = _daily_attendance_view_data(db, emp, year, month)

    # Other active staff at the same base, so HR can hop between them without going back to the list.
    base_staff = db.execute(
        """SELECT emp_id, full_name FROM employees
           WHERE COALESCE(base,'') = COALESCE(?, '') AND (status IS NULL OR status != 'Inactive') ORDER BY emp_id""",
        (emp["base"],),
    ).fetchall()
    # First active person at each base, so the Base picker can jump straight to that base's staff.
    base_first = {}
    for r in db.execute(
        """SELECT emp_id, base FROM employees WHERE base IS NOT NULL AND base != ''
           AND (status IS NULL OR status != 'Inactive') ORDER BY emp_id"""
    ).fetchall():
        base_first.setdefault(r["base"], r["emp_id"])
    ids = [r["emp_id"] for r in base_staff]
    pos = ids.index(emp_id) if emp_id in ids else -1
    prev_staff = ids[pos - 1] if pos > 0 else None
    next_staff = ids[pos + 1] if 0 <= pos < len(ids) - 1 else None

    return render_template("attendance_daily.html", emp=emp, year=year, month=month,
                            days=days, day_types=DAY_TYPES, monthly=monthly,
                            cewi_incentive=cewi_incentive, base_staff=base_staff,
                            prev_staff=prev_staff, next_staff=next_staff, base_first=base_first)


def _bulk_fill_plan(db, emp_ids, date_from, date_to):
    """Works out, per employee, what filling a standard Time In/Out over a date range would do -
    without writing anything. A day is only filled if it's a normal working day for that
    employee's work pattern (not a rest/off day or public holiday), they'd already joined and
    hadn't left, and there is no leave or movement notice (Pending or Approved) on it. Days with
    leave/notices come back as alerts. A day that already has times is left alone; a WORKED day
    missing only Time In or Time Out gets just the missing one."""
    plans = []
    d0, d1 = datetime.date.fromisoformat(date_from), datetime.date.fromisoformat(date_to)
    for emp_id in emp_ids:
        emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
        if emp is None:
            continue
        holidays = {
            r["date"] for r in db.execute(
                "SELECT date FROM public_holidays WHERE date BETWEEN ? AND ? AND state=?",
                (date_from, date_to, emp["base"] or "MY"),
            ).fetchall()
        }
        leaves = db.execute(
            """SELECT leave_type, start_date, end_date, status, half_day FROM leave_requests
               WHERE emp_id=? AND status IN ('Pending','Approved') AND start_date<=? AND end_date>=?""",
            (emp_id, date_to, date_from),
        ).fetchall()
        trips = db.execute(
            """SELECT notice_type, start_date, end_date, status FROM business_trips
               WHERE emp_id=? AND status IN ('Pending','Approved') AND start_date<=? AND end_date>=?""",
            (emp_id, date_to, date_from),
        ).fetchall()
        saved = {
            r["date"]: r for r in db.execute(
                "SELECT * FROM attendance_daily WHERE emp_id=? AND date BETWEEN ? AND ?",
                (emp_id, date_from, date_to),
            ).fetchall()
        }
        # Meal/CEWI flags: same as this employee's most recent worked day before the range.
        last = db.execute(
            """SELECT meal_allowance_flag, cewi_flag FROM attendance_daily
               WHERE emp_id=? AND day_type='WORKED' AND time_in IS NOT NULL AND date<?
               ORDER BY date DESC LIMIT 1""",
            (emp_id, date_from),
        ).fetchone()
        meal_flag = last["meal_allowance_flag"] if last else "N"
        cewi_flag = last["cewi_flag"] if last else "N"
        items, skipped_rest, skipped_other = [], 0, 0
        d = d0
        while d <= d1:
            iso = d.isoformat()
            wd = d.strftime("%a")
            if emp["date_joined"] and iso < emp["date_joined"]:
                skipped_other += 1
            elif emp["last_working_day"] and iso > emp["last_working_day"]:
                skipped_other += 1
            elif _default_day_type_for_pattern(emp["work_pattern"], d.weekday(), is_holiday=iso in holidays) != "WORKED":
                skipped_rest += 1
            else:
                lv = next((x for x in leaves if x["start_date"] <= iso <= x["end_date"]), None)
                tr = next((x for x in trips if x["start_date"] <= iso <= x["end_date"]), None)
                row = saved.get(iso)
                if lv is not None:
                    half = f" ({lv['half_day']} half)" if "half_day" in lv.keys() and lv["half_day"] else ""
                    items.append({"date": iso, "weekday": wd, "action": "alert",
                                  "note": f"{lv['leave_type']}{half} - {lv['status']} leave request"})
                elif tr is not None:
                    items.append({"date": iso, "weekday": wd, "action": "alert",
                                  "note": f"{tr['notice_type']} - {tr['status']} movement notice"})
                elif row is None:
                    items.append({"date": iso, "weekday": wd, "action": "add", "note": ""})
                elif row["day_type"] != "WORKED":
                    items.append({"date": iso, "weekday": wd, "action": "skip", "note": f"already marked {row['day_type']}"})
                elif row["time_in"] and row["time_out"]:
                    items.append({"date": iso, "weekday": wd, "action": "skip",
                                  "note": f"already has {row['time_in']} - {row['time_out']}"})
                else:
                    missing = "Time Out" if row["time_in"] else ("Time In" if row["time_out"] else "Time In and Time Out")
                    items.append({"date": iso, "weekday": wd, "action": "fill",
                                  "note": f"keeps existing {row['time_in'] or row['time_out']}; fills {missing}" if (row["time_in"] or row["time_out"]) else "row exists with no times"})
            d += datetime.timedelta(days=1)
        plans.append({"emp": emp, "items": items, "skipped_rest": skipped_rest, "skipped_other": skipped_other,
                      "meal_flag": meal_flag, "cewi_flag": cewi_flag})
    return plans


def _bulk_fill_apply(db, plans, time_in, time_out):
    months = set()
    written = 0
    for p in plans:
        emp_id = p["emp"]["emp_id"]
        for it in p["items"]:
            if it["action"] == "add":
                db.execute(
                    """INSERT INTO attendance_daily (emp_id, date, day_type, time_in, time_out, meal_allowance_flag,
                           cewi_flag, ot_hours_1_5, ot_hours_2_0, ot_hours_3_0)
                       VALUES (?,?,'WORKED',?,?,?,?,0,0,0)""",
                    (emp_id, it["date"], time_in, time_out, p["meal_flag"], p["cewi_flag"]),
                )
            elif it["action"] == "fill":
                db.execute(
                    """UPDATE attendance_daily SET time_in=COALESCE(time_in,?), time_out=COALESCE(time_out,?),
                           meal_allowance_flag=CASE WHEN meal_allowance_flag='Y' THEN 'Y' ELSE ? END,
                           cewi_flag=CASE WHEN cewi_flag='Y' THEN 'Y' ELSE ? END
                       WHERE emp_id=? AND date=?""",
                    (time_in, time_out, p["meal_flag"], p["cewi_flag"], emp_id, it["date"]),
                )
            else:
                continue
            written += 1
            months.add((emp_id, int(it["date"][:4]), int(it["date"][5:7])))
    for emp_id, y, m in sorted(months):
        _sync_daily_to_monthly(db, emp_id, y, m)
    return written


@app.route("/attendance-bulk-fill", methods=["GET", "POST"])
def attendance_bulk_fill():
    """Fills the same Time In/Out on every normal working day in a date range for the staff
    ticked - for people who don't punch. Shows a preview first; leave / movement-notice days are
    skipped and listed as alerts."""
    db = get_db()
    today_iso = datetime.datetime.now(MYT).date().isoformat()
    employees = db.execute(
        "SELECT emp_id, full_name, base, department, position, standard_start, standard_end FROM employees WHERE status='Active' ORDER BY emp_id"
    ).fetchall()
    depts = sorted({e["department"] for e in employees if e["department"]})
    # Positions are typed free-hand ("MACHINIST " vs "Machinist"), so group them ignoring case/spaces.
    pos_map = {}
    for e in employees:
        if (e["position"] or "").strip():
            pos_map.setdefault(e["position"].strip().lower(), e["position"].strip())
    positions = sorted(pos_map.items(), key=lambda kv: kv[1].lower())  # [(key, label)]
    src = request.form if request.method == "POST" else request.args
    form = {
        "dept": src.get("dept") if src.get("dept") in depts else "",
        "position": src.get("position") if src.get("position") in pos_map else "",
        "base": src.get("base") or "",
        "emp_ids": src.getlist("emp_ids") or [e for e in (src.get("emps") or "").split(",") if e],
        "date_from": src.get("date_from") or today_iso[:8] + "01",
        "date_to": src.get("date_to") or today_iso,
        "time_in": src.get("time_in") or "08:30",
        "time_out": src.get("time_out") or "17:30",
    }
    if form["base"] in BASE_OPTIONS:
        # Only keep ticked staff from the chosen base, so a hidden tick can't slip through
        in_base = {e["emp_id"] for e in employees if (e["base"] or "") == form["base"]}
        form["emp_ids"] = [e for e in form["emp_ids"] if e in in_base]
    else:
        form["base"] = ""
    if form["dept"]:
        ok = {e["emp_id"] for e in employees if (e["department"] or "") == form["dept"]}
        form["emp_ids"] = [e for e in form["emp_ids"] if e in ok]
    if form["position"]:
        ok = {e["emp_id"] for e in employees if (e["position"] or "").strip().lower() == form["position"]}
        form["emp_ids"] = [e for e in form["emp_ids"] if e in ok]
    plans, error, written = None, None, None
    if request.method == "POST":
        in_min, out_min = _hhmm_to_minutes(form["time_in"]), _hhmm_to_minutes(form["time_out"])
        try:
            d0 = datetime.date.fromisoformat(form["date_from"])
            d1 = datetime.date.fromisoformat(form["date_to"])
        except ValueError:
            d0 = d1 = None
        if not form["emp_ids"]:
            error = "Tick at least one employee."
        elif d0 is None or d1 < d0:
            error = "Choose a valid From and To date (To must not be before From)."
        elif in_min is None or out_min is None or out_min <= in_min:
            error = "Time In and Time Out must both be filled in, and Time Out must be later."
        else:
            plans = _bulk_fill_plan(db, form["emp_ids"], form["date_from"], form["date_to"])
            if request.form.get("action") == "apply":
                written = _bulk_fill_apply(db, plans, form["time_in"], form["time_out"])
                db.commit()
                plans = _bulk_fill_plan(db, form["emp_ids"], form["date_from"], form["date_to"])
    future_dates = bool(plans) and form["date_to"] > today_iso
    return render_template("attendance_bulk_fill.html", employees=employees, form=form, plans=plans, future_dates=future_dates,
                           error=error, written=written, base_options=BASE_OPTIONS,
                           depts=depts, positions=positions)


LATE_EARLY_GRACE_MINUTES = 5


def _haversine_meters(lat1, lon1, lat2, lon2):
    """Great-circle distance between two lat/lng points, in meters."""
    r = 6371000
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    a = math.sin(dphi / 2) ** 2 + math.cos(phi1) * math.cos(phi2) * math.sin(dlambda / 2) ** 2
    return r * 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))


def _hhmm_to_minutes(hhmm):
    try:
        h, m = hhmm.split(":")
        return int(h) * 60 + int(m)
    except (ValueError, AttributeError, TypeError):
        return None


SCHEDULE_BASELINE_DATE = "1900-01-01"


def _load_schedule_history(db, emp_id=None):
    """{emp_id: [(effective_date, start, end), ...]} oldest first, from
    work_schedule_history. Empty when nobody has a logged change yet (or
    the table isn't migrated yet), in which case every caller falls back
    to employees.standard_start/standard_end."""
    sql = "SELECT emp_id, effective_date, standard_start, standard_end FROM work_schedule_history"
    params = ()
    if emp_id is not None:
        sql += " WHERE emp_id=?"
        params = (emp_id,)
    try:
        rows = db.execute(sql + " ORDER BY effective_date", params).fetchall()
    except sqlite3.OperationalError:
        return {}
    history = {}
    for r in rows:
        history.setdefault(r["emp_id"], []).append((r["effective_date"], r["standard_start"], r["standard_end"]))
    return history


def _hours_on(history, emp, date_iso):
    """(start, end) Normal Start/End Time in force for this employee on
    that date - the latest logged change effective on or before it, else
    the employee's own current fields. On a Saturday, an employee on the
    half-day Saturday work pattern gets the company-wide half-day end
    time instead of their normal weekday end - otherwise a genuine
    half-day knock-off reads as "early out" against their full-day hours."""
    hours = None
    for effective_date, start, end in history.get(emp["emp_id"], []):
        if effective_date > date_iso:
            break
        hours = (start, end)
    hours = hours or (emp["standard_start"], emp["standard_end"])
    saturday_end = WORK_PATTERN_SATURDAY_END_OVERRIDE.get(emp["work_pattern"])
    if saturday_end and datetime.date.fromisoformat(date_iso).weekday() == 5:
        hours = (hours[0], saturday_end)
    return hours


def _sync_current_schedule(db, emp_id=None):
    """Copies the schedule in force today from work_schedule_history onto
    employees.standard_start/standard_end - the columns the rest of the
    app (OT claim forms, the Staff Portal) still reads directly - so a
    change dated in the future takes over by itself once its date
    arrives. Doesn't commit."""
    today_iso = datetime.datetime.now(MYT).date().isoformat()
    for eid, entries in _load_schedule_history(db, emp_id).items():
        in_force = [(s, e) for eff, s, e in entries if eff <= today_iso]
        if not in_force:
            continue
        start, end = in_force[-1]
        db.execute(
            """UPDATE employees SET standard_start=?, standard_end=?
               WHERE emp_id=? AND (COALESCE(standard_start,'') != COALESCE(?,'')
                                   OR COALESCE(standard_end,'') != COALESCE(?,''))""",
            (start, end, eid, start, end),
        )


def _record_schedule_change(db, emp_id, effective_date, start, end, reason):
    """Logs a Normal Start/End Time change effective from a date. The first
    ever change for an employee also saves their existing hours as a
    "before" baseline row, so dates earlier than the change keep resolving
    to the old hours. Doesn't commit."""
    now = datetime.datetime.now().isoformat(timespec="seconds")
    user = session.get("hr_username")
    if not db.execute("SELECT 1 FROM work_schedule_history WHERE emp_id=? LIMIT 1", (emp_id,)).fetchone():
        current = db.execute(
            "SELECT standard_start, standard_end FROM employees WHERE emp_id=?", (emp_id,)
        ).fetchone()
        db.execute(
            """INSERT INTO work_schedule_history (emp_id, effective_date, standard_start, standard_end,
                   reason, created_at, created_by) VALUES (?,?,?,?,?,?,?)""",
            (emp_id, SCHEDULE_BASELINE_DATE, current["standard_start"], current["standard_end"],
             "Before first logged change", now, user),
        )
    db.execute(
        """INSERT INTO work_schedule_history (emp_id, effective_date, standard_start, standard_end,
               reason, created_at, created_by) VALUES (?,?,?,?,?,?,?)
           ON CONFLICT(emp_id, effective_date) DO UPDATE SET
               standard_start=excluded.standard_start, standard_end=excluded.standard_end,
               reason=excluded.reason, created_at=excluded.created_at, created_by=excluded.created_by""",
        (emp_id, effective_date, start, end, reason, now, user),
    )
    _sync_current_schedule(db, emp_id)


def _schedule_log_rows(db, emp_id=None, base=None):
    """Working Schedule History rows, newest first, each with a status:
    Scheduled (effective date still ahead), Current (the one in force
    today for that employee) or Past."""
    today_iso = datetime.datetime.now(MYT).date().isoformat()
    sql = """SELECT h.*, e.full_name, e.base FROM work_schedule_history h
             JOIN employees e ON e.emp_id = h.emp_id"""
    where, params = [], []
    if emp_id:
        where.append("h.emp_id=?")
        params.append(emp_id)
    if base:
        where.append("e.base=?")
        params.append(base)
    if where:
        sql += " WHERE " + " AND ".join(where)
    try:
        rows = db.execute(sql + " ORDER BY h.effective_date DESC, h.emp_id", params).fetchall()
    except sqlite3.OperationalError:
        return []
    in_force = {}
    for eid, entries in _load_schedule_history(db, emp_id).items():
        dates = [eff for eff, _, _ in entries if eff <= today_iso]
        in_force[eid] = dates[-1] if dates else None
    log = []
    for r in rows:
        if r["effective_date"] > today_iso:
            status = "Scheduled"
        elif in_force.get(r["emp_id"]) == r["effective_date"]:
            status = "Current"
        else:
            status = "Past"
        log.append({**dict(r), "status": status, "is_baseline": r["effective_date"] == SCHEDULE_BASELINE_DATE})
    return log


_schedule_synced_on = None


@app.before_request
def apply_due_schedule_changes():
    """Once per day (per worker), promotes any schedule change whose
    effective date has arrived onto employees.standard_start/end."""
    global _schedule_synced_on
    if request.path.startswith("/static/"):
        return None
    today_iso = datetime.datetime.now(MYT).date().isoformat()
    if _schedule_synced_on == today_iso:
        return None
    db = get_db()
    _sync_current_schedule(db)
    db.commit()
    _schedule_synced_on = today_iso
    return None


EXCUSING_NOTICE_TYPES = ("Business Trip", "Out-Duty", "Training")


LATE_EARLY_TYPES = ("Excused", "Personal")


def _late_early_decision(row, trip_label):
    """How HR has ruled on a Late in / Early out on this day: (kind, reason).
    kind is "personal" (to be deducted), "excused" (no deduction) or None
    (not decided yet). HR's own choice on the day wins; a remark typed with
    no type chosen counts as excused (how the remark first worked); an
    approved Business Trip / Out-Duty / Training notice excuses the day
    automatically."""
    kind_chosen, remark = "", ""
    if row is not None:
        keys = row.keys()
        if "late_early_type" in keys:
            kind_chosen = row["late_early_type"] or ""
        if "late_early_remark" in keys:
            remark = (row["late_early_remark"] or "").strip()
    if kind_chosen == "Personal":
        return "personal", remark or "Personal"
    if kind_chosen == "Excused":
        return "excused", remark or "Excused"
    if remark:
        return "excused", remark
    if trip_label in EXCUSING_NOTICE_TYPES:
        return "excused", trip_label
    return None, None


def _late_early_minutes(row, hours):
    """(late_minutes, early_minutes) on a WORKED day with both punches -
    only the minutes beyond the LATE_EARLY_GRACE_MINUTES buffer, which is
    what a Personal late/early is deducted on."""
    if not row or row["day_type"] != "WORKED" or not row["time_in"] or not row["time_out"]:
        return 0, 0
    time_in, time_out = _hhmm_to_minutes(row["time_in"]), _hhmm_to_minutes(row["time_out"])
    start, end = _hhmm_to_minutes(hours[0]), _hhmm_to_minutes(hours[1])
    late = max(0, time_in - start - LATE_EARLY_GRACE_MINUTES) if None not in (time_in, start) else 0
    early = max(0, end - LATE_EARLY_GRACE_MINUTES - time_out) if None not in (time_out, end) else 0
    return late, early


def _late_early_flags(row, emp, hours=None):
    """Returns (is_late_in, is_early_out) for a WORKED day with both punch
    times recorded, compared against the employee's Normal Start/End Time
    for that day - `hours` (start, end) from _hours_on when the caller
    knows the date's schedule, else the employee's current
    standard_start/standard_end - allowing a LATE_EARLY_GRACE_MINUTES
    buffer either side before it counts. (False, False) if the day isn't
    WORKED, is missing a punch, or there are no standard hours on file to
    compare against."""
    if not row or row["day_type"] != "WORKED" or not row["time_in"] or not row["time_out"]:
        return False, False
    time_in = _hhmm_to_minutes(row["time_in"])
    time_out = _hhmm_to_minutes(row["time_out"])
    raw_start, raw_end = hours if hours else (emp["standard_start"], emp["standard_end"])
    std_start = _hhmm_to_minutes(raw_start)
    std_end = _hhmm_to_minutes(raw_end)
    is_late = std_start is not None and time_in is not None and time_in > std_start + LATE_EARLY_GRACE_MINUTES
    is_early = std_end is not None and time_out is not None and time_out < std_end - LATE_EARLY_GRACE_MINUTES
    # Approved half-day leave: arriving at midday (AM off) or leaving at
    # midday (PM off) is expected, not late/early.
    if _half_leave_type(row):
        session_half = row["half_leave_session"]
        if session_half == "AM":
            is_late = False
        elif session_half == "PM":
            is_early = False
    return is_late, is_early


@app.route("/attendance-daily-all/<int:year>/<int:month>")
def attendance_daily_all(year, month):
    """Read-only, all-employees view of Daily Attendance for one month -
    so HR can scan for problems (a WORKED day missing Time In or Time
    Out) across everyone at once, instead of opening each employee's
    page one by one. Lists everyone employed that month (same rule as
    the monthly Attendance page), including anyone with zero daily
    entries at all - their block just shows every day unrecorded,
    which is exactly the signal that their attendance for the month
    hasn't been started yet. Editing still happens on the per-employee
    page (linked from each block)."""
    db = get_db()
    days_in_month = calendar.monthrange(year, month)[1]
    month_prefix = f"{year:04d}-{month:02d}-"

    employees = employed_this_month(
        db, year, month,
        "emp_id, full_name, base, standard_start, standard_end, work_pattern, cewi_flag, date_joined",
    )

    trip_labels = _trip_labels_for_month(db, year, month)
    holiday_names_by_base = {}
    for r in db.execute(
        "SELECT state, date, name FROM public_holidays WHERE date LIKE ?", (f"{month_prefix}%",)
    ).fetchall():
        holiday_names_by_base.setdefault(r["state"], {})[r["date"]] = r["name"]

    blocks = []
    problem_count = 0
    unrecorded_count = 0
    late_early_count = 0
    personal_count = 0
    today_iso = datetime.datetime.now(MYT).date().isoformat()
    schedule_history = _load_schedule_history(db)
    for e in employees:
        holiday_names = holiday_names_by_base.get(e["base"] or "MY", {})
        saved = {
            r["date"]: r for r in db.execute(
                "SELECT * FROM attendance_daily WHERE emp_id=? AND date LIKE ? ORDER BY date",
                (e["emp_id"], f"{month_prefix}%"),
            ).fetchall()
        }
        days = []
        emp_problems = 0
        emp_unrecorded = 0
        emp_late_early = 0
        emp_personal = 0
        for day in range(1, days_in_month + 1):
            date_obj = datetime.date(year, month, day)
            date_iso = date_obj.isoformat()
            row = saved.get(date_iso)
            trip_label = trip_labels.get((e["emp_id"], date_iso))
            # A Business Trip/Out-Duty/Training day is expected to have no
            # punch time (they weren't at their normal clock-in site) - not
            # a data-entry problem, so trip_label excludes it same as it
            # already does for is_unrecorded below.
            is_problem = (
                bool(row) and row["day_type"] == "WORKED"
                and (not row["time_in"] or not row["time_out"]) and not trip_label
            )
            not_yet_applicable = _day_not_yet_applicable(date_iso, e["date_joined"], today_iso)
            is_unrecorded = row is None and not trip_label and not not_yet_applicable
            is_late, is_early = _late_early_flags(row, e, _hours_on(schedule_history, e, date_iso))
            if is_problem:
                emp_problems += 1
            if is_unrecorded:
                emp_unrecorded += 1
            late_kind, late_reason = _late_early_decision(row, trip_label) if (is_late or is_early) else (None, None)
            if (is_late or is_early) and late_kind is None:
                emp_late_early += 1
            elif late_kind == "personal":
                emp_personal += 1
            days.append({
                "day": day, "date": date_iso, "weekday": date_obj.strftime("%a"),
                "row": row, "problem": is_problem, "unrecorded": is_unrecorded,
                "late_in": is_late, "early_out": is_early, "late_kind": late_kind, "excuse": late_reason,
                "trip_label": trip_label, "holiday_name": holiday_names.get(date_iso),
            })
        problem_count += emp_problems
        unrecorded_count += emp_unrecorded
        late_early_count += emp_late_early
        personal_count += emp_personal
        blocks.append({"emp": e, "days": days, "problem_count": emp_problems,
                        "unrecorded_count": emp_unrecorded, "late_early_count": emp_late_early,
                        "personal_count": emp_personal})

    return render_template("attendance_daily_all.html", year=year, month=month,
                            blocks=blocks, problem_count=problem_count, unrecorded_count=unrecorded_count,
                            late_early_count=late_early_count, personal_count=personal_count)


# ---------------- Payroll History ----------------

@app.route("/history")
def history():
    db = get_db()
    rows = db.execute(
        """SELECT year, month, COUNT(*) AS employees,
                  SUM(gross_pay) AS total_gross, SUM(net_pay) AS total_net,
                  MAX(finalized_at) AS finalized_at
           FROM payroll_runs GROUP BY year, month ORDER BY year ASC, month ASC"""
    ).fetchall()
    return render_template("history.html", rows=rows)


@app.route("/attendance-day")
def attendance_day_today():
    return redirect(url_for("attendance_day", date_str=datetime.datetime.now(MYT).date().isoformat()))


ATT_DAY_CATEGORY_ORDER = {"none": 0, "incomplete": 1, "pending": 2, "away": 3, "leave": 4,
                          "present": 5, "rest": 6, "holiday": 7, "future": 8}
ATT_DAY_CATEGORY_LABELS = {"none": "No record", "incomplete": "Incomplete", "pending": "Leave pending",
                           "away": "Away on duty", "leave": "On leave", "present": "Present",
                           "rest": "Rest / Off day", "holiday": "Public holiday", "future": "Not yet"}


def _attendance_day_rows(db, the_date, emp_ids=None):
    """One row per employee (or just those in emp_ids) for a single date: the status (from that day's
    attendance_daily row, else a Movement Notice, leave request, public holiday or default rest day),
    the times, the late/early decision and the values the in-place editor needs. Not sorted."""
    date_iso = the_date.isoformat()
    today = datetime.datetime.now(MYT).date()
    employees = db.execute(
        """SELECT emp_id, full_name, base, standard_start, standard_end, work_pattern
           FROM employees
           WHERE (date_joined IS NULL OR date_joined = '' OR date_joined <= ?)
             AND ((last_working_day IS NOT NULL AND last_working_day != '' AND last_working_day >= ?)
                  OR ((last_working_day IS NULL OR last_working_day = '') AND status='Active'))
           ORDER BY emp_id""",
        (date_iso, date_iso),
    ).fetchall()
    if emp_ids is not None:
        employees = [e for e in employees if e["emp_id"] in emp_ids]

    saved = {
        r["emp_id"]: r for r in db.execute(
            "SELECT * FROM attendance_daily WHERE date=?", (date_iso,)
        ).fetchall()
    }
    trip_labels = _trip_labels_for_month(db, the_date.year, the_date.month)
    holiday_by_base = {
        r["state"]: r["name"] for r in db.execute(
            "SELECT state, name FROM public_holidays WHERE date=?", (date_iso,)
        ).fetchall()
    }
    leave_by_emp = {}
    for r in db.execute(
        """SELECT emp_id, leave_type, status FROM leave_requests
           WHERE status IN ('Approved', 'Pending') AND start_date<=? AND end_date>=?
           ORDER BY status DESC""",
        (date_iso, date_iso),
    ).fetchall():
        leave_by_emp.setdefault(r["emp_id"], r)

    leave_day_types = {"AL", "MC", "HL", "UL", "OTHER_PAID"}
    schedule_history = _load_schedule_history(db)
    rows = []
    for e in employees:
        row = saved.get(e["emp_id"])
        trip = trip_labels.get((e["emp_id"], date_iso))
        leave = leave_by_emp.get(e["emp_id"])
        holiday = holiday_by_base.get(e["base"] or "MY")
        default_type = _default_day_type_for_pattern(e["work_pattern"], the_date.weekday())
        time_in = row["time_in"] if row else None
        time_out = row["time_out"] if row else None
        note = ""
        if row and row["day_type"] == "WORKED":
            if trip:
                category, status = "away", trip
            elif time_in and time_out:
                category, status = "present", "Present"
                late, early = _late_early_flags(row, e, _hours_on(schedule_history, e, date_iso))
                note = ", ".join(x for x in ["Late in" if late else "", "Early out" if early else ""] if x)
                kind, reason = _late_early_decision(row, trip) if (late or early) else (None, None)
                if kind == "excused":
                    note += f" - excused: {reason}"
                elif kind == "personal":
                    note += f" - personal (deduct): {reason}"
            elif time_in and the_date < today:
                category, status = "incomplete", "Missing Time Out"
            elif time_in:
                category, status = "present", "Clocked in"
                note = "Not clocked out yet"
            else:
                category, status = "incomplete", "Marked WORKED, no Time In"
        elif row and row["day_type"] in leave_day_types:
            category = "leave"
            status = {"AL": "Annual Leave", "MC": "Medical Leave", "HL": "Hospitalisation Leave",
                      "UL": "Unpaid Leave", "OTHER_PAID": "Other Paid Leave"}[row["day_type"]]
        elif row and row["day_type"] == "PH":
            category, status = "holiday", "Public Holiday"
            note = holiday or ""
        elif row:
            category, status = "rest", row["day_type"].title() + " day"
        elif trip:
            category, status = "away", trip
        elif leave:
            if leave["status"] == "Approved":
                category, status = "leave", leave["leave_type"]
            else:
                category, status = "pending", leave["leave_type"] + " (awaiting approval)"
        elif holiday:
            category, status = "holiday", "Public Holiday"
            note = holiday
        elif default_type in ("REST", "OFF"):
            category, status = "rest", "Rest / Off day"
            note = "Default for work pattern - nothing saved"
        elif the_date > today:
            category, status = "future", "Not yet"
        else:
            category, status = "none", "No record"
        flag_late, flag_early = _late_early_flags(row, e, _hours_on(schedule_history, e, date_iso))
        rows.append({"emp": e, "date": date_iso, "weekday": the_date.strftime("%a"), "category": category, "status": status, "time_in": time_in,
                     "time_out": time_out, "note": note,
                     "day_type": row["day_type"] if row else (default_type if default_type in DAY_TYPES else "WORKED"),
                     "has_row": row is not None, "flagged": bool(flag_late or flag_early),
                     "lt": row["late_early_type"] if row else None, "lr": row["late_early_remark"] if row else None})

    return rows


@app.route("/attendance-day/<date_str>")
def attendance_day(date_str):
    """Read-only, one-day view of everyone's attendance - who's in, on
    leave/away, on a rest day or public holiday, and who has no record at
    all yet - so HR can check today (or any past day) without scrolling
    the month-long All Staff view. Each row's Status comes from that
    day's attendance_daily row when there is one; otherwise from an
    approved Movement Notice, an approved/pending leave request, the
    public holiday calendar, or the employee's default rest day. Anyone
    with none of those is listed as "No record" - the system can't tell
    absent from forgot-to-clock-in from not-entered-yet, so that's the
    list for HR to chase."""
    try:
        the_date = datetime.date.fromisoformat(date_str)
    except ValueError:
        abort(404)
    date_iso = the_date.isoformat()
    today = datetime.datetime.now(MYT).date()
    db = get_db()
    rows = _attendance_day_rows(db, the_date)
    category_order, category_labels = ATT_DAY_CATEGORY_ORDER, ATT_DAY_CATEGORY_LABELS
    rows.sort(key=lambda r: (category_order[r["category"]], r["emp"]["emp_id"]))
    counts = {}
    for r in rows:
        counts[r["category"]] = counts.get(r["category"], 0) + 1
    base_options_present = sorted({r["emp"]["base"] for r in rows if r["emp"]["base"]})
    return render_template(
        "attendance_day.html", the_date=the_date, date_iso=date_iso, weekday=the_date.strftime("%A"),
        is_today=(the_date == today), prev_date=(the_date - datetime.timedelta(days=1)).isoformat(),
        next_date=(the_date + datetime.timedelta(days=1)).isoformat(), rows=rows, counts=counts,
        category_order=category_order, category_labels=category_labels,
        base_options=base_options_present,
        excused=request.args.get("excused", type=int), excused_base=request.args.get("excused_base", ""),
        saved=request.args.get("saved", type=int), day_types=DAY_TYPES, start_base=request.args.get("base", ""),
        set_count=request.args.get("set_count", type=int), set_type=request.args.get("set_type", ""),
        set_base=request.args.get("set_base", ""), set_kept=request.args.get("set_kept", ""),
    )


def _save_attendance_entry(db, f, emp_id, date_str, key):
    """Saves one in-place edit (Status, Time In/Out, late/early decision) for one employee on one date,
    reading the form fields suffixed with `key`. Returns True if something was saved."""
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return False
    day_type = f.get(f"day_type__{key}")
    if day_type not in DAY_TYPES:
        return False

    def clock(name):
        v = (f.get(f"{name}__{key}") or "").strip()
        return v if _hhmm_to_minutes(v) is not None else None

    time_in, time_out = clock("time_in"), clock("time_out")
    lt = f.get(f"lt__{key}")
    lt = lt if lt in LATE_EARLY_TYPES else None
    lr = (f.get(f"lr__{key}") or "").strip() or None
    existing = db.execute("SELECT * FROM attendance_daily WHERE emp_id=? AND date=?", (emp_id, date_str)).fetchone()
    if existing is None:
        db.execute(
            """INSERT INTO attendance_daily (emp_id, date, day_type, time_in, time_out, meal_allowance_flag, cewi_flag,
                   ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, late_early_remark, late_early_type)
               VALUES (?,?,?,?,?,'N','N',0,0,0,?,?)""",
            (emp_id, date_str, day_type, time_in, time_out, lr, lt),
        )
    else:
        db.execute(
            """UPDATE attendance_daily SET day_type=?, time_in=?, time_out=?, late_early_type=?, late_early_remark=?
               WHERE id=?""",
            (day_type, time_in, time_out, lt, lr, existing["id"]),
        )
        if day_type != "WORKED":
            db.execute("UPDATE attendance_daily SET meal_allowance_flag='N', cewi_flag='N' WHERE id=?", (existing["id"],))
    return True


@app.route("/attendance-day/<date_str>/save", methods=["POST"])
def attendance_day_save(date_str):
    """Saves the edits made in place on the one-day view, for each person whose row was changed. Everything else
    on the day (OT hours etc.) is left alone, and the month's totals are recalculated like on the person's own
    Daily Attendance page."""
    if session.get("hr_role") == "approver":
        abort(403)
    try:
        the_date = datetime.date.fromisoformat(date_str)
    except ValueError:
        abort(404)
    db = get_db()
    f = request.form
    months, saved = set(), 0
    for emp_id in dict.fromkeys(f.getlist("changed")):
        if _save_attendance_entry(db, f, emp_id, date_str, emp_id):
            months.add((emp_id, the_date.year, the_date.month))
            saved += 1
    for emp_id, y, m in months:
        _sync_daily_to_monthly(db, emp_id, y, m)
    db.commit()
    return redirect(url_for("attendance_day", date_str=date_str, saved=saved, base=f.get("base", "")))


def _rest_fill_plan(db, base, d_from, d_to):
    """Rest days / off days / public holidays that have nothing saved yet, for the chosen base (blank = all) and
    date range. Never touches a working day, a day with a record, leave (approved or pending), a movement notice,
    or a day before the person joined / after their last working day. Returns [(emp_row, date_iso, day_type)]."""
    emps = db.execute(
        """SELECT emp_id, full_name, base, work_pattern, date_joined, last_working_day, status
           FROM employees
           WHERE status='Active' OR (last_working_day IS NOT NULL AND last_working_day != '')
           ORDER BY base, emp_id""").fetchall()
    if base:
        emps = [e for e in emps if (e["base"] or "MY") == base]
    saved = {(r["emp_id"], r["date"]) for r in db.execute(
        "SELECT emp_id, date FROM attendance_daily WHERE date BETWEEN ? AND ?", (d_from.isoformat(), d_to.isoformat())).fetchall()}
    holidays = {(r["state"], r["date"]): r["name"] for r in db.execute(
        "SELECT state, date, name FROM public_holidays WHERE date BETWEEN ? AND ?", (d_from.isoformat(), d_to.isoformat())).fetchall()}
    leave_days = set()
    for r in db.execute(
            """SELECT emp_id, start_date, end_date FROM leave_requests
               WHERE status IN ('Approved','Pending') AND end_date>=? AND start_date<=?""",
            (d_from.isoformat(), d_to.isoformat())).fetchall():
        d = max(datetime.date.fromisoformat(r["start_date"]), d_from)
        end = min(datetime.date.fromisoformat(r["end_date"]), d_to)
        while d <= end:
            leave_days.add((r["emp_id"], d.isoformat()))
            d += datetime.timedelta(days=1)
    trips = {}
    y, m = d_from.year, d_from.month
    while (y, m) <= (d_to.year, d_to.month):
        trips.update(_trip_labels_for_month(db, y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    plan = []
    for e in emps:
        d = d_from
        while d <= d_to:
            di = d.isoformat()
            skip = (
                (e["emp_id"], di) in saved or (e["emp_id"], di) in leave_days or (e["emp_id"], di) in trips
                or (e["date_joined"] and di < e["date_joined"])
                or (e["last_working_day"] and di > e["last_working_day"])
            )
            if not skip:
                dt = _default_day_type_for_pattern(e["work_pattern"], d.weekday(), (e["base"] or "MY", di) in holidays)
                if dt in ("REST", "OFF", "PH"):
                    plan.append((e, di, dt))
            d += datetime.timedelta(days=1)
    return plan


@app.route("/attendance-rest-fill", methods=["GET", "POST"])
def attendance_rest_fill():
    """Saves Rest / Off / Public-holiday days in one go for a base (or everyone) over a date range, instead of
    day by day. Only days with nothing saved are written; working days are never touched."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    today = datetime.datetime.now(MYT).date()
    src = request.form if request.method == "POST" else request.args
    base = src.get("base") or ""
    if base not in BASE_OPTIONS:
        base = ""
    try:
        d_from = datetime.date.fromisoformat(src.get("date_from") or today.replace(day=1).isoformat())
        d_to = datetime.date.fromisoformat(src.get("date_to") or today.isoformat())
    except ValueError:
        return "Please choose valid dates.", 400
    if d_to < d_from or (d_to - d_from).days > 62:
        return "Choose a range of at most about two months, with From before To.", 400
    plan = _rest_fill_plan(db, base, d_from, d_to)
    saved_count = None
    if request.method == "POST" and request.form.get("confirm") == "1":
        months = set()
        for e, di, dt in plan:
            db.execute(
                """INSERT OR IGNORE INTO attendance_daily (emp_id, date, day_type, meal_allowance_flag, cewi_flag,
                       ot_hours_1_5, ot_hours_2_0, ot_hours_3_0) VALUES (?,?,?,'N','N',0,0,0)""",
                (e["emp_id"], di, dt))
            months.add((e["emp_id"], int(di[:4]), int(di[5:7])))
        for emp_id, yy, mm in months:
            _sync_daily_to_monthly(db, emp_id, yy, mm)
        db.commit()
        saved_count = len(plan)
        plan = _rest_fill_plan(db, base, d_from, d_to)
    per_emp = {}
    for e, di, dt in plan:
        per_emp.setdefault(e["emp_id"], {"emp": e, "days": []})["days"].append((di, dt))
    return render_template("attendance_rest_fill.html", base=base, d_from=d_from.isoformat(), d_to=d_to.isoformat(),
                           base_options=BASE_OPTIONS, per_emp=list(per_emp.values()), total=len(plan),
                           saved_count=saved_count)


@app.route("/attendance-multi")
def attendance_multi():
    """Pick any staff (one or several) and any date range, and fix their attendance for all those days in one
    editable table - the multi-person, multi-day version of the one-day view."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    today = datetime.datetime.now(MYT).date()
    all_emps = db.execute(
        "SELECT emp_id, full_name, base FROM employees WHERE status='Active' ORDER BY base, emp_id"
    ).fetchall()
    picked = set(request.args.getlist("emps"))
    base_pre = request.args.get("base", "")
    if base_pre and not picked:
        picked = {e["emp_id"] for e in all_emps if e["base"] == base_pre}
    try:
        d0 = datetime.date.fromisoformat(request.args.get("date_from", "")) if request.args.get("date_from") else today
        d1 = datetime.date.fromisoformat(request.args.get("date_to", "")) if request.args.get("date_to") else d0
    except ValueError:
        d0 = d1 = today
    if d1 < d0:
        d0, d1 = d1, d0
    too_long = (d1 - d0).days > 61
    if too_long:
        d1 = d0 + datetime.timedelta(days=61)
    rows = []
    if request.args.get("show") or request.args.get("saved") is not None:
        d = d0
        while d <= d1:
            rows += _attendance_day_rows(db, d, picked) if picked else []
            d += datetime.timedelta(days=1)
        rows.sort(key=lambda r: (r["emp"]["emp_id"], r["date"]))
    bases = sorted({e["base"] for e in all_emps if e["base"]})
    return render_template(
        "attendance_multi.html", all_emps=all_emps, bases=bases, picked=picked, rows=rows, day_types=DAY_TYPES,
        date_from=d0.isoformat(), date_to=d1.isoformat(), shown=bool(request.args.get("show") or request.args.get("saved") is not None),
        too_long=too_long, saved=request.args.get("saved", type=int), pill_cats=ATT_DAY_CATEGORY_LABELS,
    )


@app.route("/attendance-multi/save", methods=["POST"])
def attendance_multi_save():
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    f = request.form
    months, saved = set(), 0
    for key in dict.fromkeys(f.getlist("changed")):
        emp_id, _, date_str = key.partition("|")
        try:
            the_date = datetime.date.fromisoformat(date_str)
        except ValueError:
            continue
        if _save_attendance_entry(db, f, emp_id, date_str, key):
            months.add((emp_id, the_date.year, the_date.month))
            saved += 1
    for emp_id, y, m in months:
        _sync_daily_to_monthly(db, emp_id, y, m)
    db.commit()
    params = [("saved", saved), ("date_from", f.get("date_from", "")), ("date_to", f.get("date_to", ""))]
    params += [("emps", e) for e in f.getlist("emps")]
    return redirect(url_for("attendance_multi", **{k: v for k, v in dict(params).items() if k != "emps"}) + "".join(
        "&emps=" + e for e in f.getlist("emps")))


@app.route("/attendance-day/<date_str>/base-day", methods=["POST"])
def attendance_day_base_day(date_str):
    """Marks a whole base as Off day (or Public holiday) on one date - e.g. Chengdu's alternate off Saturdays. Only
    staff with nothing saved, or an empty Worked line (no Time In / Out), are changed; anyone who clocked in, is on
    leave or a Movement Notice, or already has another status is left as it is."""
    if session.get("hr_role") == "approver":
        abort(403)
    try:
        the_date = datetime.date.fromisoformat(date_str)
    except ValueError:
        abort(404)
    date_iso = the_date.isoformat()
    base = request.form.get("base", "")
    day_type = request.form.get("day_type", "OFF")
    if base not in BASE_OPTIONS or day_type not in ("OFF", "PH"):
        return "Choose a base and Off day or Public holiday.", 400
    db = get_db()
    changed, kept = [], []
    for r in _attendance_day_rows(db, the_date):
        emp_id = r["emp"]["emp_id"]
        if r["emp"]["base"] != base:
            continue
        row = db.execute("SELECT day_type, time_in, time_out FROM attendance_daily WHERE emp_id=? AND date=?",
                         (emp_id, date_iso)).fetchone()
        if row is not None and (row["time_in"] or row["time_out"]):
            kept.append(f"{emp_id} (clocked {row['time_in'] or '-'} to {row['time_out'] or '-'})")
        elif row is not None and row["day_type"] != "WORKED":
            if row["day_type"] != day_type:
                kept.append(f"{emp_id} (already {row['day_type']})")
        elif r["category"] in ("leave", "away"):
            kept.append(f"{emp_id} ({r['status']})")
        else:
            _assert_payroll_open(db, emp_id, the_date.year, the_date.month)
            db.execute(
                """INSERT INTO attendance_daily (emp_id, date, day_type, meal_allowance_flag, cewi_flag,
                       ot_hours_1_5, ot_hours_2_0, ot_hours_3_0) VALUES (?,?,?,'N','N',0,0,0)
                   ON CONFLICT(emp_id, date) DO UPDATE SET day_type=excluded.day_type,
                       meal_allowance_flag='N', cewi_flag='N'""",
                (emp_id, date_iso, day_type),
            )
            changed.append(emp_id)
    for emp_id in changed:
        _sync_daily_to_monthly(db, emp_id, the_date.year, the_date.month)
    db.commit()
    return redirect(url_for("attendance_day", date_str=date_iso, base=base, set_count=len(changed), set_type=day_type,
                            set_base=base, set_kept="; ".join(kept)))


@app.route("/attendance-day/<date_str>/excuse-late", methods=["POST"])
def attendance_day_excuse_late(date_str):
    """Waives the late-in of everyone at a base on one date (e.g. the staff bus came late): marks
    each late-in WORKED day as Excused - so nothing is deducted - with the reason as the remark.
    Only touches days that are actually late and don't already have an Excused/Personal decision."""
    try:
        datetime.date.fromisoformat(date_str)
    except ValueError:
        abort(404)
    base = (request.form.get("base") or "").strip()
    reason = (request.form.get("reason") or "").strip() or "Excused"
    db = get_db()
    schedule_history = _load_schedule_history(db)
    changed = 0
    for emp in db.execute(
        "SELECT * FROM employees WHERE COALESCE(base,'')=? AND (status IS NULL OR status != 'Inactive')", (base,)
    ).fetchall():
        row = db.execute("SELECT * FROM attendance_daily WHERE emp_id=? AND date=?", (emp["emp_id"], date_str)).fetchone()
        if row is None or row["day_type"] != "WORKED" or not row["time_in"] or row["late_early_type"]:
            continue
        start, _end = _hours_on(schedule_history, emp, date_str)
        start_min, in_min = _hhmm_to_minutes(start), _hhmm_to_minutes(row["time_in"])
        if start_min is None or in_min is None or in_min <= start_min + LATE_EARLY_GRACE_MINUTES:
            continue
        if _half_leave_type(row) and row["half_leave_session"] == "AM":
            continue
        db.execute(
            "UPDATE attendance_daily SET late_early_type='Excused', late_early_remark=? WHERE id=?", (reason, row["id"])
        )
        changed += 1
    db.commit()
    return redirect(url_for("attendance_day", date_str=date_str, excused=changed, excused_base=base))


# ---------------- Alerts (Confirmation / Passport / Work Permit) ----------------

def _rows_with_days_left(db, date_column, extra_cols="", exclude_if_confirmed=False):
    today = datetime.date.today()
    confirmed_clause = (
        "AND (confirmation_date IS NULL OR confirmation_date = '') " if exclude_if_confirmed else ""
    )
    out = []
    for r in db.execute(
        f"""SELECT emp_id, full_name, base, department, position {extra_cols}, {date_column} AS the_date
            FROM employees WHERE {date_column} IS NOT NULL AND {date_column} != ''
              AND (status IS NULL OR status != 'Inactive')
              {confirmed_clause}
            ORDER BY {date_column}"""
    ).fetchall():
        end_date = datetime.date.fromisoformat(r["the_date"])
        days_left = (end_date - today).days
        out.append({**dict(r), "days_left": days_left, "overdue": days_left < 0})
    return out


@app.route("/alerts")
def confirmation_due():
    db = get_db()
    today = datetime.date.today()

    due = _rows_with_days_left(db, "probation_end_date", ", date_joined, appraisal_supervisor_username",
                                exclude_if_confirmed=True)
    supervisor_names = {
        r["username"]: r["full_name"]
        for r in db.execute("SELECT username, full_name FROM hr_users").fetchall()
    }
    for r in due:
        r["reports_to"] = supervisor_names.get(r["appraisal_supervisor_username"]) or r["appraisal_supervisor_username"] or "-"
    passport_alerts = _rows_with_days_left(db, "passport_expiry")
    work_permit_alerts = _rows_with_days_left(db, "work_permit_expiry")

    six_months_ago = (today.replace(day=1) - datetime.timedelta(days=183)).isoformat()
    missing = db.execute(
        """SELECT emp_id, full_name, department, position, date_joined
           FROM employees
           WHERE (probation_end_date IS NULL OR probation_end_date = '')
             AND date_joined IS NOT NULL AND date_joined != '' AND date_joined >= ?
             AND (status IS NULL OR status != 'Inactive')
           ORDER BY date_joined"""
        , (six_months_ago,)
    ).fetchall()

    confirmed = db.execute(
        """SELECT emp_id, full_name, department, position, confirmation_date, confirmed_new_salary
           FROM employees WHERE confirmation_date IS NOT NULL AND confirmation_date != ''
           ORDER BY confirmation_date DESC"""
    ).fetchall()

    # Recent self-service profile updates, most recent first - viewing this
    # page marks them all seen (clears the Alerts nav badge), like reading
    # a notification inbox.
    profile_updates = []
    for r in db.execute(
        """SELECT pul.id, pul.emp_id, pul.updated_at, pul.changes, e.full_name FROM profile_update_log pul
           JOIN employees e ON e.emp_id = pul.emp_id
           ORDER BY pul.updated_at DESC LIMIT 50"""
    ).fetchall():
        row = dict(r)
        try:
            row["changes"] = json.loads(row["changes"]) if row["changes"] else []
        except (TypeError, ValueError):
            row["changes"] = []
        profile_updates.append(row)
    db.execute(
        "UPDATE profile_update_log SET hr_viewed_at=? WHERE hr_viewed_at IS NULL",
        (datetime.datetime.now().isoformat(timespec="seconds"),),
    )
    db.commit()

    return render_template("confirmation_due.html", due=due, missing=missing, today=today,
                            passport_alerts=passport_alerts, work_permit_alerts=work_permit_alerts,
                            confirmed=confirmed, profile_updates=profile_updates)


@app.route("/overseas-assignments")
def overseas_assignments_report():
    """One row per employee currently on (or ever put on) an overseas
    assignment, for the Long-Service Appreciation policy: milestone
    status, Work Permit expiry countdown (reused from the Alerts page),
    Home Leave (Malaysia) trip count within the current assignment, and
    the latest Performance Evaluation mark on file. Read-only - editing
    happens on each employee's own Overseas Assignment Log."""
    db = get_db()
    today_iso = datetime.date.today().isoformat()
    try:
        assignments = db.execute(
            """SELECT oa.*, e.full_name, e.department, e.position, e.work_permit_expiry
               FROM overseas_assignments oa JOIN employees e ON e.emp_id = oa.emp_id
               ORDER BY oa.emp_id, oa.start_date DESC"""
        ).fetchall()
    except sqlite3.OperationalError:
        assignments = []
    work_permit_days_left = {r["emp_id"]: r for r in _rows_with_days_left(db, "work_permit_expiry")}

    rows = []
    seen_emp_ids = set()
    for a in assignments:
        if a["emp_id"] in seen_emp_ids:
            continue  # only the most recent assignment per employee (already ORDERed)
        seen_emp_ids.add(a["emp_id"])
        end_for_calc = a["end_date"] or today_iso
        months = _months_elapsed(a["start_date"], end_for_calc)
        milestone = _long_service_milestone(months) if not a["end_date"] else None
        trip_count = 0
        try:
            trip_count = db.execute(
                """SELECT COUNT(*) AS c FROM business_trips
                   WHERE emp_id=? AND notice_type='Home Leave (Malaysia)' AND status='Approved'
                     AND start_date >= ?""",
                (a["emp_id"], a["start_date"]),
            ).fetchone()["c"]
        except sqlite3.OperationalError:
            pass
        latest_eval = None
        try:
            latest_eval = db.execute(
                "SELECT eval_date, mark FROM performance_evaluations WHERE emp_id=? ORDER BY eval_date DESC LIMIT 1",
                (a["emp_id"],),
            ).fetchone()
        except sqlite3.OperationalError:
            pass
        wp = work_permit_days_left.get(a["emp_id"])
        rows.append({
            "emp_id": a["emp_id"], "full_name": a["full_name"], "department": a["department"],
            "position": a["position"], "base": a["base"], "start_date": a["start_date"],
            "end_date": a["end_date"], "ongoing": not a["end_date"], "months_elapsed": months,
            "milestone": milestone, "home_leave_trip_count": trip_count,
            "latest_eval_date": latest_eval["eval_date"] if latest_eval else None,
            "latest_mark": latest_eval["mark"] if latest_eval else None,
            "work_permit_expiry": a["work_permit_expiry"],
            "work_permit_days_left": wp["days_left"] if wp else None,
        })
    return render_template("overseas_assignments_report.html", rows=rows)


@app.route("/confirmation-letter/<emp_id>")
def confirmation_letter(emp_id):
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404

    letter_date_str = request.args.get("letter_date")
    confirm_date_str = (
        request.args.get("confirm_date")
        or emp["confirmation_date"]
        or emp["probation_end_date"]
    )

    today = datetime.date.today()
    letter_date = datetime.date.fromisoformat(letter_date_str) if letter_date_str else today
    confirm_date = datetime.date.fromisoformat(confirm_date_str) if confirm_date_str else today

    hist_row = db.execute(
        """SELECT old_salary, new_salary FROM salary_history
           WHERE emp_id=? AND reason='Confirmation' AND effective_date=?
           ORDER BY recorded_at DESC LIMIT 1""",
        (emp_id, confirm_date.isoformat()),
    ).fetchone()

    new_salary_str = request.args.get("new_salary")
    if new_salary_str:
        new_salary = float(new_salary_str)
    elif hist_row:
        new_salary = hist_row["new_salary"]
    elif emp["confirmed_new_salary"]:
        new_salary = emp["confirmed_new_salary"]
    else:
        new_salary = None
    increment = None
    if new_salary is not None:
        # Basic Salary on the employee record already reflects the *new*
        # salary once Update Salary has been clicked, so the previous salary
        # for this letter has to come from the matching history row instead.
        old_salary = hist_row["old_salary"] if hist_row else emp["basic_salary"]
        increment = {
            "new_salary": new_salary,
            "old_salary": old_salary,
            "amount": round(new_salary - old_salary, 2),
            "pct": round((new_salary - old_salary) / old_salary * 100, 1)
                   if old_salary else None,
        }

    return render_template(
        "confirmation_letter.html", emp=emp,
        letter_date=letter_date, confirm_date=confirm_date, increment=increment,
    )


@app.route("/confirmation-appraisal/<emp_id>")
def confirmation_appraisal(emp_id):
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404

    appraisal_date_str = request.args.get("appraisal_date")
    appraisal_date = (
        datetime.date.fromisoformat(appraisal_date_str) if appraisal_date_str
        else datetime.date.today()
    )

    # Leave & Discipline Records: summed from Attendance across every month
    # from Date Joined through the appraisal date - this app doesn't track
    # warning letters / domestic inquiries / late-ins, so those stay blank
    # for HR to fill in by hand.
    leave_totals = {"mc_days": 0, "ul_days": 0, "absent_days": 0}
    record_from = emp["date_joined"]
    if record_from:
        join_year, join_month = (int(p) for p in record_from.split("-")[:2])
        row = db.execute(
            """SELECT COALESCE(SUM(mc_days),0) AS mc_days, COALESCE(SUM(ul_days),0) AS ul_days,
                      COALESCE(SUM(absent_days),0) AS absent_days
               FROM attendance_monthly WHERE emp_id=?
                 AND (year > ? OR (year = ? AND month >= ?))
                 AND (year < ? OR (year = ? AND month <= ?))""",
            (emp_id, join_year, join_year, join_month,
             appraisal_date.year, appraisal_date.year, appraisal_date.month),
        ).fetchone()
        leave_totals = dict(row)

    # If the immediate superior has already submitted an appraisal online, the official form is printed
    # with it filled in (?appraisal_id=N for a specific one, else the latest submitted Confirmation one;
    # ?blank=1 for the empty form).
    ap, ratings, ap_supervisor = None, {}, ""
    if request.args.get("blank") != "1":
        try:
            if request.args.get("appraisal_id", type=int):
                ap = db.execute("SELECT * FROM appraisals WHERE id=? AND emp_id=?",
                                (request.args.get("appraisal_id", type=int), emp_id)).fetchone()
            else:
                ap = db.execute(
                    """SELECT * FROM appraisals WHERE emp_id=? AND status='Submitted' AND purpose='Confirmation'
                       ORDER BY appraisal_date DESC, id DESC LIMIT 1""", (emp_id,)).fetchone()
        except sqlite3.OperationalError:
            ap = None
    if ap is not None:
        ratings = json.loads(ap["ratings_json"] or "{}")
        sup = db.execute("SELECT full_name FROM hr_users WHERE username=?", (ap["supervisor_username"],)).fetchone()
        ap_supervisor = (sup["full_name"] if sup and sup["full_name"] else ap["supervisor_username"]) or ""
    # ?lang=zh prints the Chinese version; the switch links keep the chosen date / appraisal
    keep = {k: request.args[k] for k in ("appraisal_date", "appraisal_id", "blank") if k in request.args}
    return render_template(
        "confirmation_appraisal.html", emp=emp, appraisal_date=appraisal_date,
        record_from=record_from, leave_totals=leave_totals, ap=ap, ratings=ratings, ap_supervisor=ap_supervisor,
        zh=request.args.get("lang") == "zh",
        en_url=url_for("confirmation_appraisal", emp_id=emp_id, **keep),
        zh_url=url_for("confirmation_appraisal", emp_id=emp_id, lang="zh", **keep),
    )


@app.route("/resignation-letter/<emp_id>")
def resignation_letter(emp_id):
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404

    today = datetime.date.today()

    letter_date_str = request.args.get("letter_date")
    letter_date = datetime.date.fromisoformat(letter_date_str) if letter_date_str else today

    resign_date_str = request.args.get("resignation_date") or emp["resignation_date"]
    resignation_date = datetime.date.fromisoformat(resign_date_str) if resign_date_str else None

    lwd_str = request.args.get("last_working_day") or emp["last_working_day"]
    last_working_day = datetime.date.fromisoformat(lwd_str) if lwd_str else None

    notice_days = None
    if resignation_date and last_working_day:
        notice_days = (last_working_day - resignation_date).days

    def _num(name):
        raw = request.args.get(name)
        return float(raw) if raw else None

    final_salary = _num("final_salary")
    notice_pay = _num("notice_pay")
    leave_days = _num("leave_days")
    deduction_amount = _num("deduction_amount") or 0.0
    deduction_desc = request.args.get("deduction_desc") or ""

    settlement = None
    if final_salary is not None or notice_pay is not None or leave_days is not None or deduction_amount:
        daily_rate = (emp["basic_salary"] or 0) / 26
        leave_amount = round((leave_days or 0) * daily_rate, 2)
        net_amount = round(
            (final_salary or 0) + (notice_pay or 0) + leave_amount - deduction_amount, 2
        )
        settlement = {
            "final_salary": final_salary,
            "notice_pay": notice_pay,
            "leave_days": leave_days,
            "daily_rate": round(daily_rate, 2),
            "leave_amount": leave_amount,
            "deduction_amount": deduction_amount,
            "deduction_desc": deduction_desc,
            "net_amount": net_amount,
        }

    return render_template(
        "resignation_letter.html", emp=emp, letter_date=letter_date,
        resignation_date=resignation_date, last_working_day=last_working_day,
        notice_days=notice_days, settlement=settlement,
    )


@app.route("/cp22a/<emp_id>")
def cp22a_form(emp_id):
    """Reference/data-collection sheet for LHDN's CP22A ('Notification by
    Employer of Cessation of Employment'). Since 1 Jan 2024 LHDN requires
    this to be filed online via the e-SPC service in MyTax
    (mytax.hasil.gov.my), not mailed as a paper form - so this page isn't a
    submittable form itself, just every figure HR needs gathered in one
    place (YTD remuneration/EPF/PCB pulled straight from payroll) to
    transcribe into e-SPC accurately, plus a checklist of what's still
    missing on file (e.g. employee's own tax no., forwarding address)."""
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404

    cessation_date_str = request.args.get("cessation_date") or emp["last_working_day"] or emp["resignation_date"]
    cessation_date = datetime.date.fromisoformat(cessation_date_str) if cessation_date_str else None
    year = cessation_date.year if cessation_date else datetime.date.today().year

    monthly = db.execute(
        """SELECT month, gross_remun, epf_employee, pcb_deducted
           FROM pcb_monthly_record WHERE emp_id=? AND year=? ORDER BY month""",
        (emp_id, year),
    ).fetchall()
    totals = {
        "gross_remun": round(sum(m["gross_remun"] or 0 for m in monthly), 2),
        "epf_employee": round(sum(m["epf_employee"] or 0 for m in monthly), 2),
        "pcb_deducted": round(sum(m["pcb_deducted"] or 0 for m in monthly), 2),
    }

    return render_template(
        "cp22a_form.html", emp=emp, year=year, cessation_date=cessation_date,
        monthly=monthly, totals=totals, today=datetime.date.today(),
    )


@app.route("/hr/pcb-history-template")
def pcb_history_template():
    """Downloadable Excel template for bulk-loading pre-go-live PCB
    year-to-date history (Gross Remuneration, EPF Employee, PCB Deducted)
    per employee per month - needed whenever a company starts using this
    system mid-year, so PCB from the first live month onward is computed
    against accurate YTD figures under LHDN's Computerised Method, and so
    CP22A cessation notices show the full year's figures, not just the
    months actually run in this system."""
    db = get_db()
    employees = db.execute(
        "SELECT emp_id, full_name FROM employees ORDER BY emp_id"
    ).fetchall()
    year = request.args.get("year", type=int) or datetime.date.today().year
    upto_month = request.args.get("upto_month", type=int) or 12

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PCB History"
    ws.append(["YearMonth", "Emp ID", "Full Name (reference only)",
               "Gross Remuneration (RM)", "EPF Employee (RM)", "PCB Deducted (RM)"])
    for month in range(1, upto_month + 1):
        yearmonth = year * 100 + month
        for emp in employees:
            ws.append([yearmonth, emp["emp_id"], emp["full_name"], None, None, None])
    for col_idx, width in enumerate([12, 10, 32, 20, 16, 16], start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return Response(
        buf.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=PCB_History_Template_{year}.xlsx"},
    )


@app.route("/hr/pcb-history-import", methods=["GET", "POST"])
def pcb_history_import():
    error = None
    imported = []
    skipped = []
    if request.method == "POST":
        file = request.files.get("file")
        if not file or not file.filename:
            error = "Please choose a file to upload."
        else:
            try:
                wb = openpyxl.load_workbook(file, data_only=True)
                ws = wb.active
                db = get_db()
                valid_emp_ids = {r["emp_id"] for r in db.execute("SELECT emp_id FROM employees").fetchall()}
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if not row or row[0] is None or row[1] is None:
                        continue
                    yearmonth_raw, emp_id = row[0], str(row[1]).strip()
                    gross, epf, pcb = row[3], row[4], row[5]
                    if gross is None and epf is None and pcb is None:
                        continue  # left blank - not filled in, skip silently
                    if emp_id not in valid_emp_ids:
                        skipped.append(f"{emp_id} / {yearmonth_raw}: unknown Emp ID")
                        continue
                    try:
                        yearmonth = int(yearmonth_raw)
                        year, month = yearmonth // 100, yearmonth % 100
                        if not 1 <= month <= 12:
                            raise ValueError
                    except (TypeError, ValueError):
                        skipped.append(f"{emp_id} / {yearmonth_raw}: invalid YearMonth")
                        continue
                    db.execute(
                        """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
                           VALUES (?,?,?,?,?,?)
                           ON CONFLICT(emp_id, year, month) DO UPDATE SET
                             gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
                             pcb_deducted=excluded.pcb_deducted""",
                        (emp_id, year, month, float(gross or 0), float(epf or 0), float(pcb or 0)),
                    )
                    imported.append(f"{emp_id} {year}-{month:02d}: Gross RM{float(gross or 0):.2f}, "
                                     f"EPF RM{float(epf or 0):.2f}, PCB RM{float(pcb or 0):.2f}")
                db.commit()
            except Exception as exc:
                error = f"Could not read file: {exc}"
    return render_template("pcb_history_import.html", error=error, imported=imported, skipped=skipped)


@app.route("/leave-form")
def leave_application_form():
    db = get_db()
    emp = None
    emp_id = request.args.get("emp_id")
    # ?request_id=N fills the whole form from that leave request (type, dates, days, reason,
    # and the approval result if it has been decided) so it can be printed and signed.
    leave_req = None
    if request.args.get("request_id", type=int):
        leave_req = db.execute("SELECT * FROM leave_requests WHERE id=?", (request.args.get("request_id", type=int),)).fetchone()
        if leave_req is not None:
            emp_id = leave_req["emp_id"]
    if emp_id:
        emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    # Approvers only see forms for the employees assigned to them.
    if emp is not None and session.get("hr_role") == "approver" and emp["leave_approver_username"] != session.get("hr_username"):
        abort(403)

    employees = db.execute(
        "SELECT emp_id, full_name FROM employees WHERE status != 'Inactive' ORDER BY emp_id"
    ).fetchall()

    balances = None
    if emp:
        year = datetime.date.today().year
        totals = db.execute(
            """SELECT COALESCE(SUM(al_days),0) AS al, COALESCE(SUM(mc_days),0) AS mc,
                      COALESCE(SUM(hl_days),0) AS hl
               FROM attendance_monthly WHERE emp_id=? AND year=?""",
            (emp_id, year),
        ).fetchone()
        prorated_al, _al_note = _prorated_al_note(emp, year)
        al_entitlement = prorated_al if prorated_al is not None else (emp["annual_leave_entitlement"] or 0)
        balances = {
            "al": round(al_entitlement + _al_bf_for_year(emp, year) - totals["al"], 2),
            "mc": (emp["mc_entitlement"] or 0) - totals["mc"],
            "hl": (emp["hospitalisation_leave_entitlement"] or 0) - totals["hl"],
        }

    return render_template(
        "leave_application_form.html", emp=emp, employees=employees, balances=balances,
        today=datetime.date.today(), lr=leave_req,
    )


# ---------------- Payroll ----------------

def _stale_payroll_month_redirect(db, year, month):
    """A bookmark, a restored browser tab or a typed address that opens an OLD payroll month
    is sent to the month still to be run. Links clicked inside the app (they carry a Referer),
    and a page reload, are left alone, so Prev/History/Reload still show the month asked for."""
    h = request.headers
    if h.get("Sec-Fetch-Site") != "none" or h.get("Referer") or "max-age=0" in (h.get("Cache-Control") or ""):
        return None
    default = _payroll_default_month(db)
    if (year, month) < default:
        return redirect(url_for("run_payroll", year=default[0], month=default[1]))
    return None


@app.route("/payroll/<int:year>/<int:month>")
def run_payroll(year, month):
    db = get_db()
    stale = _stale_payroll_month_redirect(db, year, month)
    if stale:
        return stale
    emps = employed_this_month(db, year, month)
    results = [payroll_calc.get_payroll_result(db, r["emp_id"], year, month) for r in emps]
    finalized = {
        r["emp_id"] for r in db.execute(
            "SELECT emp_id FROM payroll_runs WHERE year=? AND month=?", (year, month)
        ).fetchall()
    }
    bank_info = {
        r["emp_id"]: {"bank_name": r["bank_name"], "bank_account_no": r["bank_account_no"]}
        for r in db.execute("SELECT emp_id, bank_name, bank_account_no FROM employees").fetchall()
    }
    base_by_emp = {
        r["emp_id"]: r["base"] for r in db.execute("SELECT emp_id, base FROM employees").fetchall()
    }
    totals = {
        k: round(sum(r[k] for r in results), 2)
        for k in ["basic_salary", "unpaid_deduction", "gross_pay", "epf_employee", "epf_employer",
                   "socso_employee", "socso_employer", "eis_employee", "eis_employer", "pcb",
                   "skbbk_employee", "hrd_levy_employer", "other_deduction",
                   "total_deductions", "net_pay"]
    }
    totals["advance_deduction"] = round(sum((r["advance_deduction"] or 0) for r in results), 2)
    totals["hrd_levy_employer"] = _hrd_levy_payable(db, results)   # same as the HRD Corp e-Slip
    base_counts = {b: 0 for b in BASE_OPTIONS}
    for r in results:
        b = base_by_emp.get(r["emp_id"])
        if b in base_counts:
            base_counts[b] += 1
    reopened = db.execute("SELECT reopened_by, reopened_at FROM payroll_reopen WHERE year=? AND month=?",
                          (year, month)).fetchone()
    all_emp_ids = {r["emp_id"] for r in results}
    return render_template("payroll.html", results=results, year=year, month=month,
                            finalized=finalized, totals=totals, bank_info=bank_info,
                            month_locked=bool(finalized) and reopened is None,
                            all_finalized=bool(all_emp_ids) and all_emp_ids <= finalized,
                            reopened=reopened,
                            base_by_emp=base_by_emp, zero_pay_notes=_zero_pay_notes(results),
                            base_options=BASE_OPTIONS, base_counts=base_counts)


PAYROLL_EXPORT_COLUMNS = [
    ("Emp ID", "emp_id"), ("Name", "full_name"), ("Base", "base"), ("Basic", "basic"),
    ("Fixed Allow.", "fixed_allowance"),
    ("OT 1.5h", "ot_hours_1_5"), ("OT 2.0h", "ot_hours_2_0"), ("OT 3.0h", "ot_hours_3_0"),
    ("Total OT", "ot_pay"), ("Transport", "transport_allowance"),
    ("Meal", "meal_allowance"), ("CEWI", "cewi_allowance"), ("Gross", "gross"),
    ("EPF (EE)", "epf_employee"), ("SOCSO (EE)", "socso_employee"),
    ("EIS (EE)", "eis_employee"), ("SKBBK", "skbbk_employee"), ("PCB", "pcb"),
    ("EPF (Er)", "epf_employer"), ("SOCSO (Er)", "socso_employer"),
    ("EIS (Er)", "eis_employer"), ("HRD Levy", "hrd_levy_employer"),
    ("UL Deduction", "unpaid_deduction"), ("Other Ded.", "other_deduction"), ("Salary Advance", "advance_deduction"),
    ("Total Ded.", "total_deduction"), ("NET PAY", "net_pay"), ("I/C", "ic_passport_no"),
    ("Bank", "bank_name"), ("Acct No.", "bank_account_no"),
    ("SOCSO Base", "socso_base"), ("EPF Base", "epf_base"), ("PCB Base", "pcb_base"),
    ("PCB Basic", "pcb_basic"), ("PCB Allow.", "pcb_allow"),   # PCB Base split: basic + OT, and allowances
    ("HRD Base", "hrd_base"),
]


# The department summary uses exactly the numeric columns of the full payroll Excel.
SUMMARY_DEPT_COLUMNS = [
    (label, key) for label, key in PAYROLL_EXPORT_COLUMNS
    if key not in ("emp_id", "full_name", "base", "ic_passport_no", "bank_name", "bank_account_no")
]
SUMMARY_HOUR_KEYS = ("ot_hours_1_5", "ot_hours_2_0", "ot_hours_3_0")


def _summary_row_values(r):
    """One employee's numbers for every SUMMARY_DEPT_COLUMNS key, computed exactly
    as the full payroll Excel export computes them (Basic and Gross before the
    unpaid-leave deduction, Total Ded. including it, and the wage bases)."""
    other = r["other_deduction"] or 0
    socso_base = round((r["gross_pay"] or 0) - other, 2)
    return {
        "basic": round(r["basic_salary"] + (r["unpaid_deduction"] or 0), 2),
        "fixed_allowance": r["fixed_allowance"], "ot_hours_1_5": r["ot_hours_1_5"],
        "ot_hours_2_0": r["ot_hours_2_0"], "ot_hours_3_0": r["ot_hours_3_0"], "ot_pay": r["ot_pay"],
        "transport_allowance": r["transport_allowance"], "meal_allowance": r["meal_allowance"],
        "cewi_allowance": r["cewi_allowance"], "gross": round(r["gross_pay"] + (r["unpaid_deduction"] or 0), 2),
        "epf_employee": r["epf_employee"], "socso_employee": r["socso_employee"],
        "eis_employee": r["eis_employee"], "skbbk_employee": r["skbbk_employee"], "pcb": r["pcb"],
        "epf_employer": r["epf_employer"], "socso_employer": r["socso_employer"],
        "eis_employer": r["eis_employer"], "hrd_levy_employer": r["hrd_levy_employer"],
        "unpaid_deduction": r["unpaid_deduction"] or 0, "other_deduction": other,
        "advance_deduction": r["advance_deduction"] or 0,
        "total_deduction": round(r["total_deductions"] + (r["unpaid_deduction"] or 0), 2),
        "net_pay": r["net_pay"], "socso_base": socso_base,
        "epf_base": round((r["gross_pay"] or 0) - (r["ot_pay"] or 0) - (r["transport_allowance"] or 0) - other, 2),
        "pcb_base": socso_base,
        "hrd_base": round(r["gross_pay"] or 0, 2),   # the wage the 1% HRD levy is charged on
        "pcb_basic": round((r["basic_salary"] or 0) + (r["ot_pay"] or 0), 2),
        "pcb_allow": round(socso_base - ((r["basic_salary"] or 0) + (r["ot_pay"] or 0)), 2),
    }


@app.route("/payroll/<int:year>/<int:month>/export")
def payroll_export(year, month):
    """Same figures/columns shown on the Run Payroll page, as a downloadable
    .xlsx - built from the same get_payroll_result() calls so it can never
    drift from what's on screen (frozen for finalized months, live preview
    otherwise, exactly like the page itself)."""
    db = get_db()
    emps = employed_this_month(db, year, month)
    results = [payroll_calc.get_payroll_result(db, r["emp_id"], year, month) for r in emps]
    bank_info = {
        r["emp_id"]: {
            "bank_name": r["bank_name"], "bank_account_no": r["bank_account_no"],
            "ic_passport_no": r["ic_passport_no"], "base": r["base"],
        }
        for r in db.execute(
            "SELECT emp_id, bank_name, bank_account_no, ic_passport_no, base FROM employees"
        ).fetchall()
    }

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{MONTH_NAMES[month]} {year}"[:31]

    ws.cell(row=1, column=1, value="TIANMA PRECISION SDN BHD").font = Font(bold=True, size=16)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(PAYROLL_EXPORT_COLUMNS))

    ws.cell(row=2, column=1, value=f"Payroll: {year:04d}{month:02d} End Month").font = Font(bold=True, size=14)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(PAYROLL_EXPORT_COLUMNS))

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1D4ED8")
    for col_idx, (label, _) in enumerate(PAYROLL_EXPORT_COLUMNS, start=1):
        cell = ws.cell(row=3, column=col_idx, value=label)
        cell.font = header_font
        cell.fill = header_fill

    money_cols = {"Basic", "Fixed Allow.", "Total OT", "Transport", "Meal", "CEWI",
                  "Gross", "EPF (EE)", "EPF (Er)", "SOCSO (EE)", "SOCSO (Er)", "EIS (EE)",
                  "EIS (Er)", "PCB", "SKBBK", "HRD Levy", "UL Deduction", "Other Ded.",
                  "Salary Advance", "Total Ded.", "NET PAY", "SOCSO Base", "EPF Base", "PCB Base", "PCB Basic", "PCB Allow.", "HRD Base"}

    # Staff with RM0 net pay (e.g. a whole month of unpaid leave) are listed
    # directly UNDER the TOTAL row and are not part of it; everyone else keeps
    # their usual Emp ID order above it.
    paid_results = [r for r in results if (r["net_pay"] or 0) > 0]
    zero_results = [r for r in results if (r["net_pay"] or 0) <= 0]

    def write_staff_row(r, row_idx):
        socso_base = round((r["gross_pay"] or 0) - (r["other_deduction"] or 0), 2)
        epf_base = round(
            (r["gross_pay"] or 0) - (r["ot_pay"] or 0) - (r["transport_allowance"] or 0)
            - (r["other_deduction"] or 0), 2
        )
        row = {
            "emp_id": r["emp_id"], "full_name": r["full_name"],
            "base": bank_info.get(r["emp_id"], {}).get("base") or "",
            "basic": round(r["basic_salary"] + (r["unpaid_deduction"] or 0), 2),
            "fixed_allowance": r["fixed_allowance"], "variable_allowance": r["variable_allowance"],
            "ot_hours_1_5": r["ot_hours_1_5"], "ot_hours_2_0": r["ot_hours_2_0"],
            "ot_hours_3_0": r["ot_hours_3_0"], "ot_hourly_rate": round(r["ot_hourly_rate"], 4),
            "ot_pay": r["ot_pay"], "transport_allowance": r["transport_allowance"],
            "meal_allowance": r["meal_allowance"], "cewi_allowance": r["cewi_allowance"],
            "gross": round(r["gross_pay"] + (r["unpaid_deduction"] or 0), 2),
            "epf_employee": r["epf_employee"], "epf_employer": r["epf_employer"],
            "socso_employee": r["socso_employee"], "socso_employer": r["socso_employer"],
            "eis_employee": r["eis_employee"], "eis_employer": r["eis_employer"], "pcb": r["pcb"],
            "skbbk_employee": r["skbbk_employee"], "hrd_levy_employer": r["hrd_levy_employer"],
            "unpaid_deduction": r["unpaid_deduction"] or 0, "other_deduction": r["other_deduction"],
            "advance_deduction": r["advance_deduction"] or 0,
            "total_deduction": round(r["total_deductions"] + (r["unpaid_deduction"] or 0), 2),
            "net_pay": r["net_pay"],
            "socso_base": socso_base, "epf_base": epf_base, "pcb_base": socso_base,
            "hrd_base": round(r["gross_pay"] or 0, 2),
            "pcb_basic": round((r["basic_salary"] or 0) + (r["ot_pay"] or 0), 2),
            "pcb_allow": round(socso_base - ((r["basic_salary"] or 0) + (r["ot_pay"] or 0)), 2),
            "ic_passport_no": bank_info.get(r["emp_id"], {}).get("ic_passport_no") or "",
            "bank_name": bank_info.get(r["emp_id"], {}).get("bank_name") or "",
            "bank_account_no": bank_info.get(r["emp_id"], {}).get("bank_account_no") or "",
        }
        for col_idx, (label, key) in enumerate(PAYROLL_EXPORT_COLUMNS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=row[key])
            if label in money_cols:
                cell.number_format = "#,##0.00"

    row_idx = 4
    for r in paid_results:
        write_staff_row(r, row_idx)
        row_idx += 1

    totals = {
        k: round(sum(r[k] for r in paid_results), 2)
        for k in ["gross_pay", "basic_salary", "fixed_allowance", "ot_hours_1_5", "ot_hours_2_0",
                   "ot_hours_3_0", "ot_pay", "transport_allowance", "meal_allowance", "cewi_allowance",
                   "epf_employee", "epf_employer", "socso_employee", "socso_employer",
                   "eis_employee", "eis_employer", "pcb", "skbbk_employee", "hrd_levy_employer",
                   "unpaid_deduction", "other_deduction", "total_deductions", "net_pay"]
    }
    totals["advance_deduction"] = round(sum((r["advance_deduction"] or 0) for r in paid_results), 2)
    total_row = {
        "emp_id": "TOTAL", "full_name": "", "base": "",
        "basic": round(totals["basic_salary"] + totals["unpaid_deduction"], 2),
        "fixed_allowance": totals["fixed_allowance"],
        "ot_hours_1_5": totals["ot_hours_1_5"], "ot_hours_2_0": totals["ot_hours_2_0"],
        "ot_hours_3_0": totals["ot_hours_3_0"],
        "ot_pay": totals["ot_pay"], "transport_allowance": totals["transport_allowance"],
        "meal_allowance": totals["meal_allowance"],
        "cewi_allowance": totals["cewi_allowance"], "gross": round(totals["gross_pay"] + totals["unpaid_deduction"], 2),
        "epf_employee": totals["epf_employee"], "epf_employer": totals["epf_employer"],
        "socso_employee": totals["socso_employee"], "socso_employer": totals["socso_employer"],
        "eis_employee": totals["eis_employee"], "eis_employer": totals["eis_employer"],
        "pcb": totals["pcb"], "skbbk_employee": totals["skbbk_employee"],
        "hrd_levy_employer": _hrd_levy_payable(db, paid_results), "unpaid_deduction": totals["unpaid_deduction"],
        "other_deduction": totals["other_deduction"], "advance_deduction": totals["advance_deduction"],
        "total_deduction": round(totals["total_deductions"] + totals["unpaid_deduction"], 2),
        "net_pay": totals["net_pay"], "ic_passport_no": "", "bank_name": "", "bank_account_no": "",
        "socso_base": round(totals["gross_pay"] - totals["other_deduction"], 2),
        "epf_base": round(
            totals["gross_pay"] - totals["ot_pay"] - totals["transport_allowance"]
            - totals["other_deduction"], 2
        ),
        "pcb_base": round(totals["gross_pay"] - totals["other_deduction"], 2),
        "hrd_base": round(totals["gross_pay"], 2),
        "pcb_basic": round(totals["basic_salary"] + totals["ot_pay"], 2),
        "pcb_allow": round(totals["gross_pay"] - totals["other_deduction"] - totals["basic_salary"] - totals["ot_pay"], 2),
    }
    for col_idx, (label, key) in enumerate(PAYROLL_EXPORT_COLUMNS, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=total_row[key])
        cell.font = Font(bold=True)
        if label in money_cols and total_row[key] != "":
            cell.number_format = "#,##0.00"

    # RM0 net-pay staff get their own block under TOTAL, outside it: a heading,
    # the "why RM0" notes, then their rows.
    if zero_results:
        row_idx += 2
        ws.cell(row=row_idx, column=1,
                value=f"Payroll: {year:04d}{month:02d} End Month (NETPAY ZERO)").font = Font(bold=True)
        row_idx += 1
        for note in _zero_pay_notes(results):
            ws.cell(row=row_idx, column=1, value=note).font = Font(italic=True, color="B45309")
            row_idx += 1
        for r in zero_results:
            write_staff_row(r, row_idx)
            row_idx += 1
        row_idx -= 1

    totals["hrd_levy_payable"] = _hrd_levy_payable(db, paid_results)
    last_row = _add_headcount_block(ws, row_idx + 2, totals, len(results), len(paid_results))
    last_row = _add_wage_base_composition_block(ws, last_row + 2, results)
    _add_cewi_remark(ws, last_row + 2, db)

    ws.freeze_panes = "C4"
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 26
    for col_idx in range(3, len(PAYROLL_EXPORT_COLUMNS) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 12
    _set_a4_one_page(ws)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Payroll_{MONTH_NAMES[month]}_{year}.xlsx"
    return Response(
        buf.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


def _payroll_summary_data(db, year, month):
    emps = employed_this_month(db, year, month)
    results = [payroll_calc.get_payroll_result(db, r["emp_id"], year, month) for r in emps]
    bank_info = {
        r["emp_id"]: {"bank_name": r["bank_name"], "bank_account_no": r["bank_account_no"]}
        for r in db.execute("SELECT emp_id, bank_name, bank_account_no FROM employees").fetchall()
    }
    base_by_emp = {
        r["emp_id"]: r["base"] for r in db.execute("SELECT emp_id, base FROM employees").fetchall()
    }
    dept_by_emp = {
        r["emp_id"]: (r["department"] or "").strip().upper()
        for r in db.execute("SELECT emp_id, department FROM employees").fetchall()
    }
    for r in results:
        r["department"] = dept_by_emp.get(r["emp_id"]) or "NO DEPARTMENT SET"
        r["basic"] = round(r["basic_salary"] + (r["unpaid_deduction"] or 0), 2)
        r["total_allowance"] = round(
            (r["fixed_allowance"] or 0) + (r["variable_allowance"] or 0)
            + (r["transport_allowance"] or 0) + (r["meal_allowance"] or 0) + (r["cewi_allowance"] or 0), 2)
        r["bank_name"] = bank_info.get(r["emp_id"], {}).get("bank_name") or ""
        r["bank_account_no"] = bank_info.get(r["emp_id"], {}).get("bank_account_no") or ""
        r["base"] = base_by_emp.get(r["emp_id"])
        r["zero_pay"] = (r["net_pay"] or 0) <= 0
    # RM0 net-pay staff are listed under the TOTAL row and are not part of it.
    paid_results = [r for r in results if not r["zero_pay"]]
    results = paid_results + [r for r in results if r["zero_pay"]]
    totals = {
        k: round(sum(r[k] for r in paid_results), 2)
        for k in ["basic", "total_allowance", "ot_pay", "gross_pay", "epf_employee", "epf_employer",
                   "socso_employee", "socso_employer", "eis_employee", "eis_employer", "pcb",
                   "skbbk_employee", "hrd_levy_employer", "total_deductions", "net_pay"]
    }
    # The same figures per department (paid staff only, so the department rows add
    # up to the TOTAL row) - used by the Totals Only report.
    keys = [k for _, k in SUMMARY_DEPT_COLUMNS]
    by_department = {}
    grand = {k: 0.0 for k in keys}
    for r in paid_results:
        vals = _summary_row_values(r)
        d = by_department.setdefault(r["department"], {"name": r["department"], "count": 0, **{k: 0.0 for k in keys}})
        d["count"] += 1
        for k in keys:
            d[k] = round(d[k] + (vals[k] or 0), 2)
            grand[k] = round(grand[k] + (vals[k] or 0), 2)
    totals.update(grand)   # same figures as the TOTAL row of the full payroll Excel
    # HRD total = the e-Slip figure (rate x total wages, rounded once).
    totals["hrd_levy_employer"] = _hrd_levy_payable(db, paid_results)
    totals["by_department"] = sorted(
        by_department.values(), key=lambda d: (d["name"] == "NO DEPARTMENT SET", d["name"]))
    return results, totals


def _zero_pay_notes(results):
    """Flags anyone whose Net Pay is RM0 (or less) because Unpaid Leave/Absent
    covered the whole month, so a report reader doesn't mistake it for a
    data error. Data-driven off whatever's actually in payroll this run,
    not a fixed list of names/months."""
    notes = []
    for r in results:
        if (r["net_pay"] or 0) <= 0 and (r["unpaid_days"] or 0) > 0:
            notes.append(
                f"{r['emp_id']} ({r['full_name']}) shows RM0.00 pay due to "
                f"{r['unpaid_days']:g} day(s) Unpaid Leave/Absence this month."
            )
    return notes


@app.route("/payroll/<int:year>/<int:month>/summary")
def payroll_summary(year, month):
    results, totals = _payroll_summary_data(get_db(), year, month)
    totals_only = request.args.get("totals_only") == "1"
    return render_template("payroll_summary.html", results=results, totals_only=totals_only,
                            year=year, month=month, totals=totals,
                            summary_columns=SUMMARY_DEPT_COLUMNS, hour_keys=SUMMARY_HOUR_KEYS,
                            zero_pay_notes=_zero_pay_notes(results))


@app.route("/payroll/<int:year>/<int:month>/summary/view")
def payroll_summary_view(year, month):
    results, totals = _payroll_summary_data(get_db(), year, month)
    totals_only = request.args.get("totals_only") == "1"
    return render_template("payroll_summary_view.html", results=results, totals_only=totals_only,
                            year=year, month=month, totals=totals,
                            summary_columns=SUMMARY_DEPT_COLUMNS, hour_keys=SUMMARY_HOUR_KEYS,
                            zero_pay_notes=_zero_pay_notes(results))


PAYROLL_SUMMARY_EXPORT_COLUMNS = [
    ("Emp ID", "emp_id"), ("Name", "full_name"), ("Basic", "basic"),
    ("Total Allowance", "total_allowance"),
    ("Total OT", "ot_pay"), ("Gross Pay", "gross_pay"),
    ("EPF (Emp)", "epf_employee"), ("SOCSO (Emp)", "socso_employee"),
    ("EIS (Emp)", "eis_employee"), ("SKBBK", "skbbk_employee"), ("PCB", "pcb"),
    ("EPF (Er)", "epf_employer"), ("SOCSO (Er)", "socso_employer"),
    ("EIS (Er)", "eis_employer"), ("HRD Levy", "hrd_levy_employer"),
    ("Total Ded.", "total_deductions"),
    ("NET PAY", "net_pay"), ("Bank", "bank_name"), ("Acct No.", "bank_account_no"),
]


@app.route("/payroll/<int:year>/<int:month>/summary/export")
def payroll_summary_export(year, month):
    db = get_db()
    results, totals = _payroll_summary_data(db, year, month)
    columns = [("Department", "dept_label")] + SUMMARY_DEPT_COLUMNS
    paid_results = [r for r in results if not r["zero_pay"]]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{MONTH_NAMES[month]} {year} Summary"[:31]

    ws.cell(row=1, column=1, value="TIANMA PRECISION SDN BHD").font = Font(bold=True, size=16)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(columns))

    ws.cell(row=2, column=1, value=f"Payroll Summary by Department: {year:04d}{month:02d} End Month").font = Font(bold=True, size=14)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(columns))

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1D4ED8")
    for col_idx, (label, _) in enumerate(columns, start=1):
        cell = ws.cell(row=3, column=col_idx, value=label)
        cell.font = header_font
        cell.fill = header_fill

    def write_values(row_idx, label, values, bold=False):
        cell = ws.cell(row=row_idx, column=1, value=label)
        if bold:
            cell.font = Font(bold=True)
        for col_idx, (_lbl, key) in enumerate(columns[1:], start=2):
            c = ws.cell(row=row_idx, column=col_idx, value=values[key])
            c.number_format = "General" if key in SUMMARY_HOUR_KEYS else "#,##0.00"
            if bold:
                c.font = Font(bold=True)

    row_idx = 4
    for d in totals["by_department"]:
        write_values(row_idx, f"{d['name']} ({d['count']})", d)
        row_idx += 1
    totals["hrd_levy_payable"] = _hrd_levy_payable(db, paid_results)
    write_values(row_idx, f"TOTAL ({len(paid_results)} employees)",
                 dict(totals, hrd_levy_employer=totals["hrd_levy_payable"]), bold=True)

    last_row = _add_headcount_block(ws, row_idx + 2, totals, len(results), len(paid_results))
    last_row = _add_wage_base_composition_block(ws, last_row + 2, results)
    notes_last_row = _add_zero_pay_notes(ws, last_row + 2, _zero_pay_notes(results))
    _add_cewi_remark(ws, max(notes_last_row, last_row) + 2, db)

    ws.column_dimensions["A"].width = 26
    for col_idx in range(2, len(columns) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 12
    ws.freeze_panes = "B4"
    _set_a4_one_page(ws)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Payroll_Summary_by_Department_{MONTH_NAMES[month]}_{year}.xlsx"
    return Response(
        buf.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


def _save_finalized_payroll(db, emp_id, year, month, now):
    """Calculates one employee's month and saves it as that month's finalized payroll_runs row (and the PCB
    record). Used by Finalize and by the per-person overrides."""
    result = payroll_calc.calculate_payroll(db, emp_id, year, month)
    db.execute(
        """INSERT INTO payroll_runs (
            emp_id, year, month, basic_salary, fixed_allowance, variable_allowance,
            working_days_in_month, days_worked, paid_leave_days, unpaid_days, unpaid_deduction,
            ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_pay_1_5, ot_pay_2_0, ot_pay_3_0,
            ot_hourly_rate, ot_pay, days_employed, prorate_factor, transport_allowance,
            meal_allowance, cewi_allowance, gross_pay, epf_employee, additional_epf_employee,
            epf_employer, socso_employee, socso_employer, eis_employee, eis_employer, pcb,
            skbbk_employee, hrd_levy_employer, other_deduction, other_deduction_desc,
            total_deductions, net_pay, finalized_at, advance_deduction
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(emp_id, year, month) DO UPDATE SET
            basic_salary=excluded.basic_salary, fixed_allowance=excluded.fixed_allowance,
            variable_allowance=excluded.variable_allowance,
            working_days_in_month=excluded.working_days_in_month,
            days_worked=excluded.days_worked, paid_leave_days=excluded.paid_leave_days,
            unpaid_days=excluded.unpaid_days, unpaid_deduction=excluded.unpaid_deduction,
            ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
            ot_hours_3_0=excluded.ot_hours_3_0, ot_pay_1_5=excluded.ot_pay_1_5,
            ot_pay_2_0=excluded.ot_pay_2_0, ot_pay_3_0=excluded.ot_pay_3_0,
            ot_hourly_rate=excluded.ot_hourly_rate, ot_pay=excluded.ot_pay,
            days_employed=excluded.days_employed, prorate_factor=excluded.prorate_factor,
            transport_allowance=excluded.transport_allowance,
            meal_allowance=excluded.meal_allowance, cewi_allowance=excluded.cewi_allowance,
            gross_pay=excluded.gross_pay, net_pay=excluded.net_pay,
            pcb=excluded.pcb, epf_employee=excluded.epf_employee,
            additional_epf_employee=excluded.additional_epf_employee,
            epf_employer=excluded.epf_employer, socso_employee=excluded.socso_employee,
            socso_employer=excluded.socso_employer, eis_employee=excluded.eis_employee,
            eis_employer=excluded.eis_employer, skbbk_employee=excluded.skbbk_employee,
            hrd_levy_employer=excluded.hrd_levy_employer,
            other_deduction=excluded.other_deduction, other_deduction_desc=excluded.other_deduction_desc,
            total_deductions=excluded.total_deductions, finalized_at=excluded.finalized_at,
            advance_deduction=excluded.advance_deduction""",
        (
            result["emp_id"], year, month, result["basic_salary"], result["fixed_allowance"],
            result["variable_allowance"], result["working_days_in_month"],
            result["working_days_in_month"] - result["unpaid_days"] - result["paid_leave_days"],
            result["paid_leave_days"], result["unpaid_days"], result["unpaid_deduction"],
            result["ot_hours_1_5"], result["ot_hours_2_0"], result["ot_hours_3_0"],
            result["ot_pay_1_5"], result["ot_pay_2_0"], result["ot_pay_3_0"],
            result["ot_hourly_rate"], result["ot_pay"], result["days_employed"], result["prorate_factor"],
            result["transport_allowance"], result["meal_allowance"], result["cewi_allowance"],
            result["gross_pay"], result["epf_employee"], result["additional_epf_employee"],
            result["epf_employer"],
            result["socso_employee"], result["socso_employer"], result["eis_employee"],
            result["eis_employer"], result["pcb"], result["skbbk_employee"],
            result["hrd_levy_employer"], result["other_deduction"], result["other_deduction_desc"],
            result["total_deductions"], result["net_pay"], now, result["advance_deduction"],
        ),
    )
    db.execute(
        """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
           VALUES (?,?,?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET
             gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
             pcb_deducted=excluded.pcb_deducted""",
        (result["emp_id"], year, month, result["gross_pay"], result["epf_employee"], result["pcb"]),
    )


@app.route("/payroll/<int:year>/<int:month>/finalize", methods=["POST"])
def finalize_payroll(year, month):
    db = get_db()
    emps = employed_this_month(db, year, month)
    now = datetime.datetime.now().isoformat(timespec="seconds")
    newly_finalized = 0
    for r in emps:
        if _payroll_locked(db, r["emp_id"], year, month):
            continue  # already finalized and locked - never overwrite a payroll that is done
        newly_finalized += 1
        _save_finalized_payroll(db, r["emp_id"], year, month, now)
    if request.form.get("lock") == "1":
        db.execute("DELETE FROM payroll_reopen WHERE year=? AND month=?", (year, month))  # now locked
    elif newly_finalized:
        # Finalizing saves the figures but does NOT lock the month - the lock is a separate, deliberate click
        # (Lock this month), so attendance can still be corrected after a first run.
        db.execute(
            "INSERT OR IGNORE INTO payroll_reopen (year, month, reopened_by, reopened_at) VALUES (?,?,?,?)",
            (year, month, "not locked yet", datetime.datetime.now().isoformat(timespec="seconds")),
        )
    db.commit()
    return redirect(url_for("run_payroll", year=year, month=month))


@app.route("/payroll/<int:year>/<int:month>/reopen", methods=["POST"])
def reopen_payroll(year, month):
    """Admin only: lifts the lock on a finalized month so attendance can be corrected. Nothing is deleted; the
    month locks again as soon as it is finalized again."""
    if session.get("hr_role") != "admin":
        abort(403)
    db = get_db()
    db.execute(
        "INSERT OR REPLACE INTO payroll_reopen (year, month, reopened_by, reopened_at) VALUES (?,?,?,?)",
        (year, month, session.get("hr_username"), datetime.datetime.now().isoformat(timespec="seconds")),
    )
    db.commit()
    return redirect(url_for("run_payroll", year=year, month=month))


@app.route("/payroll/<int:year>/<int:month>/relock", methods=["POST"])
def relock_payroll(year, month):
    if session.get("hr_role") != "admin":
        abort(403)
    db = get_db()
    db.execute("DELETE FROM payroll_reopen WHERE year=? AND month=?", (year, month))
    db.commit()
    return redirect(url_for("run_payroll", year=year, month=month))


# PERKESO's official fixed-width text file layout for combined SOCSO + EIS +
# SKBBK contribution submission via the ASSIST Portal (v2.0, 13 Feb 2026 -
# https://www.perkeso.gov.my/images/panduan/280722_-_TEXTFILE_STRUCTURE_FOR_COMBINE_CONTRIBUTION_V1.pdf).
# One 278-character line per employee, no header/footer, plain ASCII.
# Numeric fields are amounts in CENTS (no decimal point), right-justified,
# zero-padded; alphanumeric fields are left-justified, space-padded.
SOCSO_EIS_EMPLOYER_MYCOID = "202301036641"  # Company's registered no. (see letterhead)
SOCSO_EIS_EMPLOYER_CODE = "E1102131652V"     # PERKESO Employer Code, from the ASSIST Portal


def _pad_left(value, width):
    """Alphanumeric field: left-justified, space-padded, truncated if too long."""
    return str(value or "")[:width].ljust(width)


def _pad_num(cents, width):
    """Numeric field: right-justified, zero-padded amount in cents."""
    return str(int(round(cents)))[:width].rjust(width, "0")


# OCBC Velocity "Giro Payment With Check ID (MY)" fixed-width file format
# for bulk salary crediting (last modified 1 Oct 2013, OCBC business
# banking spec). Three record types, each padded to exactly 480 chars:
# Header (01, once), Detail (02, one per employee), Trailer (03, once).
# Receiving FI ID is each payee bank's 9-digit IBG routing number, from
# OCBC's own "IBG Product Offering and Account Structure" reference
# (effective 27 Oct 2023) - NOT a SWIFT/BIC code (an earlier version of
# this mapping used Rentas BIC codes like "OCBCMYKL" here instead, which
# OCBC rejected as an incorrect bank code for payroll submission).
BANK_FI_CODES = {
    "MBB": "100002270", "MAYBANK": "100002270",
    "CIMB": "100002050", "CIMB BANK": "100002050",
    "PBB": "100002335", "PUBLIC BANK": "100002335",
    "RHB": "100002186", "RHB BANK": "100002186",
    "HLB": "100002241", "HONG LEONG": "100002241", "HONG LEONG BANK": "100002241",
    "AMBANK": "100002089", "AM BANK": "100002089",
    "OCBC": "100002296", "OCBC BANK": "100002296",
    "B.ISLAM": "100002458", "BANK ISLAM": "100002458",
    "B.MUAMALAT": "100003415", "BANK MUAMALAT": "100003415",
    "AFFIN": "100002322", "AFFIN BANK": "100002322",
    "ALLIANCE": "100002128", "ALLIANCE BANK": "100002128",
    "BANK RAKYAT": "100016020",
    "BSN": "100016017",
    "HSBC": "100002225",
    "STANDARD CHARTERED": "100002144",
    "UOB": "100002267",
    # Islamic banks share their parent bank's routing number on the same OCBC sheet.
    "PUBLIC ISLAMIC BANK": "100002335", "PUBLIC ISLAMIC BANK BERHAD": "100002335",
    "PUBLIC BANK ISLAMIC": "100002335", "PIBB": "100002335",
    "MAYBANK ISLAMIC": "100002270", "CIMB ISLAMIC": "100002050", "CIMB ISLAMIC BANK": "100002050",
    "RHB ISLAMIC": "100002186", "RHB ISLAMIC BANK": "100002186",
    "HONG LEONG ISLAMIC": "100002241", "HONG LEONG ISLAMIC BANK": "100002241",
    "AMISLAMIC": "100002089", "AMISLAMIC BANK": "100002089",
    "AFFIN ISLAMIC": "100002322", "AFFIN ISLAMIC BANK": "100002322",
    "ALLIANCE ISLAMIC": "100002128", "ALLIANCE ISLAMIC BANK": "100002128",
    "OCBC AL-AMIN": "100002296", "OCBC AL-AMIN BANK": "100002296",
}

OCBC_BANK_FILE_FIELDS = [
    ("ocbc_branch_code", "OCBC Branch No. (5 digits, e.g. 00701)"),
    ("ocbc_company_cif", 'Company CIF# (leave blank to default to "A999999")'),
    ("ocbc_company_account_no", "Company OCBC Account No. (salary is debited from this account)"),
]


def get_ocbc_bank_file_settings(db):
    rows = {r["key"]: r["value"] for r in db.execute(
        "SELECT key, value FROM payroll_settings WHERE key IN ({})".format(
            ",".join("?" * len(OCBC_BANK_FILE_FIELDS))
        ),
        [k for k, _ in OCBC_BANK_FILE_FIELDS],
    ).fetchall()}
    return {k: rows.get(k) or "" for k, _ in OCBC_BANK_FILE_FIELDS}


def _build_ocbc_giro_file(db, year, month, value_date, consume_tape_id=True, payees=None,
                          txn_desc="SALARY", batch_ref=None):
    """Builds the OCBC Velocity "Giro Payment With Check ID (MY)" bulk
    payment file content for a month's payroll (net pay), plus the list of
    employees skipped for missing/unrecognised bank details. Set
    consume_tape_id=False for a preview (review page) so looking at the
    file doesn't burn a Tape Id that a real download would then also need -
    Tape Id only has to be unique per value date, and the review page may
    be viewed more than once before an actual download happens.
    payees: instead of the month's net pay, pay these rows (each with emp_id,
    full_name, bank_name, bank_account_no, ic_passport_no and net_pay = the
    amount), e.g. salary advances; txn_desc/batch_ref label the payment."""
    settings = get_ocbc_bank_file_settings(db)
    if payees is not None:
        rows = payees
    else:
        rows = db.execute(
            """SELECT pr.*, e.full_name, e.bank_name, e.bank_account_no, e.ic_passport_no
               FROM payroll_runs pr JOIN employees e ON e.emp_id = pr.emp_id
               WHERE pr.year=? AND pr.month=? AND pr.net_pay > 0 ORDER BY pr.emp_id""",
            (year, month),
        ).fetchall()

    skipped = []
    details = []
    total_cents = 0
    for r in rows:
        bank_key = (r["bank_name"] or "").strip().upper()
        fi_id = BANK_FI_CODES.get(bank_key)
        if not r["bank_account_no"] or not fi_id:
            skipped.append({"emp_id": r["emp_id"], "full_name": r["full_name"],
                             "bank_name": r["bank_name"], "reason": "no bank account on file"
                             if not r["bank_account_no"] else f"bank '{r['bank_name']}' not recognised"})
            continue
        ic = r["ic_passport_no"] or ""
        new_ic = ic if ic.isdigit() and len(ic) <= 12 else ""
        amount_cents = int(round((r["net_pay"] or 0) * 100))
        total_cents += amount_cents
        details.append(
            "02"
            + _pad_left(r["bank_account_no"], 20)
            + _pad_num(amount_cents, 17)
            + "C"
            + _pad_left(new_ic, 12)
            + _pad_left("", 8)          # Old IC No. - not tracked separately
            + _pad_left(txn_desc, 20)   # Txn description/Recipient's Reference
            + _pad_left("", 20)         # Business Registration No.
            + _pad_left("", 20)         # Reference Number/Other Payment Details
            + _pad_left(fi_id, 9)       # Receiving FI ID
            + _pad_left(r["full_name"], 22)
            + _pad_left("", 20)         # Police/Army ID/Passport no.
            + _pad_left("", 1)          # Send Advice Via
            + _pad_left("", 50)         # E-mail
            + _pad_left("", 24)         # Fax No.
            + _pad_left("N", 1)         # Require ID Check
            + _pad_left("", 233)        # Filler
        )

    if consume_tape_id:
        seq_row = db.execute("SELECT value FROM payroll_settings WHERE key='ocbc_next_tape_id'").fetchone()
        tape_id = (int(seq_row["value"]) if seq_row else 0) + 1
        db.execute(
            """INSERT INTO payroll_settings (key, value) VALUES ('ocbc_next_tape_id', ?)
               ON CONFLICT(key) DO UPDATE SET value=excluded.value""",
            (str(tape_id),),
        )
        db.commit()
    else:
        seq_row = db.execute("SELECT value FROM payroll_settings WHERE key='ocbc_next_tape_id'").fetchone()
        tape_id = (int(seq_row["value"]) if seq_row else 0) + 1

    vd_year, vd_month, vd_day = value_date.split("-")
    crediting_date = vd_day + vd_month + vd_year  # DDMMCCYY
    header = (
        "01"
        + _pad_num(tape_id, 3)
        + str(settings["ocbc_branch_code"]).strip().rjust(5, "0")[-5:]
        + _pad_left(settings["ocbc_company_cif"] or "A999999", 20)
        + _pad_left(get_employer_info(db)["company_name"], 30)
        + str(settings["ocbc_company_account_no"]).strip().rjust(20, "0")[-20:]
        + "D"
        + "N"
        + crediting_date
        + _pad_left("", 40)
        + _pad_left(batch_ref or f"SALARY {month:02d}{year:04d}", 16)
        + _pad_left("", 334)
    )
    trailer = (
        "03"
        + _pad_num(len(details), 6)
        + _pad_num(total_cents, 19)
        + _pad_left("", 453)
    )
    content = "\r\n".join([header] + details + [trailer]) + "\r\n" if details else ""
    return content, skipped, len(details), total_cents


@app.route("/payroll/<int:year>/<int:month>/ocbc-payment-file")
def ocbc_payment_file(year, month):
    """Review page before downloading the OCBC bulk payment file - shows
    how many employees will be paid, the total amount, and (crucially)
    lists anyone skipped for missing/unrecognised bank details, so that
    doesn't silently happen unnoticed. The actual download is a separate
    route/click so viewing this page never consumes a Tape Id."""
    db = get_db()
    settings = get_ocbc_bank_file_settings(db)
    if not settings["ocbc_branch_code"] or not settings["ocbc_company_account_no"]:
        return ("OCBC bank file settings are incomplete - fill in the Branch No. and "
                "Company Account No. under Settings first."), 400
    value_date = request.args.get("value_date") or _default_value_date(year, month)
    _content, skipped, count, total_cents = _build_ocbc_giro_file(db, year, month, value_date, consume_tape_id=False)
    if count == 0:
        return "No employees with recognised bank details to pay for this month.", 400
    return render_template("ocbc_payment_file_review.html", year=year, month=month,
                            value_date=value_date, skipped=skipped, count=count,
                            total_amount=total_cents / 100, today_iso=datetime.datetime.now(MYT).date().isoformat())


@app.route("/payroll/<int:year>/<int:month>/ocbc-payment-file/download")
def ocbc_payment_file_download(year, month):
    """Actually generates and downloads the OCBC bulk payment file - upload
    it under Transactions > File Upload > GIRO Payroll Check ID (MY) in
    Velocity, then have your Authoriser approve it there."""
    db = get_db()
    settings = get_ocbc_bank_file_settings(db)
    if not settings["ocbc_branch_code"] or not settings["ocbc_company_account_no"]:
        return ("OCBC bank file settings are incomplete - fill in the Branch No. and "
                "Company Account No. under Settings first."), 400
    value_date = request.args.get("value_date") or _default_value_date(year, month)
    content, _skipped, count, _total_cents = _build_ocbc_giro_file(db, year, month, value_date, consume_tape_id=True)
    if count == 0:
        return "No employees with recognised bank details to pay for this month.", 400
    filename = f"OCBC_GIRO_PAYROLL_{month:02d}{year:04d}.txt"
    return Response(
        content, mimetype="text/plain",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


# OCBC Velocity fixed-width formats for statutory body payments (KWSP,
# SOCSO/EIS, LHDN) - same 480-char-line convention as the GIRO Payroll
# format above, each verified position-by-position against OCBC's own
# sample files (KWSP file upload format 3.0, SOCSO file upload format
# 5.0, LHDN format). All three reuse the shared branch/account settings
# from OCBC_BANK_FILE_FIELDS, plus each statutory body's employer
# reference number already on file under Settings > Employer Information.


def _ocbc_statutory_header_common(db, settings, tape_id, app_id, debiting_date):
    """The first 100 chars every statutory header shares: Record ID,
    Filler/description, Tape Id, Branch, Company name, Debit A/c No.,
    Instruction, Reversal Indicator, Debiting Date, Application ID."""
    return (
        _pad_num(tape_id, 3)
        + str(settings["ocbc_branch_code"]).strip().rjust(5, "0")[-5:]
        + _pad_left(get_employer_info(db)["company_name"], 30)
        + str(settings["ocbc_company_account_no"]).strip().rjust(20, "0")[-20:]
        + "D"
        + " "
        + debiting_date
        + _pad_left(app_id, 10)
    )


def _next_ocbc_tape_id(db, key, consume):
    # SOCSO 8A and EIS are both the "SOCSO Contribution Payment" format at OCBC,
    # which rejects a Tape Id it has already seen in that format ("Duplicate
    # Tape Id"). So the two share one counter, kept in sync under both keys.
    keys = [key]
    if key in ("ocbc_next_tape_id_socso", "ocbc_next_tape_id_eis"):
        keys = ["ocbc_next_tape_id_socso", "ocbc_next_tape_id_eis"]
    last = 0
    for k in keys:
        seq_row = db.execute("SELECT value FROM payroll_settings WHERE key=?", (k,)).fetchone()
        last = max(last, int(seq_row["value"]) if seq_row else 0)
    tape_id = last + 1
    if consume:
        for k in keys:
            db.execute(
                "INSERT INTO payroll_settings (key, value) VALUES (?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (k, str(tape_id)),
            )
        db.commit()
    return tape_id


def _build_ocbc_kwsp_file(db, year, month, value_date, test_file, consume_tape_id=True):
    """OCBC "KWSP file upload format 3.0" - pays each employee's combined
    employer+employee EPF contribution in one file. Cents are not allowed
    per spec, so each contribution is rounded to the nearest ringgit
    before being encoded."""
    settings = get_ocbc_bank_file_settings(db)
    employer_info = get_employer_info(db)
    rows = db.execute(
        """SELECT pr.*, e.full_name, e.epf_no, e.ic_passport_no
           FROM payroll_runs pr JOIN employees e ON e.emp_id = pr.emp_id
           WHERE pr.year=? AND pr.month=? AND (pr.epf_employer + pr.epf_employee) > 0
           ORDER BY pr.emp_id""",
        (year, month),
    ).fetchall()
    skipped = [{"emp_id": r["emp_id"], "full_name": r["full_name"], "reason": "no EPF No. on file"}
               for r in rows if not r["epf_no"]]
    skipped += [{"emp_id": r["emp_id"], "full_name": r["full_name"], "reason": "no IC/passport No. on file"}
                for r in rows if r["epf_no"] and not (r["ic_passport_no"] or "").strip()]
    rows = [r for r in rows if r["epf_no"] and (r["ic_passport_no"] or "").strip()]

    tape_id = _next_ocbc_tape_id(db, "ocbc_next_tape_id_kwsp", consume_tape_id)
    vd_year, vd_month, vd_day = value_date.split("-")
    debiting_date = vd_day + vd_month + vd_year  # DDMMYYYY
    header = (
        "01"
        + _pad_left("EPF MONTHLY FORM A", 20)
        + _ocbc_statutory_header_common(db, settings, tape_id, "KWSP", debiting_date)
        + str(employer_info["epf_employer_no"]).strip().rjust(19, "0")[-19:]
        + f"{month:02d}{year:04d}"           # Contribution/Deduction Month MMYYYY
        + "014"                              # State Code
        + _pad_left(employer_info["director_name"], 40)   # Contact Person Name
        + str(employer_info["director_hp_no"]).strip().rjust(20, "0")[-20:]
        + "N"                                # Payment Indicator
        + "00"                               # Sequence Number
        + ("Y" if test_file else "N")
        + _pad_left("", 16)                  # Customer's Batch Reference
        + _pad_left("", 272)
    )
    details = []
    total_er = total_ee = 0
    for r in rows:
        er_cents = int(round(r["epf_employer"] or 0)) * 100
        ee_cents = int(round(r["epf_employee"] or 0)) * 100
        salary_cents = int(round(r["gross_pay"] or 0)) * 100
        total_er += er_cents
        total_ee += ee_cents
        details.append(
            "02"
            + str(r["epf_no"]).strip().rjust(19, "0")[-19:]
            + _pad_left(str(r["ic_passport_no"] or "").replace("-", "").replace(" ", ""), 15)  # Employee's Identification No. - OCBC rejects it blank ("Employee Id is mandatory")
            + _pad_left(r["full_name"], 40)
            + _pad_left("", 40)                # Name line 2
            + _pad_left(r["emp_id"], 20)        # Employee's Staff ID No.
            + _pad_num(er_cents, 17)
            + _pad_num(ee_cents, 17)
            + _pad_num(salary_cents, 17)
            + _pad_left("", 293)
        )
    trailer = (
        "99"
        + _pad_num(len(details), 7)
        + _pad_num(total_er, 17)
        + _pad_num(total_ee, 17)
        + _pad_left("", 20)                    # Hash Total
        + _pad_left("", 417)
    )
    content = "\r\n".join([header] + details + [trailer]) + "\r\n" if details else ""
    return content, skipped, len(details), total_er + total_ee


def _build_ocbc_socso_file(db, year, month, value_date, test_file, socso_type, consume_tape_id=True, include_skbbk=True):
    """OCBC "SOCSO file upload format 5.0" - one file per submission type:
    socso_type="8A" pays the combined SOCSO employer+employee contribution,
    socso_type="01" pays the combined EIS employer+employee contribution.
    Uses each employee's IC/passport number as the Identification No.,
    matching the spec's own example (New IC number).
    include_skbbk: OCBC's format has no separate SKBBK type, so the SKBBK contribution (PERKESO money, deducted
    from the employee) is added into the 8A SOCSO amount of each employee."""
    settings = get_ocbc_bank_file_settings(db)
    employer_info = get_employer_info(db)
    if socso_type == "8A":
        amount_expr = "(pr.socso_employer + pr.socso_employee" + (" + COALESCE(pr.skbbk_employee,0)" if include_skbbk else "") + ")"
    else:
        amount_expr = "(pr.eis_employer + pr.eis_employee)"
    rows = db.execute(
        f"""SELECT pr.*, e.full_name, e.ic_passport_no
            FROM payroll_runs pr JOIN employees e ON e.emp_id = pr.emp_id
            WHERE pr.year=? AND pr.month=? AND {amount_expr} > 0
            ORDER BY pr.emp_id""",
        (year, month),
    ).fetchall()
    skipped = [{"emp_id": r["emp_id"], "full_name": r["full_name"], "reason": "no IC/passport No. on file"}
               for r in rows if not r["ic_passport_no"]]
    rows = [r for r in rows if r["ic_passport_no"]]

    tape_key = "ocbc_next_tape_id_socso" if socso_type == "8A" else "ocbc_next_tape_id_eis"
    tape_id = _next_ocbc_tape_id(db, tape_key, consume_tape_id)
    vd_year, vd_month, vd_day = value_date.split("-")
    debiting_date = vd_day + vd_month + vd_year
    header = (
        "01"
        + _pad_left("", 20)
        + _ocbc_statutory_header_common(db, settings, tape_id, "SOCSO", debiting_date)
        + _pad_left("", 9)
        + f"{month:02d}{year:04d}"
        + "014"
        + ("Y" if test_file else "N")
        + _pad_left("", 16)
        + socso_type
        + _pad_left(employer_info["ssm_registration_no"], 20)
        + _pad_left(employer_info["socso_eis_employer_code"], 12)
        + _pad_left("", 311)
    )
    details = []
    total_amount = 0
    for r in rows:
        if socso_type == "8A":
            amount = r["socso_employer"] + r["socso_employee"] + ((r["skbbk_employee"] or 0) if include_skbbk else 0)
        else:
            amount = r["eis_employer"] + r["eis_employee"]
        amount_cents = int(round(amount * 100))
        total_amount += amount_cents
        details.append(
            "02"
            + _pad_left("", 9)
            + _pad_left(r["ic_passport_no"], 12)
            + _pad_left(r["full_name"], 45)
            + _pad_left("", 4)
            + _pad_left(employer_info["ssm_registration_no"], 20)
            + _pad_left("", 8)                 # Employment date - not tracked
            + " "                              # Employment status - blank = active
            + _pad_num(amount_cents, 14)
            + _pad_left("", 365)
        )
    trailer = (
        "99"
        + _pad_num(len(details), 5)
        + _pad_num(total_amount, 14)
        + _pad_left("", 20)
        + _pad_left("", 439)
    )
    content = "\r\n".join([header] + details + [trailer]) + "\r\n" if details else ""
    return content, skipped, len(details), total_amount


def _build_ocbc_lhdn_file(db, year, month, value_date, consume_tape_id=True):
    """OCBC LHDN format - pays each employee's monthly PCB deduction.
    CP38 (overdue deduction) isn't tracked separately in this system, so
    it's always 0; per spec an employee with no PCB and no CP38 can't be
    included, so only employees with pcb > 0 are selected."""
    settings = get_ocbc_bank_file_settings(db)
    employer_info = get_employer_info(db)
    rows = db.execute(
        """SELECT pr.*, e.full_name, e.tax_no, e.ic_passport_no
           FROM payroll_runs pr JOIN employees e ON e.emp_id = pr.emp_id
           WHERE pr.year=? AND pr.month=? AND pr.pcb > 0 ORDER BY pr.emp_id""",
        (year, month),
    ).fetchall()

    tape_id = _next_ocbc_tape_id(db, "ocbc_next_tape_id_lhdn", consume_tape_id)
    vd_year, vd_month, vd_day = value_date.split("-")
    debiting_date = vd_day + vd_month + vd_year
    lhdn_ref = str(employer_info["income_tax_employer_no"]).strip().rjust(10, "0")[-10:]
    header = (
        "01"
        + _pad_left("", 20)
        + _ocbc_statutory_header_common(db, settings, tape_id, "LHDN", debiting_date)
        + lhdn_ref
        + lhdn_ref
        + f"{month:02d}{year:04d}"
        + "014"
        + "N"                                  # No test file for LHDN
        + _pad_left("", 16)
        + _pad_left("", 334)
    )
    details = []
    total_pcb = 0
    for r in rows:
        pcb_cents = int(round((r["pcb"] or 0) * 100))
        total_pcb += pcb_cents
        emp_ref = str(r["tax_no"]).strip().rjust(10, "0")[-10:] if r["tax_no"] else "0" * 10
        new_ic = r["ic_passport_no"] if r["ic_passport_no"] and r["ic_passport_no"].isdigit() else ""
        details.append(
            "02"
            + emp_ref
            + "0"                               # Wife Code - not tracked, default 0
            + _pad_left(new_ic, 12)
            + _pad_left("", 12)                  # Old IC No.
            + _pad_left("", 12)                  # Passport No.
            + _pad_left(r["full_name"], 40)
            + _pad_left("", 20)                  # Name line 2
            + _pad_left(r["emp_id"], 10)
            + _pad_num(pcb_cents, 8)
            + _pad_num(0, 8)                     # CP38 amount - not tracked
            + "MY"
            + _pad_left("", 343)
        )
    trailer = (
        "99"
        + _pad_num(len(details), 5)
        + _pad_num(total_pcb, 10)
        + _pad_num(0, 5)                          # Total CP38 records
        + _pad_num(0, 10)                         # Total CP38 amount
        + _pad_left("", 20)                       # Hash Total
        + _pad_left("", 428)
    )
    content = "\r\n".join([header] + details + [trailer]) + "\r\n" if details else ""
    return content, [], len(details), total_pcb


def _ocbc_settings_ready(db):
    settings = get_ocbc_bank_file_settings(db)
    return bool(settings["ocbc_branch_code"] and settings["ocbc_company_account_no"])


@app.route("/payroll/<int:year>/<int:month>/ocbc-kwsp-file")
def ocbc_kwsp_file(year, month):
    db = get_db()
    if not _ocbc_settings_ready(db):
        return ("OCBC bank file settings are incomplete - fill in the Branch No. and "
                "Company Account No. under Settings first."), 400
    value_date = request.args.get("value_date") or _default_value_date(year, month)
    test_file = request.args.get("test_file") == "1"
    _content, skipped, count, total_cents = _build_ocbc_kwsp_file(db, year, month, value_date, test_file, consume_tape_id=False)
    if count == 0:
        return "No employees with EPF contribution to pay for this month.", 400
    return render_template("ocbc_statutory_file_review.html", today_iso=datetime.datetime.now(MYT).date().isoformat(), year=year, month=month, kind="KWSP (EPF)",
                            value_date=value_date, skipped=skipped, count=count,
                            total_amount=total_cents / 100, test_file=test_file,
                            download_url=url_for("ocbc_kwsp_file_download", year=year, month=month,
                                                  value_date=value_date, test_file="1" if test_file else "0"),
                            show_test_toggle=True, toggle_url=url_for("ocbc_kwsp_file", year=year, month=month))


@app.route("/payroll/<int:year>/<int:month>/ocbc-kwsp-file/download")
def ocbc_kwsp_file_download(year, month):
    db = get_db()
    if not _ocbc_settings_ready(db):
        return ("OCBC bank file settings are incomplete - fill in the Branch No. and "
                "Company Account No. under Settings first."), 400
    value_date = request.args.get("value_date") or _default_value_date(year, month)
    test_file = request.args.get("test_file") == "1"
    content, _skipped, count, _total = _build_ocbc_kwsp_file(db, year, month, value_date, test_file, consume_tape_id=True)
    if count == 0:
        return "No employees with EPF contribution to pay for this month.", 400
    filename = f"OCBC_KWSP_{month:02d}{year:04d}.txt"
    return Response(content, mimetype="text/plain",
                     headers={"Content-Disposition": f"attachment; filename={filename}"})


@app.route("/payroll/<int:year>/<int:month>/ocbc-socso-file")
def ocbc_socso_file(year, month):
    db = get_db()
    if not _ocbc_settings_ready(db):
        return ("OCBC bank file settings are incomplete - fill in the Branch No. and "
                "Company Account No. under Settings first."), 400
    value_date = request.args.get("value_date") or _default_value_date(year, month)
    test_file = request.args.get("test_file") == "1"
    include_skbbk = request.args.get("skbbk", "1") != "0"
    skbbk_row = db.execute("SELECT COUNT(*) AS n, COALESCE(SUM(skbbk_employee),0) AS amt FROM payroll_runs WHERE year=? AND month=? AND skbbk_employee>0",
                           (year, month)).fetchone()
    _c1, skip_socso, n_socso, amt_socso = _build_ocbc_socso_file(db, year, month, value_date, test_file, "8A", consume_tape_id=False, include_skbbk=include_skbbk)
    _c2, skip_eis, n_eis, amt_eis = _build_ocbc_socso_file(db, year, month, value_date, test_file, "01", consume_tape_id=False)
    if n_socso == 0 and n_eis == 0:
        return "No employees with SOCSO or EIS contribution to pay for this month.", 400
    return render_template("ocbc_socso_eis_review.html", today_iso=datetime.datetime.now(MYT).date().isoformat(), year=year, month=month, value_date=value_date,
                            test_file=test_file, n_socso=n_socso, amt_socso=amt_socso / 100, skip_socso=skip_socso,
                            n_eis=n_eis, amt_eis=amt_eis / 100, skip_eis=skip_eis,
                            include_skbbk=include_skbbk, skbbk_n=skbbk_row["n"], skbbk_amt=skbbk_row["amt"],
                            socso_download_url=url_for("ocbc_socso_file_download", year=year, month=month,
                                                        value_date=value_date, test_file="1" if test_file else "0", socso_type="8A",
                                                        skbbk="1" if include_skbbk else "0"),
                            eis_download_url=url_for("ocbc_socso_file_download", year=year, month=month,
                                                      value_date=value_date, test_file="1" if test_file else "0", socso_type="01"),
                            toggle_url=url_for("ocbc_socso_file", year=year, month=month))


@app.route("/payroll/<int:year>/<int:month>/ocbc-socso-file/download")
def ocbc_socso_file_download(year, month):
    db = get_db()
    if not _ocbc_settings_ready(db):
        return ("OCBC bank file settings are incomplete - fill in the Branch No. and "
                "Company Account No. under Settings first."), 400
    value_date = request.args.get("value_date") or _default_value_date(year, month)
    test_file = request.args.get("test_file") == "1"
    socso_type = request.args.get("socso_type")
    if socso_type not in ("8A", "01"):
        return "Invalid socso_type", 400
    include_skbbk = request.args.get("skbbk", "1") != "0"
    content, _skipped, count, _total = _build_ocbc_socso_file(db, year, month, value_date, test_file, socso_type, consume_tape_id=True, include_skbbk=include_skbbk)
    if count == 0:
        return "No employees to pay for this file.", 400
    label = "SOCSO" if socso_type == "8A" else "EIS"
    filename = f"OCBC_{label}_{month:02d}{year:04d}.txt"
    return Response(content, mimetype="text/plain",
                     headers={"Content-Disposition": f"attachment; filename={filename}"})


@app.route("/payroll/<int:year>/<int:month>/ocbc-lhdn-file")
def ocbc_lhdn_file(year, month):
    db = get_db()
    if not _ocbc_settings_ready(db):
        return ("OCBC bank file settings are incomplete - fill in the Branch No. and "
                "Company Account No. under Settings first."), 400
    value_date = request.args.get("value_date") or _default_value_date(year, month)
    _content, skipped, count, total_cents = _build_ocbc_lhdn_file(db, year, month, value_date, consume_tape_id=False)
    if count == 0:
        return "No employees with PCB deduction to pay for this month.", 400
    return render_template("ocbc_statutory_file_review.html", today_iso=datetime.datetime.now(MYT).date().isoformat(), year=year, month=month, kind="LHDN (PCB)",
                            value_date=value_date, skipped=skipped, count=count,
                            total_amount=total_cents / 100, test_file=False,
                            download_url=url_for("ocbc_lhdn_file_download", year=year, month=month, value_date=value_date),
                            show_test_toggle=False, toggle_url=None)


@app.route("/payroll/<int:year>/<int:month>/ocbc-lhdn-file/download")
def ocbc_lhdn_file_download(year, month):
    db = get_db()
    if not _ocbc_settings_ready(db):
        return ("OCBC bank file settings are incomplete - fill in the Branch No. and "
                "Company Account No. under Settings first."), 400
    value_date = request.args.get("value_date") or _default_value_date(year, month)
    content, _skipped, count, _total = _build_ocbc_lhdn_file(db, year, month, value_date, consume_tape_id=True)
    if count == 0:
        return "No employees with PCB deduction to pay for this month.", 400
    filename = f"OCBC_LHDN_{month:02d}{year:04d}.txt"
    return Response(content, mimetype="text/plain",
                     headers={"Content-Disposition": f"attachment; filename={filename}"})


@app.route("/socso-eis-textfile/<int:year>/<int:month>")
def socso_eis_textfile(year, month):
    db = get_db()
    employer_info = get_employer_info(db)
    rows = db.execute(
        """SELECT pr.*, e.ic_passport_no, e.full_name
           FROM payroll_runs pr JOIN employees e ON e.emp_id = pr.emp_id
           WHERE pr.year=? AND pr.month=? AND pr.gross_pay > 0 ORDER BY pr.emp_id""",
        (year, month),
    ).fetchall()

    month_str = f"{month:02d}{year:04d}"  # MMYYYY
    lines = []
    for r in rows:
        line = (
            _pad_left(employer_info["socso_eis_employer_code"], 12)   # 1. Employer Code
            + _pad_left(employer_info["ssm_registration_no"], 20)  # 2. MyCoID / SSM No.
            + _pad_left(r["ic_passport_no"], 12)     # 3. ID No. / SOCSO Foreign Worker No.
            + _pad_left(r["full_name"], 150)         # 4. Employee Name
            + month_str                              # 5. Month Contribution (MMYYYY)
            + _pad_num((r["gross_pay"] or 0) * 100, 14)       # 6. Employee Salary (cents)
            + _pad_num((r["socso_employer"] or 0) * 100, 6)   # 7. SOCSO - Employer (cents)
            + _pad_num((r["socso_employee"] or 0) * 100, 6)   # 8. SOCSO - Employee (cents)
            + _pad_num((r["eis_employer"] or 0) * 100, 6)     # 9. EIS - Employer (cents)
            + _pad_num((r["eis_employee"] or 0) * 100, 6)     # 10. EIS - Employee (cents)
            + _pad_num((r["skbbk_employee"] or 0) * 100, 6)   # 11. SKBBK - Employee (cents)
            + _pad_left("", 14)                      # 12. Filler 1
            + _pad_left("", 20)                       # 13. Filler 2
        )
        lines.append(line)

    content = "\r\n".join(lines) + "\r\n" if lines else ""
    filename = f"SOCSO_EIS_{month_str}.txt"
    return Response(
        content, mimetype="text/plain",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


def _digits(value):
    return "".join(ch for ch in str(value or "") if ch.isdigit())


@app.route("/pcb-cp39-textfile/<int:year>/<int:month>")
def pcb_cp39_textfile(year, month):
    """CP39 text file for LHDN e-PCB Plus / e-Data PCB (monthly PCB statement).
    Layout reconstructed from LHDN's e-Data PCB validation rules (header 57
    chars, detail 126 chars, both fixed-width, amounts in sen with no decimal
    point):
      H  E No (HQ) 10 | E No (branch) 10 | year 4 | month 2 | total PCB 10 |
         PCB records 5 | total CP38 10 | CP38 records 5
      D  Tax ref no 10 | spouse code 1 | name 60 | old IC 12 | new IC 12 |
         passport 12 | country code 2 | PCB 8 | CP38 8
    Only staff with PCB > 0 are listed. A local employee needs his income tax
    reference number plus his IC (LHDN rejects a record with fewer than two
    identifiers), so the download is refused until Tax No. is on file for
    everyone; add ?allow_missing=1 to download anyway. LHDN's own "validate"
    step in e-PCB Plus should be run on the file before paying."""
    db = get_db()
    employer = get_employer_info(db)
    e_no = _digits(employer["income_tax_employer_no"])
    if not e_no:
        return "Please fill in the Income Tax Employer No. (E number) under Settings first.", 400
    rows = db.execute(
        """SELECT pr.*, e.ic_passport_no, e.full_name, e.tax_no, t.tax_category, t.tp1_submitted
           FROM payroll_runs pr JOIN employees e ON e.emp_id = pr.emp_id
           LEFT JOIN tax_profile t ON t.emp_id = pr.emp_id
           WHERE pr.year=? AND pr.month=? AND pr.pcb > 0 ORDER BY pr.emp_id""",
        (year, month),
    ).fetchall()
    missing = [f"{r['emp_id']} ({r['full_name']})" for r in rows if not _digits(r["tax_no"])]
    if missing and request.args.get("allow_missing") != "1":
        return ("Cannot create the PCB file yet: these employees have no Tax No. (LHDN reference number) on file - "
                "add it under Employees > Tax No., then try again: " + ", ".join(missing)), 400

    total_sen = sum(int(round((r["pcb"] or 0) * 100)) for r in rows)
    lines = [
        "H" + e_no[-10:].rjust(10, "0") + e_no[-10:].rjust(10, "0") + f"{year:04d}{month:02d}"
        + str(total_sen).rjust(10, "0") + str(len(rows)).rjust(5, "0")
        + "0".rjust(10, "0") + "0".rjust(5, "0")
    ]
    for r in rows:
        ic = _digits(r["ic_passport_no"])
        is_local_ic = len(ic) == 12 and ic == str(r["ic_passport_no"] or "").replace("-", "").strip()
        spouse = "1" if (r["tax_category"] == "Married" and r["tp1_submitted"] == "Y") else "0"
        name = "".join(ch for ch in str(r["full_name"] or "").upper() if not ch.isdigit()).strip()
        lines.append(
            "D" + _digits(r["tax_no"])[-10:].rjust(10, "0") + spouse + name[:60].ljust(60)
            + " " * 12                                           # old IC (not tracked)
            + (ic.ljust(12) if is_local_ic else " " * 12)         # new IC
            + (" " * 12 if is_local_ic else str(r["ic_passport_no"] or "").strip()[:12].ljust(12))  # passport
            + "  "                                              # country code (foreigners only)
            + str(int(round((r["pcb"] or 0) * 100))).rjust(8, "0")
            + "0".rjust(8, "0")                                  # CP38
        )
    content = "\r\n".join(lines) + "\r\n"
    return Response(
        content, mimetype="text/plain",
        headers={"Content-Disposition": f"attachment; filename=CP39_{e_no}_{year:04d}{month:02d}.txt"},
    )


# Different spellings staff / HR have typed for the same bank, grouped together
# on the Finance payment list.
_BANK_GROUP_ALIASES = {
    "MBB": "Maybank", "MAYBANK": "Maybank", "MALAYAN BANKING": "Maybank",
    "PBB": "Public Bank", "PUBLICBANK": "Public Bank", "PUBLIC BANK": "Public Bank",
    "CIMB": "CIMB", "CIMB BANK": "CIMB",
    "RHB": "RHB", "HLB": "Hong Leong Bank", "HONG LEONG": "Hong Leong Bank", "HONG LEONG BANK": "Hong Leong Bank",
    "AMBANK": "AmBank", "AM BANK": "AmBank",
    "B.ISLAM": "Bank Islam", "BANK ISLAM": "Bank Islam", "BIMB": "Bank Islam",
    "B.MUAMALAT": "Bank Muamalat", "BANK MUAMALAT": "Bank Muamalat",
    "OCBC": "OCBC", "UOB": "UOB", "BSN": "BSN", "BANK RAKYAT": "Bank Rakyat",
    "PUBLIC ISLAMIC BANK": "Public Islamic Bank", "PUBLIC ISLAMIC BANK BERHAD": "Public Islamic Bank",
    "PUBLIC BANK ISLAMIC": "Public Islamic Bank", "PIBB": "Public Islamic Bank",
}


def _bank_group_name(raw):
    raw = (raw or "").strip()
    return _BANK_GROUP_ALIASES.get(raw.upper(), raw)


def _payment_list_data(db, year, month):
    """Staff to pay this month (net pay above zero) grouped by bank, the RM0 net
    pay staff left out, the payment date and the grand total - shared by the
    Excel and PDF versions of the Finance payment list so they always agree."""
    emps = employed_this_month(db, year, month)
    results = [payroll_calc.get_payroll_result(db, r["emp_id"], year, month) for r in emps]
    bank_info = {
        r["emp_id"]: {"bank_name": (r["bank_name"] or "").strip(), "bank_account_no": (r["bank_account_no"] or "").strip()}
        for r in db.execute("SELECT emp_id, bank_name, bank_account_no FROM employees").fetchall()
    }
    ic_by_emp = {r["emp_id"]: r["ic_passport_no"] for r in db.execute("SELECT emp_id, ic_passport_no FROM employees").fetchall()}
    dept_by_emp = {r["emp_id"]: (r["department"] or "").strip().upper()
                   for r in db.execute("SELECT emp_id, department FROM employees").fetchall()}
    paid = [r for r in results if (r["net_pay"] or 0) > 0]
    zero = [r for r in results if (r["net_pay"] or 0) <= 0]
    for r in paid:
        info = bank_info.get(r["emp_id"], {})
        r["bank"] = _bank_group_name(info.get("bank_name"))
        r["acct"] = info.get("bank_account_no") or ""
        r["ic"] = _kwsp_ic_format(ic_by_emp.get(r["emp_id"]))
    # Department groups: alphabetical, staff with no department set last.
    groups = {}
    for r in paid:
        groups.setdefault(dept_by_emp.get(r["emp_id"]) or "~NO DEPARTMENT SET", []).append(r)
    ordered = sorted(groups.items(), key=lambda kv: (kv[0].startswith("~"), kv[0]))
    grand = round(sum(r["net_pay"] for r in paid), 2)
    return ordered, paid, zero, grand, payment_date_for(year, month)


@app.route("/payroll/<int:year>/<int:month>/payment-list.pdf")
def payroll_payment_list_pdf(year, month):
    """PDF version of the Finance salary payment list (same data as the Excel):
    A4 portrait, net pay by bank with subtotals, grand total and sign-off lines."""
    db = get_db()
    ordered, paid, zero, grand, pay_date = _payment_list_data(db, year, month)
    styles = getSampleStyleSheet()
    small = ParagraphStyle("small", parent=styles["Normal"], fontSize=8, leading=10)
    title = ParagraphStyle("t", parent=styles["Title"], fontSize=15, spaceAfter=2, alignment=0)
    sub = ParagraphStyle("s", parent=styles["Normal"], fontSize=11, leading=14)
    note = ParagraphStyle("n", parent=small, textColor=colors.HexColor("#92400E"))

    def money(v):
        return f"{v:,.2f}"

    data = [["No.", "Emp ID", "Name", "IC No.", "Bank", "Account No.", "Net Pay (RM)"]]
    name_style = ParagraphStyle("nm", parent=small, fontSize=8, leading=9.5)
    style_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ALIGN", (0, 0), (1, -1), "CENTER"),
        ("ALIGN", (6, 0), (6, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#BFBFBF")),
        ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]
    n = 0
    for dept, members in ordered:
        sub_total = 0.0
        for r in sorted(members, key=lambda x: x["emp_id"]):
            n += 1
            sub_total += r["net_pay"]
            if not r["bank"] or not r["acct"]:
                style_cmds.append(("TEXTCOLOR", (5, len(data)), (5, len(data)), colors.HexColor("#B91C1C")))
            data.append([str(n), r["emp_id"], Paragraph(xml_escape(r["full_name"]), name_style), r["ic"] or "-",
                         r["bank"] or "-", r["acct"] or "NO ACCOUNT NO.", money(r["net_pay"])])
        label = "NO DEPARTMENT SET" if dept.startswith("~") else dept
        row_no = len(data)
        data.append(["", "", f"Subtotal - {label} ({len(members)})", "", "", "", money(sub_total)])
        style_cmds += [("BACKGROUND", (0, row_no), (-1, row_no), colors.HexColor("#E8EEF9")),
                       ("FONTNAME", (0, row_no), (-1, row_no), "Helvetica-Bold")]
    row_no = len(data)
    data.append(["", "", f"TOTAL TO PAY ({len(paid)} staff)", "", "", "", money(grand)])
    style_cmds += [("FONTNAME", (0, row_no), (-1, row_no), "Helvetica-Bold"), ("FONTSIZE", (0, row_no), (-1, row_no), 10),
                   ("LINEABOVE", (0, row_no), (-1, row_no), 1.2, colors.black),
                   ("LINEBELOW", (0, row_no), (-1, row_no), 1.2, colors.black)]

    table = Table(data, colWidths=[0.8 * cm, 1.2 * cm, 5.4 * cm, 2.9 * cm, 2.1 * cm, 3.1 * cm, 2.5 * cm], repeatRows=1)
    table.setStyle(TableStyle(style_cmds))

    story = [Paragraph("TIANMA PRECISION SDN BHD", title),
             Paragraph(f"<b>Salary Payment List - {MONTH_NAMES[month]} {year}</b>", sub),
             Paragraph(f"Payment date: {pay_date.strftime('%d %B %Y')}", sub), Spacer(1, 8), table, Spacer(1, 8)]
    if zero:
        story.append(Paragraph("Not paid this month (net pay RM0.00): " + xml_escape(", ".join(
            f"{r['emp_id']} {r['full_name']}" for r in zero)), note))

    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=A4, leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=1.2 * cm,
                      bottomMargin=1.2 * cm, title=f"Salary Payment List {MONTH_NAMES[month]} {year}").build(story)
    buf.seek(0)
    return Response(buf.getvalue(), mimetype="application/pdf", headers={
        "Content-Disposition": f"attachment; filename=Salary_Payment_List_{MONTH_NAMES[month]}_{year}.pdf"})


@app.route("/payroll/<int:year>/<int:month>/payment-list")
def payroll_payment_list(year, month):
    """Salary payment list for Finance: one sheet with who to pay, bank, account
    number and the NET pay only (no salary breakdown), grouped by bank with a
    subtotal per bank, a grand total, and Prepared / Checked / Approved lines.
    Staff with RM0 net pay are left off the list and named in a footnote;
    anyone with missing bank details is flagged in red."""
    db = get_db()
    ordered, paid, zero, grand, pay_date = _payment_list_data(db, year, month)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{MONTH_NAMES[month]} {year} Payment"[:31]
    ncols = 7
    ws.cell(row=1, column=1, value="TIANMA PRECISION SDN BHD").font = Font(bold=True, size=16)
    ws.cell(row=2, column=1, value=f"Salary Payment List - {MONTH_NAMES[month]} {year}").font = Font(bold=True, size=13)
    ws.cell(row=3, column=1, value=f"Payment date: {pay_date.strftime('%d %B %Y')}")
    for rr in (1, 2, 3):
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=ncols)

    header_fill = PatternFill("solid", fgColor="1D4ED8")
    for col_idx, label in enumerate(["No.", "Emp ID", "Name", "IC No.", "Bank", "Account No.", "Net Pay (RM)"], start=1):
        cell = ws.cell(row=5, column=col_idx, value=label)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center" if col_idx != 3 else "left")

    thin = Side(style="thin", color="BFBFBF")
    row_idx, n = 6, 0
    grand_check = 0.0
    sub_fill = PatternFill("solid", fgColor="E8EEF9")
    for dept, members in ordered:
        sub = 0.0
        for r in sorted(members, key=lambda x: x["emp_id"]):
            n += 1
            sub += r["net_pay"]
            missing = not r["bank"] or not r["acct"]
            vals = [n, r["emp_id"], r["full_name"], r["ic"] or "-", r["bank"] or "-", r["acct"] or "NO ACCOUNT NO.", r["net_pay"]]
            for col_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=v)
                cell.border = Border(bottom=thin)
                if col_idx == 6 and not str(r["acct"]).strip():
                    cell.font = Font(bold=True, color="B91C1C")
                if col_idx == 7:
                    cell.number_format = "#,##0.00"
                if col_idx in (1, 2):
                    cell.alignment = Alignment(horizontal="center")
                if col_idx in (4, 6):
                    cell.number_format = "@"
                    cell.alignment = Alignment(horizontal="left")
            row_idx += 1
        grand_check += sub
        label = "NO DEPARTMENT SET" if dept.startswith("~") else dept
        ws.cell(row=row_idx, column=3, value=f"Subtotal - {label} ({len(members)})").font = Font(bold=True)
        tcell = ws.cell(row=row_idx, column=7, value=round(sub, 2))
        tcell.font = Font(bold=True)
        tcell.number_format = "#,##0.00"
        for col_idx in range(1, ncols + 1):
            ws.cell(row=row_idx, column=col_idx).fill = sub_fill
        row_idx += 1

    row_idx += 1
    ws.cell(row=row_idx, column=3, value=f"TOTAL TO PAY ({len(paid)} staff)").font = Font(bold=True, size=12)
    total_cell = ws.cell(row=row_idx, column=7, value=round(grand, 2))
    total_cell.font = Font(bold=True, size=12)
    total_cell.number_format = "#,##0.00"
    total_cell.border = Border(top=Side(style="medium"), bottom=Side(style="double"))
    row_idx += 2
    if zero:
        ws.cell(row=row_idx, column=1, value="Not paid this month (net pay RM0.00): " + ", ".join(
            f"{r['emp_id']} {r['full_name']}" for r in zero)).font = Font(italic=True, color="92400E")
        row_idx += 1
    for col, width in zip("ABCDEFG", [6, 9, 42, 17, 14, 20, 15]):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A6"
    _set_a4_one_page(ws)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return Response(
        buf.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=Salary_Payment_List_{MONTH_NAMES[month]}_{year}.xlsx"},
    )


@app.route("/payroll/<int:year>/<int:month>/statutory-report")
def payroll_statutory_report(year, month):
    """One Excel pack with every statutory report for the month: a Summary sheet
    (what is payable to whom, and by when) plus a per-employee sheet each for EPF,
    SOCSO + SKBBK, EIS, PCB (CP39) and HRD Corp. Built from the finalised payroll
    figures, so it always agrees with the payroll Excel. A missing member / tax
    number is flagged in red so it can be fixed before submitting."""
    db = get_db()
    employer = get_employer_info(db)
    rows = db.execute(
        """SELECT pr.*, e.full_name, e.ic_passport_no, e.epf_no, e.socso_no, e.tax_no
           FROM payroll_runs pr JOIN employees e ON e.emp_id = pr.emp_id
           WHERE pr.year=? AND pr.month=? ORDER BY pr.emp_id""",
        (year, month),
    ).fetchall()
    due_year, due_month = (year + 1, 1) if month == 12 else (year, month + 1)
    due = datetime.date(due_year, due_month, 15)

    wb = openpyxl.Workbook()
    header_fill = PatternFill("solid", fgColor="1D4ED8")
    red = Font(bold=True, color="B91C1C")
    money = "#,##0.00"

    def make_sheet(title, headline, headers, data_rows, total_cols, widths, flag_col=None, first=False,
                   total_override=None, note_text=None):
        ws = wb.active if first else wb.create_sheet()
        ws.title = title
        ws.cell(row=1, column=1, value="TIANMA PRECISION SDN BHD").font = Font(bold=True, size=14)
        ws.cell(row=2, column=1, value=f"{headline} - {MONTH_NAMES[month]} {year}").font = Font(bold=True, size=12)
        ws.cell(row=3, column=1, value=f"Payable by {due.strftime('%d %B %Y')}").font = Font(italic=True, color="595959")
        for ci, h in enumerate(headers, start=1):
            c = ws.cell(row=5, column=ci, value=h)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = header_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        ri = 6
        sums = {ci: 0.0 for ci in total_cols}
        for dr in data_rows:
            for ci, v in enumerate(dr, start=1):
                c = ws.cell(row=ri, column=ci, value=v)
                if ci in total_cols:
                    c.number_format = money
                    sums[ci] += v or 0
                if flag_col == ci and (v in (None, "")):
                    c.value = "MISSING"
                    c.font = red
            ri += 1
        ws.cell(row=ri + 1, column=1, value=f"TOTAL ({len(data_rows)} employees)").font = Font(bold=True)
        sums.update(total_override or {})
        if note_text:
            ws.cell(row=ri + 3, column=1, value=note_text).font = Font(italic=True, size=9, color="595959")
        for ci, tot in sums.items():
            c = ws.cell(row=ri + 1, column=ci, value=round(tot, 2))
            c.font = Font(bold=True)
            c.number_format = money
            c.border = Border(top=Side(style="thin"), bottom=Side(style="double"))
        for ci, w in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w
        ws.freeze_panes = "A6"
        _set_a4_one_page(ws)
        return round(sums.get(total_cols[-1], 0), 2) if total_cols else 0

    def ic_of(r):
        return _kwsp_ic_format(r["ic_passport_no"])

    # ---- per-body sheets (a dummy Summary sheet is created first, filled in last) ----
    summary = wb.active
    summary.title = "Summary"

    epf_rows = [r for r in rows if (r["epf_employer"] or 0) + (r["epf_employee"] or 0) > 0]
    epf_tot = make_sheet("EPF", "EPF (KWSP) Form A",
        ["Member EPF No.", "IC No.", "Name", "EPF Wages (RM)", "Employer (RM)", "Employee (RM)", "Total (RM)"],
        [[r["epf_no"], ic_of(r), r["full_name"],
          max(round((r["gross_pay"] or 0) - (r["ot_pay"] or 0) - (r["transport_allowance"] or 0) - (r["other_deduction"] or 0), 2), 0),
          r["epf_employer"] or 0, r["epf_employee"] or 0, round((r["epf_employer"] or 0) + (r["epf_employee"] or 0), 2)] for r in epf_rows],
        [4, 5, 6, 7], [16, 17, 44, 16, 15, 15, 15], flag_col=1)

    socso_rows = [r for r in rows if (r["socso_employer"] or 0) + (r["socso_employee"] or 0) + (r["skbbk_employee"] or 0) > 0]
    socso_tot = make_sheet("SOCSO & SKBBK", "SOCSO (PERKESO) and SKBBK",
        ["SOCSO No.", "IC No.", "Name", "Wages (RM)", "SOCSO Employer", "SOCSO Employee", "SKBBK Employee", "Total (RM)"],
        [[r["socso_no"] if (r["socso_no"] or "").strip() not in ("", "0") else "-", ic_of(r), r["full_name"], r["gross_pay"] or 0,
          r["socso_employer"] or 0, r["socso_employee"] or 0, r["skbbk_employee"] or 0,
          round((r["socso_employer"] or 0) + (r["socso_employee"] or 0) + (r["skbbk_employee"] or 0), 2)] for r in socso_rows],
        [4, 5, 6, 7, 8], [14, 17, 44, 15, 15, 15, 15, 15])

    eis_rows = [r for r in rows if (r["eis_employer"] or 0) + (r["eis_employee"] or 0) > 0]
    eis_tot = make_sheet("EIS", "EIS (PERKESO)",
        ["IC No.", "Name", "Wages (RM)", "Employer (RM)", "Employee (RM)", "Total (RM)"],
        [[ic_of(r), r["full_name"], r["gross_pay"] or 0, r["eis_employer"] or 0, r["eis_employee"] or 0,
          round((r["eis_employer"] or 0) + (r["eis_employee"] or 0), 2)] for r in eis_rows],
        [3, 4, 5, 6], [17, 44, 15, 15, 15, 15])

    pcb_rows = [r for r in rows if (r["pcb"] or 0) > 0]
    pcb_tot = make_sheet("PCB (CP39)", "PCB / MTD (LHDN CP39)",
        ["Tax Ref. No.", "IC No.", "Name", "Gross Pay (RM)", "PCB (RM)"],
        [[(r["tax_no"] or "").strip() or None, ic_of(r), r["full_name"], r["gross_pay"] or 0, r["pcb"] or 0] for r in pcb_rows],
        [4, 5], [16, 17, 44, 16, 15], flag_col=1)

    hrd_rows = [r for r in rows if (r["hrd_levy_employer"] or 0) > 0]
    hrd_payable = _hrd_levy_payable(db, hrd_rows)
    hrd_tot = make_sheet("HRD Corp", "HRD Corp Levy (employer only)",
        ["IC No.", "Name", "Monthly Wages (RM)", "Levy (RM)"],
        [[ic_of(r), r["full_name"], r["gross_pay"] or 0, r["hrd_levy_employer"] or 0] for r in hrd_rows],
        [3, 4], [17, 44, 18, 15], total_override={4: hrd_payable},
        note_text=_hrd_rounding_note(hrd_rows, hrd_payable))

    # ---- Summary sheet ----
    ws = summary
    ws.cell(row=1, column=1, value="TIANMA PRECISION SDN BHD").font = Font(bold=True, size=14)
    ws.cell(row=2, column=1, value=f"Statutory Contributions Summary - {MONTH_NAMES[month]} {year}").font = Font(bold=True, size=12)
    ws.cell(row=3, column=1, value=f"Payable by {due.strftime('%d %B %Y')}").font = Font(italic=True, color="595959")
    heads = ["Statutory body", "Employer reference", "Employees", "Employee share (RM)", "Employer share (RM)", "Total payable (RM)"]
    for ci, h in enumerate(heads, start=1):
        c = ws.cell(row=5, column=ci, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)

    def s(rows_, a, b):
        return round(sum(r[a] or 0 for r in rows_), 2), round(sum(r[b] or 0 for r in rows_), 2)

    epf_ee, epf_er = s(epf_rows, "epf_employee", "epf_employer")
    soc_ee, soc_er = s(socso_rows, "socso_employee", "socso_employer")
    skb_ee = round(sum(r["skbbk_employee"] or 0 for r in socso_rows), 2)
    eis_ee, eis_er = s(eis_rows, "eis_employee", "eis_employer")
    pcb_ee = round(sum(r["pcb"] or 0 for r in pcb_rows), 2)
    hrd_er = _hrd_levy_payable(db, hrd_rows)
    lines = [
        ("EPF (KWSP)", employer["epf_employer_no"], len(epf_rows), epf_ee, epf_er),
        ("SOCSO (PERKESO)", employer["socso_eis_employer_code"], len(socso_rows), soc_ee, soc_er),
        ("SKBBK (PERKESO)", employer["socso_eis_employer_code"], len(socso_rows), skb_ee, 0),
        ("EIS (PERKESO)", employer["socso_eis_employer_code"], len(eis_rows), eis_ee, eis_er),
        ("PCB / MTD (LHDN)", employer["income_tax_employer_no"], len(pcb_rows), pcb_ee, 0),
        ("HRD Corp Levy", employer["hrdcorp_employer_no"], len(hrd_rows), 0, hrd_er),
    ]
    ri = 6
    for name, ref, n, ee, er in lines:
        vals = [name, ref or "NOT SET", n, ee, er, round(ee + er, 2)]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=ri, column=ci, value=v)
            if ci >= 4:
                c.number_format = money
            if ci == 2 and not ref:
                c.font = red
        ri += 1
    ws.cell(row=ri + 1, column=1, value="TOTAL PAYABLE").font = Font(bold=True, size=12)
    for ci, tot in [(4, sum(l[3] for l in lines)), (5, sum(l[4] for l in lines)), (6, sum(l[3] + l[4] for l in lines))]:
        c = ws.cell(row=ri + 1, column=ci, value=round(tot, 2))
        c.font = Font(bold=True, size=12)
        c.number_format = money
        c.border = Border(top=Side(style="thin"), bottom=Side(style="double"))
    ws.cell(row=ri + 3, column=1, value="Notes").font = Font(bold=True)
    notes = [
        "SOCSO + SKBBK + EIS are all paid to PERKESO: SOCSO + SKBBK combined = "
        f"RM{soc_ee + soc_er + skb_ee:,.2f}; with EIS RM{soc_ee + soc_er + skb_ee + eis_ee + eis_er:,.2f}.",
        "PCB is the amount deducted from employees (LHDN CP39); it is paid in full to LHDN.",
        "HRD Corp levy is an employer-only cost, not deducted from employees.",
    ]
    for i, n_ in enumerate(notes):
        ws.cell(row=ri + 4 + i, column=1, value="- " + n_).font = Font(italic=True, color="595959")
    for ci, w in enumerate([24, 24, 12, 20, 20, 20], start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w
    _set_a4_one_page(ws)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return Response(
        buf.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=Statutory_Reports_{MONTH_NAMES[month]}_{year}.xlsx"},
    )


@app.route("/payroll/<int:year>/<int:month>/statutory-report.pdf")
def payroll_statutory_report_pdf(year, month):
    """PDF version of the statutory report pack: a Summary page, then one page
    per body (EPF, SOCSO + SKBBK, EIS, PCB / CP39, HRD Corp), A4 landscape.
    Same figures and rules as the Excel pack."""
    db = get_db()
    employer = get_employer_info(db)
    rows = db.execute(
        """SELECT pr.*, e.full_name, e.ic_passport_no, e.epf_no, e.socso_no, e.tax_no
           FROM payroll_runs pr JOIN employees e ON e.emp_id = pr.emp_id
           WHERE pr.year=? AND pr.month=? ORDER BY pr.emp_id""",
        (year, month),
    ).fetchall()
    due_year, due_month = (year + 1, 1) if month == 12 else (year, month + 1)
    due = datetime.date(due_year, due_month, 15)

    styles = getSampleStyleSheet()
    small = ParagraphStyle("sm", parent=styles["Normal"], fontSize=8, leading=9.5)
    title = ParagraphStyle("tt", parent=styles["Title"], fontSize=15, spaceAfter=2, alignment=0)
    sub = ParagraphStyle("sb", parent=styles["Normal"], fontSize=11, leading=14)
    note = ParagraphStyle("nt", parent=small, textColor=colors.HexColor("#595959"), fontName="Helvetica-Oblique", fontSize=8.5, leading=11)
    red = colors.HexColor("#B91C1C")

    def m(v):
        return f"{(v or 0):,.2f}"

    def heading(text):
        return [Paragraph("TIANMA PRECISION SDN BHD", title),
                Paragraph(f"<b>{xml_escape(text)} - {MONTH_NAMES[month]} {year}</b>", sub),
                Paragraph(f"Payable by {due.strftime('%d %B %Y')}", note), Spacer(1, 8)]

    def base_style(n_rows, money_from):
        return [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 8.5),
            ("ALIGN", (money_from, 0), (-1, -1), "RIGHT"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 1), (-1, -2), 0.25, colors.HexColor("#BFBFBF")),
            ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
            ("FONTNAME", (0, n_rows - 1), (-1, n_rows - 1), "Helvetica-Bold"),
            ("LINEABOVE", (0, n_rows - 1), (-1, n_rows - 1), 1, colors.black),
            ("LINEBELOW", (0, n_rows - 1), (-1, n_rows - 1), 1, colors.black),
        ]

    name_style = ParagraphStyle("nm2", parent=small, fontSize=8, leading=9.5)

    def body_table(headers, data_rows, money_cols, widths, flag_col=None, total_override=None):
        """money_cols: indexes (0-based) of numeric columns - totalled in the last row."""
        data = [headers]
        sums = {c: 0.0 for c in money_cols}
        extra = []
        for ri, dr in enumerate(data_rows, start=1):
            line = []
            for ci, v in enumerate(dr):
                if ci in money_cols:
                    sums[ci] += v or 0
                    line.append(m(v))
                elif flag_col == ci and v in (None, ""):
                    line.append("MISSING")
                    extra.append(("TEXTCOLOR", (ci, ri), (ci, ri), red))
                elif headers[ci] == "Name":
                    line.append(Paragraph(xml_escape(str(v or "")), name_style))
                else:
                    line.append(str(v if v is not None else ""))
            data.append(line)
        total_line = [f"TOTAL ({len(data_rows)} employees)"] + [""] * (len(headers) - 1)
        sums.update(total_override or {})
        for c, tot in sums.items():
            total_line[c] = m(tot)
        data.append(total_line)
        t = Table(data, colWidths=[w * cm for w in widths], repeatRows=1)
        t.setStyle(TableStyle(base_style(len(data), min(money_cols)) + extra))
        return t

    def ic_of(r):
        return _kwsp_ic_format(r["ic_passport_no"])

    epf_rows = [r for r in rows if (r["epf_employer"] or 0) + (r["epf_employee"] or 0) > 0]
    socso_rows = [r for r in rows if (r["socso_employer"] or 0) + (r["socso_employee"] or 0) + (r["skbbk_employee"] or 0) > 0]
    eis_rows = [r for r in rows if (r["eis_employer"] or 0) + (r["eis_employee"] or 0) > 0]
    pcb_rows = [r for r in rows if (r["pcb"] or 0) > 0]
    hrd_rows = [r for r in rows if (r["hrd_levy_employer"] or 0) > 0]

    def sm(rs, key):
        return round(sum(r[key] or 0 for r in rs), 2)

    # ---- Summary page ----
    lines = [
        ("EPF (KWSP)", employer["epf_employer_no"], len(epf_rows), sm(epf_rows, "epf_employee"), sm(epf_rows, "epf_employer")),
        ("SOCSO (PERKESO)", employer["socso_eis_employer_code"], len(socso_rows), sm(socso_rows, "socso_employee"), sm(socso_rows, "socso_employer")),
        ("SKBBK (PERKESO)", employer["socso_eis_employer_code"], len(socso_rows), sm(socso_rows, "skbbk_employee"), 0),
        ("EIS (PERKESO)", employer["socso_eis_employer_code"], len(eis_rows), sm(eis_rows, "eis_employee"), sm(eis_rows, "eis_employer")),
        ("PCB / MTD (LHDN)", employer["income_tax_employer_no"], len(pcb_rows), sm(pcb_rows, "pcb"), 0),
        ("HRD Corp Levy", employer["hrdcorp_employer_no"], len(hrd_rows), 0, _hrd_levy_payable(db, hrd_rows)),
    ]
    sdata = [["Statutory body", "Employer reference", "Employees", "Employee share (RM)", "Employer share (RM)", "Total payable (RM)"]]
    extra = []
    for i, (name, ref, n, ee, er) in enumerate(lines, start=1):
        sdata.append([name, ref or "NOT SET", str(n), m(ee), m(er), m(ee + er)])
        if not ref:
            extra.append(("TEXTCOLOR", (1, i), (1, i), red))
    sdata.append(["TOTAL PAYABLE", "", "", m(sum(l[3] for l in lines)), m(sum(l[4] for l in lines)),
                  m(sum(l[3] + l[4] for l in lines))])
    st = Table(sdata, colWidths=[5.0 * cm, 5.0 * cm, 2.4 * cm, 4.2 * cm, 4.2 * cm, 4.2 * cm])
    st.setStyle(TableStyle(base_style(len(sdata), 2) + extra))
    perkeso = round(lines[1][3] + lines[1][4] + lines[2][3] + lines[3][3] + lines[3][4], 2)
    soc_skb = round(lines[1][3] + lines[1][4] + lines[2][3], 2)
    story = heading("Statutory Contributions Summary") + [st, Spacer(1, 12), Paragraph("<b>Notes</b>", small)]
    for n_ in [f"SOCSO + SKBBK + EIS are all paid to PERKESO: SOCSO + SKBBK combined = RM{soc_skb:,.2f}; with EIS RM{perkeso:,.2f}.",
               "PCB is the amount deducted from employees (LHDN CP39); it is paid in full to LHDN.",
               "HRD Corp levy is an employer-only cost, not deducted from employees."]:
        story.append(Paragraph("- " + xml_escape(n_), note))

    # ---- one page per body ----
    story += [PageBreak()] + heading("EPF (KWSP) Form A") + [body_table(
        ["Member EPF No.", "IC No.", "Name", "EPF Wages (RM)", "Employer (RM)", "Employee (RM)", "Total (RM)"],
        [[r["epf_no"], ic_of(r), r["full_name"],
          max(round((r["gross_pay"] or 0) - (r["ot_pay"] or 0) - (r["transport_allowance"] or 0) - (r["other_deduction"] or 0), 2), 0),
          r["epf_employer"] or 0, r["epf_employee"] or 0, round((r["epf_employer"] or 0) + (r["epf_employee"] or 0), 2)] for r in epf_rows],
        {3, 4, 5, 6}, [3.2, 3.6, 8.2, 3.4, 3.0, 3.0, 3.0], flag_col=0)]
    story += [PageBreak()] + heading("SOCSO (PERKESO) and SKBBK") + [body_table(
        ["IC No.", "Name", "Wages (RM)", "SOCSO Employer", "SOCSO Employee", "SKBBK Employee", "Total (RM)"],
        [[ic_of(r), r["full_name"], r["gross_pay"] or 0, r["socso_employer"] or 0, r["socso_employee"] or 0,
          r["skbbk_employee"] or 0, round((r["socso_employer"] or 0) + (r["socso_employee"] or 0) + (r["skbbk_employee"] or 0), 2)]
         for r in socso_rows],
        {2, 3, 4, 5, 6}, [3.6, 8.4, 3.2, 3.4, 3.4, 3.4, 3.2])]
    story += [PageBreak()] + heading("EIS (PERKESO)") + [body_table(
        ["IC No.", "Name", "Wages (RM)", "Employer (RM)", "Employee (RM)", "Total (RM)"],
        [[ic_of(r), r["full_name"], r["gross_pay"] or 0, r["eis_employer"] or 0, r["eis_employee"] or 0,
          round((r["eis_employer"] or 0) + (r["eis_employee"] or 0), 2)] for r in eis_rows],
        {2, 3, 4, 5}, [3.8, 9.2, 3.6, 3.6, 3.6, 3.6])]
    story += [PageBreak()] + heading("PCB / MTD (LHDN CP39)") + [body_table(
        ["Tax Ref. No.", "IC No.", "Name", "Gross Pay (RM)", "PCB (RM)"],
        [[(r["tax_no"] or "").strip() or None, ic_of(r), r["full_name"], r["gross_pay"] or 0, r["pcb"] or 0] for r in pcb_rows],
        {3, 4}, [3.8, 4.0, 10.2, 4.2, 3.6], flag_col=0)]
    hrd_payable = _hrd_levy_payable(db, hrd_rows)
    story += [PageBreak()] + heading("HRD Corp Levy (employer only)") + [body_table(
        ["IC No.", "Name", "Monthly Wages (RM)", "Levy (RM)"],
        [[ic_of(r), r["full_name"], r["gross_pay"] or 0, r["hrd_levy_employer"] or 0] for r in hrd_rows],
        {2, 3}, [4.0, 11.4, 5.0, 4.0], total_override={3: hrd_payable})]
    hrd_note = _hrd_rounding_note(hrd_rows, hrd_payable)
    if hrd_note:
        story += [Spacer(1, 6), Paragraph(xml_escape(hrd_note), note)]

    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=1.2 * cm,
                      bottomMargin=1.2 * cm, title=f"Statutory Reports {MONTH_NAMES[month]} {year}").build(story)
    buf.seek(0)
    return Response(buf.getvalue(), mimetype="application/pdf", headers={
        "Content-Disposition": f"attachment; filename=Statutory_Reports_{MONTH_NAMES[month]}_{year}.pdf"})


# ---------------- HR: IT onboarding / leaver checklist ----------------
# HR fills in an online form when someone joins or leaves; IT (any HR login)
# ticks each item off as it is set up / removed, and the request completes once
# every item is done. A printable copy carries the sign-off lines.

IT_CHECKLIST_ITEMS = {
    "Onboarding": [
        "Company email account", "Laptop / PC", "Monitor, keyboard & mouse", "HRMS Staff Portal login",
        "ERP / system accounts", "Office Wi-Fi & network access", "Phone / SIM card",
        "Software licences (Office, CAD etc.)", "Printer / scanner access", "Access card / door key",
    ],
    "Leaver": [
        "Disable company email (set auto-forward)", "Return laptop / PC", "Return phone / SIM card",
        "Disable HRMS Staff Portal login", "Revoke ERP / system accounts", "Return access card / door key",
        "Back up and hand over files", "Remove software licences", "Remove from Wi-Fi / network access",
    ],
}


def _ensure_it_tables(db):
    db.execute("""CREATE TABLE IF NOT EXISTS it_requests (
        id INTEGER PRIMARY KEY AUTOINCREMENT, request_type TEXT NOT NULL, emp_id TEXT, person_name TEXT NOT NULL,
        department TEXT, position TEXT, effective_date TEXT NOT NULL, remarks TEXT,
        status TEXT NOT NULL DEFAULT 'Open', created_by TEXT, created_at TEXT NOT NULL, completed_at TEXT)""")
    cols = [r[1] for r in db.execute("PRAGMA table_info(it_requests)").fetchall()]
    for col in ("laptop_model", "laptop_serial"):
        if col not in cols:
            db.execute(f"ALTER TABLE it_requests ADD COLUMN {col} TEXT")
    db.execute("""CREATE TABLE IF NOT EXISTS it_request_items (
        id INTEGER PRIMARY KEY AUTOINCREMENT, request_id INTEGER NOT NULL REFERENCES it_requests(id),
        item TEXT NOT NULL, done_at TEXT, done_by TEXT)""")


def _hr_display_name(db):
    row = db.execute("SELECT full_name FROM hr_users WHERE username=?", (session.get("hr_username"),)).fetchone()
    return row["full_name"] if row else session.get("hr_username")


@app.route("/it-requests")
def it_requests_list():
    db = get_db()
    _ensure_it_tables(db)
    requests_ = db.execute(
        """SELECT r.*, (SELECT COUNT(*) FROM it_request_items i WHERE i.request_id=r.id) AS total,
                  (SELECT COUNT(*) FROM it_request_items i WHERE i.request_id=r.id AND i.done_at IS NOT NULL) AS done
           FROM it_requests r ORDER BY (r.status='Completed'), r.effective_date DESC, r.id DESC"""
    ).fetchall()
    return render_template("it_requests.html", requests=requests_)


@app.route("/it-requests/new", methods=["GET", "POST"])
def it_request_new():
    db = get_db()
    _ensure_it_tables(db)
    employees = db.execute(
        "SELECT emp_id, full_name, department, position, status FROM employees ORDER BY emp_id"
    ).fetchall()
    error = None
    if request.method == "POST":
        req_type = request.form.get("request_type")
        if req_type not in IT_CHECKLIST_ITEMS:
            req_type = "Onboarding"
        emp_id = (request.form.get("emp_id") or "").strip() or None
        person_name = (request.form.get("person_name") or "").strip()
        emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone() if emp_id else None
        if emp and not person_name:
            person_name = emp["full_name"]
        effective = request.form.get("effective_date") or ""
        chosen = [i for i in request.form.getlist("items") if i in IT_CHECKLIST_ITEMS[req_type]]
        extra = [x.strip() for x in (request.form.get("other_items") or "").split(",") if x.strip()]
        if not person_name or not effective:
            error = "Employee / name and the date are required."
        elif not chosen and not extra:
            error = "Tick at least one item (or type one under Other)."
        else:
            cur = db.execute(
                """INSERT INTO it_requests (request_type, emp_id, person_name, department, position, effective_date,
                       remarks, created_by, created_at, laptop_model, laptop_serial) VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                (req_type, emp_id, person_name,
                 (request.form.get("department") or (emp["department"] if emp else "") or "").strip() or None,
                 (request.form.get("position") or (emp["position"] if emp else "") or "").strip() or None,
                 effective, (request.form.get("remarks") or "").strip() or None, _hr_display_name(db),
                 datetime.datetime.now().isoformat(timespec="seconds"),
                 (request.form.get("laptop_model") or "").strip() or None,
                 (request.form.get("laptop_serial") or "").strip() or None),
            )
            for it in chosen + extra:
                db.execute("INSERT INTO it_request_items (request_id, item) VALUES (?,?)", (cur.lastrowid, it))
            db.commit()
            return redirect(url_for("it_request_detail", request_id=cur.lastrowid))
    return render_template("it_request_new.html", employees=employees, items=IT_CHECKLIST_ITEMS, error=error,
                           today=datetime.date.today().isoformat())


@app.route("/it-requests/<int:request_id>")
def it_request_detail(request_id):
    db = get_db()
    _ensure_it_tables(db)
    req = db.execute("SELECT * FROM it_requests WHERE id=?", (request_id,)).fetchone()
    if req is None:
        return "IT request not found", 404
    items = db.execute("SELECT * FROM it_request_items WHERE request_id=? ORDER BY id", (request_id,)).fetchall()
    return render_template("it_request_detail.html", req=req, items=items)


@app.route("/it-requests/<int:request_id>/items/<int:item_id>/toggle", methods=["POST"])
def it_request_item_toggle(request_id, item_id):
    db = get_db()
    _ensure_it_tables(db)
    item = db.execute("SELECT * FROM it_request_items WHERE id=? AND request_id=?", (item_id, request_id)).fetchone()
    if item is None:
        abort(404)
    if item["done_at"]:
        db.execute("UPDATE it_request_items SET done_at=NULL, done_by=NULL WHERE id=?", (item_id,))
    else:
        db.execute("UPDATE it_request_items SET done_at=?, done_by=? WHERE id=?",
                   (datetime.datetime.now().isoformat(timespec="seconds"), _hr_display_name(db), item_id))
    remaining = db.execute("SELECT COUNT(*) FROM it_request_items WHERE request_id=? AND done_at IS NULL", (request_id,)).fetchone()[0]
    db.execute("UPDATE it_requests SET status=?, completed_at=? WHERE id=?",
               ("Completed" if remaining == 0 else "Open",
                datetime.datetime.now().isoformat(timespec="seconds") if remaining == 0 else None, request_id))
    db.commit()
    return redirect(url_for("it_request_detail", request_id=request_id))


@app.route("/it-requests/<int:request_id>/equipment", methods=["POST"])
def it_request_equipment(request_id):
    """Saves (or corrects) the laptop brand / model and serial / asset tag on a request."""
    db = get_db()
    _ensure_it_tables(db)
    db.execute("UPDATE it_requests SET laptop_model=?, laptop_serial=? WHERE id=?",
               ((request.form.get("laptop_model") or "").strip() or None,
                (request.form.get("laptop_serial") or "").strip() or None, request_id))
    db.commit()
    return redirect(url_for("it_request_detail", request_id=request_id))


@app.route("/it-requests/<int:request_id>/delete", methods=["POST"])
def it_request_delete(request_id):
    if session.get("hr_role") != "admin":
        abort(403)
    db = get_db()
    _ensure_it_tables(db)
    db.execute("DELETE FROM it_request_items WHERE request_id=?", (request_id,))
    db.execute("DELETE FROM it_requests WHERE id=?", (request_id,))
    db.commit()
    return redirect(url_for("it_requests_list"))


def _leave_filter_emp_ids(db, args):
    """Employee / Base / Department filter for the Leave Requests page and its PDF.
    Returns (set of allowed emp_ids or None when nothing is filtered, filter dict)."""
    flt = {"emp_id": (args.get("emp_id") or "").strip(),
           "base": (args.get("base") or "").strip(),
           "dept": (args.get("dept") or "").strip()}
    if not any(flt.values()):
        return None, flt
    sql, p = "SELECT emp_id FROM employees WHERE 1=1", []
    if flt["emp_id"]:
        sql += " AND emp_id=?"; p.append(flt["emp_id"])
    if flt["base"]:
        sql += " AND base=?"; p.append(flt["base"])
    if flt["dept"]:
        sql += " AND department=?"; p.append(flt["dept"])
    return {r["emp_id"] for r in db.execute(sql, p).fetchall()}, flt


@app.route("/leave-requests/pdf")
def leave_requests_pdf():
    """PDF of leave requests and Movement Notices, one row each, grouped by employee name
    (same order as the Leave Requests page). ?scope=pending (default) or ?scope=reviewed
    with ?year=&month= (by start date); ?emp_id= limits it to one employee. Pending
    PDFs get a blank Decision column for signing by hand."""
    db = get_db()
    _ensure_trip_half_day(db)
    scope = "reviewed" if request.args.get("scope") == "reviewed" else "pending"
    allowed_ids, _flt = _leave_filter_emp_ids(db, request.args)
    today = datetime.date.today()
    year = request.args.get("year", type=int) or today.year
    month = request.args.get("month", type=int)
    if month is None:
        month = today.month
    scope_clause, params_extra = "", []
    if session.get("hr_role") == "approver":
        scope_clause += " AND e.leave_approver_username=?"
        params_extra.append(session["hr_username"])
    status_sql = "= 'Pending'" if scope == "pending" else "!= 'Pending'"
    month_sql, month_params = "", []
    if scope == "reviewed":
        month_sql = " AND {t}.start_date LIKE ?"
        month_params = [f"{year:04d}-{month:02d}%" if month else f"{year:04d}-%"]
    try:
        half_col = "lr.half_day" if "half_day" in [r[1] for r in db.execute("PRAGMA table_info(leave_requests)").fetchall()] else "NULL"
    except sqlite3.OperationalError:
        half_col = "NULL"
    rows = db.execute(
        f"""SELECT e.emp_id, e.full_name, lr.leave_type AS type_label, '' AS destination, lr.start_date, lr.end_date,
                   lr.days, lr.reason, lr.status, lr.reviewed_by, lr.reviewed_at, {half_col} AS half_day
            FROM leave_requests lr JOIN employees e ON e.emp_id = lr.emp_id
            WHERE lr.status {status_sql} {scope_clause} {month_sql.format(t='lr')}
            UNION ALL
            SELECT e.emp_id, e.full_name, bt.notice_type, bt.destination, bt.start_date, bt.end_date,
                   CASE WHEN bt.half_day IN ('AM','PM') THEN 0.5 ELSE CAST(julianday(bt.end_date) - julianday(bt.start_date) + 1 AS INTEGER) END, bt.purpose, bt.status,
                   bt.reviewed_by, bt.reviewed_at, CASE bt.half_day WHEN 'AM' THEN 'tAM' WHEN 'PM' THEN 'tPM' END
            FROM business_trips bt JOIN employees e ON e.emp_id = bt.emp_id
            WHERE bt.status {status_sql} {scope_clause} {month_sql.format(t='bt')}
            ORDER BY 2, 5""",
        params_extra + month_params + params_extra + month_params,
    ).fetchall()
    if allowed_ids is not None:
        rows = [r for r in rows if r["emp_id"] in allowed_ids]
    rows = _with_trip_days(db, rows)

    styles = getSampleStyleSheet()
    small = ParagraphStyle("lsm", parent=styles["Normal"], fontSize=8, leading=9.5)
    title = ParagraphStyle("ltt", parent=styles["Title"], fontSize=15, spaceAfter=2, alignment=0)
    sub = ParagraphStyle("lsb", parent=styles["Normal"], fontSize=11, leading=14)
    heading_text = ("Pending Leave Requests" if scope == "pending"
                    else f"Leave Requests Reviewed - {MONTH_NAMES[month] + ' ' if month else 'Whole year '}{year}")
    _fl = [x for x in (_flt["emp_id"], _flt["base"], _flt["dept"]) if x]
    if _fl:
        heading_text += " (" + ", ".join(_fl) + ")"
    headers = ["Employee", "Type", "Destination", "Dates", "Days", "Reason", "Status" if scope == "reviewed" else "Decision"]
    data = [headers]
    for r in rows:
        dates = r["start_date"] if (r["half_day"] or r["start_date"] == r["end_date"]) else f"{r['start_date']} - {r['end_date']}"
        if r["half_day"]:
            dates += " (half day - " + {"AM": "morning off", "PM": "afternoon off", "tAM": "morning", "tPM": "afternoon"}[r["half_day"]] + ")"
        status = ""
        if scope == "reviewed":
            status = f"{r['status']}" + (f" by {r['reviewed_by']}" if r["reviewed_by"] else "")
        data.append([
            Paragraph(xml_escape(f"{r['emp_id']} - {r['full_name']}"), small),
            Paragraph(xml_escape(r["type_label"] or ""), small), Paragraph(xml_escape(r["destination"] or "-"), small),
            Paragraph(xml_escape(dates), small), f"{r['days']:g}", Paragraph(xml_escape(r["reason"] or ""), small),
            Paragraph(xml_escape(status), small) if scope == "reviewed" else "",
        ])
    if len(data) == 1:
        data.append(["No requests.", "", "", "", "", "", ""])
    table = Table(data, colWidths=[6.0 * cm, 3.4 * cm, 2.6 * cm, 5.2 * cm, 1.2 * cm, 4.3 * cm, 3.8 * cm], repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, 0), 8.5),
        ("FONTSIZE", (0, 1), (-1, -1), 8), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (4, 0), (4, -1), "RIGHT"),
        ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#BFBFBF")),
        ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story = [Paragraph("TIANMA PRECISION SDN BHD", title), Paragraph(f"<b>{xml_escape(heading_text)}</b>", sub),
             Paragraph(f"Printed {today.strftime('%d %B %Y')}", small), Spacer(1, 8), table]
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=1.2 * cm,
                      bottomMargin=1.2 * cm, title=heading_text).build(story)
    buf.seek(0)
    name = "Leave_Requests_Pending" if scope == "pending" else f"Leave_Requests_{MONTH_NAMES[month] if month else 'Year'}_{year}"
    for part in _fl:
        name += "_" + "".join(ch for ch in part if ch.isalnum())
    return Response(buf.getvalue(), mimetype="application/pdf",
                    headers={"Content-Disposition": f"attachment; filename={name}.pdf"})


def _kwsp_ic_format(ic):
    """12-digit New IC as ######-##-#### (the layout KWSP's e-Caruman CSV
    guide asks for); a passport number is left as it is."""
    digits = "".join(ch for ch in (ic or "") if ch.isdigit())
    if len(digits) == 12 and digits == (ic or "").replace("-", "").strip():
        return f"{digits[:6]}-{digits[6:8]}-{digits[8:]}"
    return (ic or "").strip()


@app.route("/epf-ecaruman-csv/<int:year>/<int:month>")
def epf_ecaruman_csv(year, month):
    """Form A upload file for KWSP i-Akaun (e-Caruman), in the approved CSV
    layout from EPF's "Easy Guide: Preparing CSV File for e-Caruman" (June
    2020) with the header row of KWSP's own "Format Borang A CSV" template:
    one row per member with Member EPF No, Employee Identification No
    (######-##-####), Employee Name, Employee Salary (2 decimals, no thousands
    separator) and the Employer / Employee Amount in whole ringgit. Salary is the EPF wage
    base this payroll used (gross less OT, transport and other deductions)."""
    db = get_db()
    rows = db.execute(
        """SELECT pr.*, e.ic_passport_no, e.full_name, e.epf_no
           FROM payroll_runs pr JOIN employees e ON e.emp_id = pr.emp_id
           WHERE pr.year=? AND pr.month=? AND (pr.epf_employer + pr.epf_employee) > 0
           ORDER BY pr.emp_id""",
        (year, month),
    ).fetchall()
    missing = [f"{r['emp_id']} ({r['full_name']})" for r in rows if not (r["epf_no"] or "").strip()]
    if missing:
        return ("Cannot create the EPF file: these employees have no EPF Member No. on file - add it under "
                "Employees, then try again: " + ", ".join(missing)), 400
    out = io.StringIO(newline="")
    writer = csv.writer(out, lineterminator="\r\n")
    writer.writerow(["Member EPF No", "Employee Identification No", "Employee Name", "Employee Salary",
                     "Employer Amount", "Employee Amount"])  # header exactly as in KWSP's Borang A CSV template
    for r in rows:
        wages = max(round((r["gross_pay"] or 0) - (r["ot_pay"] or 0) - (r["transport_allowance"] or 0)
                          - (r["other_deduction"] or 0), 2), 0)
        writer.writerow([
            str(r["epf_no"]).strip(), _kwsp_ic_format(r["ic_passport_no"]), r["full_name"],
            f"{wages:.2f}", int(round(r["epf_employer"] or 0)), int(round(r["epf_employee"] or 0)),
        ])
    return Response(
        out.getvalue(), mimetype="text/csv",
        headers={"Content-Disposition": f"attachment; filename=EPF_iAkaun_{month:02d}{year:04d}.csv"},
    )


@app.route("/payslip/<emp_id>/<int:year>/<int:month>")
def payslip(emp_id, year, month):
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    result = payroll_calc.get_payroll_result(db, emp_id, year, month)
    return render_template("payslip.html", emp=emp, r=result, year=year, month=month,
                            payment_date=payment_date_for(year, month),
                            socso_base=_payslip_socso_base(db, result),
                            days_in_month=calendar.monthrange(year, month)[1])


def _payslip_socso_base(db, r):
    """The wage SOCSO (and EIS / SKBBK) was worked out on, as shown on the payslip - normally gross pay less any
    Other Deduction. Earlier imported months sometimes used the full gross, or basic + OT only, so the figure is
    checked against the employer contribution actually charged. None (line left off the payslip) if there is no
    contribution or none of those wages explains it, rather than print a base that doesn't match."""
    if not r["socso_employer"]:
        return None
    gross = r["gross_pay"] or 0
    rows = [dict(x) for x in db.execute("SELECT * FROM socso_table ORDER BY wage_lower_bound")]
    for wage in (gross - (r["other_deduction"] or 0), gross, (r["basic_salary"] or 0) + (r["ot_pay"] or 0)):
        if wage > 0 and any(
                abs(payroll_calc._vlookup_bracket(rows, wage, col) - r["socso_employer"]) < 0.005
                for col in ("cat1_employer", "cat2_employer")):
            return round(wage, 2)
    return None


@app.route("/payslip/<emp_id>/range")
def payslip_range(emp_id):
    """One employee's payslips for a span of months (?from=2026-07&to=2026-11), one per A4 page, to print or save
    as a single PDF. Only months that have been run and paid something are included."""
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        abort(404)
    today = datetime.date.today()

    def month_arg(name, default):
        try:
            return datetime.datetime.strptime(request.args.get(name, ""), "%Y-%m").date()
        except ValueError:
            return default

    first = month_arg("from", datetime.date(today.year, 1, 1))
    last = month_arg("to", datetime.date(today.year, today.month, 1))
    runs = db.execute(
        """SELECT year, month FROM payroll_runs WHERE emp_id=? AND finalized_at IS NOT NULL
             AND year * 100 + month BETWEEN ? AND ? ORDER BY year, month""",
        (emp_id, first.year * 100 + first.month, last.year * 100 + last.month),
    ).fetchall()
    runs = [(x["year"], x["month"]) for x in runs]
    reopened = {(x["year"], x["month"]) for x in db.execute("SELECT year, month FROM payroll_reopen")}
    slips = []
    for year, month in runs:
        result = payroll_calc.get_payroll_result(db, emp_id, year, month)
        if not (result["gross_pay"] or result["net_pay"]):
            continue
        slips.append({"year": year, "month": month, "r": result, "payment_date": payment_date_for(year, month),
                      "socso_base": _payslip_socso_base(db, result),
                      "days_in_month": calendar.monthrange(year, month)[1], "not_final": (year, month) in reopened})
    return render_template("payslip_range.html", emp=emp, slips=slips,
                           month_from=first.strftime("%Y-%m"), month_to=last.strftime("%Y-%m"))


@app.route("/employees/<emp_id>/print-ic.pdf")
def employee_print_ic(emp_id):
    """The employee's IC / Passport copies on A4 for printing - photos straightened and placed two to a page, PDFs
    appended as they are. All of them in upload order, or only the files named by ?ids= in that order (top first).
    Printed clean: no header or file names, and the background around each card cut away (?raw=1 keeps the
    background). Brightened for paper: ?light=1 (default), 2 for extra bright, 0 for as photographed."""
    db = get_db()
    emp = db.execute("SELECT full_name FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        abort(404)
    docs = db.execute(
        "SELECT * FROM employee_documents WHERE emp_id=? AND doc_type='IC / Passport Copy' ORDER BY id", (emp_id,)
    ).fetchall()
    picked = list(dict.fromkeys(request.args.getlist("ids", type=int)))
    if picked:
        by_id = {d["id"]: d for d in docs}
        docs = [by_id[i] for i in picked if i in by_id]
    data = _a4_print_pdf(os.path.join(UPLOAD_DIR, emp_id), docs, "", 2, trim=request.args.get("raw") != "1",
                         light=request.args.get("light", 1, type=int))
    if data is None:
        return "There is no IC / Passport copy (PDF, JPG or PNG) to print for this employee.", 404
    return send_file(io.BytesIO(data), mimetype="application/pdf", as_attachment=False,
                     download_name=f"{emp_id}_IC_Passport_A4.pdf")


@app.route("/payroll/<int:year>/<int:month>/<emp_id>/detail")
def payroll_detail(emp_id, year, month):
    """Formula-level breakdown of how every figure was calculated (which
    wage bracket was matched, the unpaid-leave/PCB formulas with actual
    numbers plugged in, etc.) - not just the final RM amounts already shown
    on the Payslip. Always computed live from calculate_payroll() (the same
    single engine the Payslip/Finalize routes use, so the explanation can
    never drift out of sync with the real logic); if this month was already
    finalized, its frozen net pay is compared against today's live figure
    so a mismatch (e.g. attendance edited after finalizing) is surfaced
    honestly instead of silently shown as if it were the saved amount."""
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404

    live = payroll_calc.calculate_payroll(db, emp_id, year, month)
    frozen_row = db.execute(
        "SELECT * FROM payroll_runs WHERE emp_id=? AND year=? AND month=?",
        (emp_id, year, month),
    ).fetchone()
    is_finalized = frozen_row is not None
    mismatch = is_finalized and abs((frozen_row["net_pay"] or 0) - live["net_pay"]) > 0.01

    return render_template(
        "payroll_detail.html", emp=emp, r=live, year=year, month=month,
        is_finalized=is_finalized, mismatch=mismatch,
        frozen_net_pay=(frozen_row["net_pay"] if frozen_row else None),
    )


@app.route("/payroll/<int:year>/<int:month>/<emp_id>/pcb-override", methods=["POST"])
def set_pcb_override(year, month, emp_id):
    """Manually corrects PCB for one finalized employee/month, e.g. to match
    the employee's own official LHDN e-PCB slip when this employer's
    Computerised Method doesn't exactly reproduce LHDN's figure (edge cases
    like irregular voluntary EPF elections). Only valid for an already
    finalized month - the override is stored on its payroll_runs row and
    picked up by calculate_payroll() from then on, including through future
    re-Finalizes."""
    db = get_db()
    existing = db.execute(
        "SELECT 1 FROM payroll_runs WHERE emp_id=? AND year=? AND month=?", (emp_id, year, month)
    ).fetchone()
    if existing is None:
        return "This month hasn't been finalized yet - finalize it first.", 400

    raw = request.form.get("pcb_override", "").strip()
    reason = request.form.get("pcb_override_reason", "").strip() or None
    override_value = float(raw) if raw else None
    _apply_pcb_override(db, emp_id, year, month, override_value, reason)
    db.commit()
    return redirect(url_for("payroll_detail", year=year, month=month, emp_id=emp_id))


def _apply_pcb_override(db, emp_id, year, month, override_value, reason):
    """Stores (or clears, when override_value is None) the manual PCB for one
    finalized employee/month and refreshes the saved figures. Caller commits."""
    db.execute(
        "UPDATE payroll_runs SET pcb_override=?, pcb_override_reason=? WHERE emp_id=? AND year=? AND month=?",
        (override_value, reason, emp_id, year, month),
    )
    # Recompute now so the corrected figure shows everywhere immediately,
    # without waiting for the next Finalize.
    result = payroll_calc.calculate_payroll(db, emp_id, year, month)
    db.execute(
        "UPDATE payroll_runs SET pcb=?, total_deductions=?, net_pay=? WHERE emp_id=? AND year=? AND month=?",
        (result["pcb"], result["total_deductions"], result["net_pay"], emp_id, year, month),
    )
    db.execute(
        """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
           VALUES (?,?,?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET pcb_deducted=excluded.pcb_deducted""",
        (emp_id, year, month, result["gross_pay"], result["epf_employee"], result["pcb"]),
    )
    return result


def _payroll_month_locked(db, year, month):
    """True once a month has been finalized and not reopened."""
    saved = db.execute("SELECT 1 FROM payroll_runs WHERE year=? AND month=? LIMIT 1", (year, month)).fetchone()
    reopened = db.execute("SELECT 1 FROM payroll_reopen WHERE year=? AND month=?", (year, month)).fetchone()
    return bool(saved) and reopened is None


@app.route("/salary-advances", methods=["GET", "POST"])
def salary_advances():
    """Record salary advances paid to staff ahead of payroll. Each one is taken off
    net pay in the payroll month chosen ("Deduct from"), shown on the payslip as
    "Salary Advance". EPF/SOCSO/EIS/PCB are still on the full salary."""
    db = get_db()
    today = datetime.datetime.now(MYT).date()
    error = None
    if request.method == "POST":
        if session.get("hr_role") == "approver":
            abort(403)
        emp_id = (request.form.get("emp_id") or "").strip()
        ym = (request.form.get("deduct_month") or "").strip()   # YYYY-MM
        try:
            amount = round(float((request.form.get("amount") or "").replace(",", "")), 2)
            dy, dm = int(ym[:4]), int(ym[5:7])
        except ValueError:
            amount, dy, dm = 0, 0, 0
        emp = db.execute("SELECT emp_id FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
        if emp is None or amount <= 0 or not dy or not 1 <= dm <= 12:
            error = "Please choose the employee, an amount above 0 and the payroll month to deduct from."
        elif _payroll_month_locked(db, dy, dm):
            error = f"{MONTH_NAMES[dm]} {dy} payroll is already locked - choose a later month (or reopen it first)."
        else:
            db.execute(
                """INSERT INTO salary_advances (emp_id, amount, paid_date, deduct_year, deduct_month, note, recorded_by, recorded_at)
                   VALUES (?,?,?,?,?,?,?,?)""",
                (emp_id, amount, (request.form.get("paid_date") or "").strip() or None, dy, dm,
                 (request.form.get("note") or "").strip()[:200] or None, session.get("hr_username"),
                 datetime.datetime.now(MYT).isoformat(timespec="seconds")))
            db.commit()
            return redirect(url_for("salary_advances"))
    rows = [dict(r) for r in db.execute(
        """SELECT a.*, e.full_name FROM salary_advances a LEFT JOIN employees e ON e.emp_id = a.emp_id
           ORDER BY a.deduct_year DESC, a.deduct_month DESC, a.emp_id""")]
    for r in rows:
        r["locked"] = _payroll_month_locked(db, r["deduct_year"], r["deduct_month"])
    staff = db.execute("SELECT emp_id, full_name FROM employees WHERE status='Active' ORDER BY emp_id").fetchall()
    return render_template("salary_advances.html", rows=rows, staff=staff, error=error,
                           default_month=f"{today.year:04d}-{today.month:02d}", today_iso=today.isoformat())


@app.route("/salary-advances/report")
def salary_advance_report():
    """Printable Salary Advance Report for one payroll month (the month the advances
    are deducted from), with a column for each employee to sign on receipt."""
    db = get_db()
    today = datetime.datetime.now(MYT).date()
    ym = (request.args.get("month") or f"{today.year:04d}-{today.month:02d}").strip()
    try:
        year, month = int(ym[:4]), int(ym[5:7])
        assert 1 <= month <= 12
    except (ValueError, AssertionError):
        abort(400)
    rows = db.execute(
        """SELECT a.*, e.full_name, e.ic_passport_no, e.position, e.department
           FROM salary_advances a LEFT JOIN employees e ON e.emp_id = a.emp_id
           WHERE a.deduct_year=? AND a.deduct_month=? ORDER BY a.emp_id, a.paid_date""", (year, month)).fetchall()
    return render_template("salary_advance_report.html", rows=rows, year=year, month=month,
                           total=round(sum(r["amount"] or 0 for r in rows), 2), printed=today)


def _salary_advance_payees(db, year, month):
    """One OCBC payee row per employee: the total of their salary advances that
    are deducted from this payroll month."""
    return [dict(r) for r in db.execute(
        """SELECT a.emp_id, e.full_name, e.bank_name, e.bank_account_no, e.ic_passport_no,
                  ROUND(SUM(a.amount), 2) AS net_pay, MIN(a.paid_date) AS paid_date
           FROM salary_advances a JOIN employees e ON e.emp_id = a.emp_id
           WHERE a.deduct_year=? AND a.deduct_month=? GROUP BY a.emp_id ORDER BY a.emp_id""",
        (year, month)).fetchall()]


def _advance_value_date(payees):
    today = datetime.datetime.now(MYT).date().isoformat()
    first = min((p["paid_date"] for p in payees if p["paid_date"]), default=None)
    return first if first and first >= today else today


@app.route("/salary-advances/ocbc-file")
def salary_advance_ocbc_pick():
    ym = (request.args.get("month") or "").strip()
    try:
        return redirect(url_for("salary_advance_ocbc_file", year=int(ym[:4]), month=int(ym[5:7])))
    except ValueError:
        abort(400)


@app.route("/salary-advances/<int:year>/<int:month>/ocbc-file")
def salary_advance_ocbc_file(year, month):
    """Review page for the OCBC GIRO file that pays the salary advances recorded
    for this payroll month (same Velocity upload as the salary file)."""
    db = get_db()
    settings = get_ocbc_bank_file_settings(db)
    if not settings["ocbc_branch_code"] or not settings["ocbc_company_account_no"]:
        return ("OCBC bank file settings are incomplete - fill in the Branch No. and "
                "Company Account No. under Settings first."), 400
    payees = _salary_advance_payees(db, year, month)
    if not payees:
        return f"No salary advances recorded for {MONTH_NAMES[month]} {year} payroll.", 400
    value_date = request.args.get("value_date") or _advance_value_date(payees)
    _c, skipped, count, total_cents = _build_ocbc_giro_file(
        db, year, month, value_date, consume_tape_id=False, payees=payees)
    return render_template("ocbc_payment_file_review.html", year=year, month=month,
                           value_date=value_date, skipped=skipped, count=count,
                           total_amount=total_cents / 100, today_iso=datetime.datetime.now(MYT).date().isoformat(),
                           file_title=f"OCBC Payment File for Salary Advances &mdash; {MONTH_NAMES[month]} {year} payroll",
                           download_url=url_for("salary_advance_ocbc_download", year=year, month=month, value_date=value_date),
                           back_url=url_for("salary_advances"))


@app.route("/salary-advances/<int:year>/<int:month>/ocbc-file/download")
def salary_advance_ocbc_download(year, month):
    db = get_db()
    settings = get_ocbc_bank_file_settings(db)
    if not settings["ocbc_branch_code"] or not settings["ocbc_company_account_no"]:
        return ("OCBC bank file settings are incomplete - fill in the Branch No. and "
                "Company Account No. under Settings first."), 400
    payees = _salary_advance_payees(db, year, month)
    value_date = request.args.get("value_date") or _advance_value_date(payees)
    content, _s, count, _t = _build_ocbc_giro_file(
        db, year, month, value_date, consume_tape_id=True, payees=payees,
        txn_desc="SALARY ADVANCE", batch_ref=f"ADVANCE {month:02d}{year:04d}")
    if count == 0:
        return "No salary advances with recognised bank details to pay for this month.", 400
    return Response(content, mimetype="text/plain", headers={
        "Content-Disposition": f"attachment; filename=OCBC_GIRO_ADVANCE_{month:02d}{year:04d}.txt"})


@app.route("/salary-advances/<int:adv_id>/delete", methods=["POST"])
def salary_advance_delete(adv_id):
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    row = db.execute("SELECT deduct_year, deduct_month FROM salary_advances WHERE id=?", (adv_id,)).fetchone()
    if row is None:
        abort(404)
    if _payroll_month_locked(db, row["deduct_year"], row["deduct_month"]):
        abort(400, "That payroll month is locked.")
    db.execute("DELETE FROM salary_advances WHERE id=?", (adv_id,))
    db.commit()
    return redirect(url_for("salary_advances"))


@app.route("/payroll/<int:year>/<int:month>/pcb-bulk", methods=["GET", "POST"])
def pcb_bulk_override(year, month):
    """One page to type in the PCB figures from the LHDN e-PCB calculator for
    everyone who pays PCB this month (instead of opening each Payroll Detail)."""
    db = get_db()
    emps = employed_this_month(db, year, month)
    results = [payroll_calc.get_payroll_result(db, r["emp_id"], year, month) for r in emps]
    saved = {r["emp_id"] for r in db.execute(
        "SELECT emp_id FROM payroll_runs WHERE year=? AND month=?", (year, month)).fetchall()}
    rows = [r for r in results if (r["pcb"] or 0) > 0 or r["pcb_override"] is not None]
    message = None
    if request.method == "POST":
        reason = request.form.get("pcb_override_reason", "").strip() or None
        done, skipped, bad = [], [], []
        for r in rows:
            raw = request.form.get("pcb_" + r["emp_id"], "").strip()
            if not raw:
                continue
            if r["emp_id"] not in saved:
                skipped.append(r["emp_id"])
                continue
            try:
                value = round(float(raw.replace(",", "")), 2)
            except ValueError:
                bad.append(r["emp_id"])
                continue
            if abs(value - float(r["pcb"] or 0)) < 0.005 and r["pcb_override"] is None:
                continue  # already equal to the system figure - nothing to correct
            _apply_pcb_override(db, r["emp_id"], year, month, value, reason)
            done.append(r["emp_id"])
        db.commit()
        message = f"Saved {len(done)} PCB correction(s)" + (f": {', '.join(done)}" if done else "") + "."
        if skipped:
            message += f" Not saved yet (finalize the month first): {', '.join(skipped)}."
        if bad:
            message += f" Could not read the amount for: {', '.join(bad)}."
        results = [payroll_calc.get_payroll_result(db, r["emp_id"], year, month) for r in emps]
        rows = [r for r in results if (r["pcb"] or 0) > 0 or r["pcb_override"] is not None]
    return render_template("payroll_pcb_bulk.html", rows=rows, year=year, month=month,
                           saved=saved, message=message)


@app.route("/payroll/<int:year>/<int:month>/<emp_id>/oversea-override", methods=["POST"])
def set_oversea_override(year, month, emp_id):
    """Pays a fixed overseas incentive for ONE employee/month (e.g. RM500 instead of the RM1,000), decided by
    management. Needs an already finalized, not-yet-locked month; the month is recalculated for that person right away
    (EPF/SOCSO/EIS/PCB/HRD follow the new pay), and the amount survives re-Finalizing. Leave the box blank to clear it."""
    db = get_db()
    if db.execute("SELECT 1 FROM payroll_runs WHERE emp_id=? AND year=? AND month=?", (emp_id, year, month)).fetchone() is None:
        return "This month hasn't been finalized yet - finalize it first.", 400
    if _payroll_locked(db, emp_id, year, month):
        return "This month is locked. Reopen it first.", 400
    raw = request.form.get("oversea_override", "").strip()
    reason = request.form.get("oversea_override_reason", "").strip() or None
    value = round(float(raw), 2) if raw else None
    db.execute(
        "UPDATE payroll_runs SET oversea_override=?, oversea_override_reason=? WHERE emp_id=? AND year=? AND month=?",
        (value, reason if value is not None else None, emp_id, year, month),
    )
    _save_finalized_payroll(db, emp_id, year, month, datetime.datetime.now().isoformat(timespec="seconds"))
    db.commit()
    return redirect(url_for("payroll_detail", year=year, month=month, emp_id=emp_id))


# ---------------- Settings ----------------

# Employer statutory registration numbers - editable on the Settings page,
# stored in payroll_settings keyed as below. Falls back to the values that
# used to be hardcoded (SOCSO_EIS_EMPLOYER_CODE/_MYCOID) so the SOCSO/EIS
# text file export keeps working even before these are filled in here.
EMPLOYER_INFO_FIELDS = [
    ("company_name", "Company Name"),
    ("company_address", "Company Address"),
    ("company_tel", "Telephone No."),
    ("company_fax", "Fax No."),
    ("company_email", "Company Email Address"),
    ("director_name", "Director Name"),
    ("director_hp_no", "Director H/P Number"),
    ("ssm_registration_no", "Company Registration No. (SSM)"),
    ("ssm_old_registration_no", "Company Registration No. (SSM) - Old Number (e.g. 1530564-X)"),
    ("epf_employer_no", "EPF Employer Reference No. (KWSP)"),
    ("socso_eis_employer_code", "SOCSO / EIS Employer Code (PERKESO)"),
    ("income_tax_employer_no", "Income Tax Employer No. (LHDN \"E\" Number)"),
    ("hrdcorp_employer_no", "HRD Corp Employer Registration No."),
]


def get_employer_info(db):
    """{key: value} for every EMPLOYER_INFO_FIELDS key, falling back to the
    legacy hardcoded SOCSO constants for the two fields that used to be
    fixed in code, so nothing breaks before these are filled in here."""
    rows = {r["key"]: r["value"] for r in db.execute(
        "SELECT key, value FROM payroll_settings WHERE key IN ({})".format(
            ",".join("?" * len(EMPLOYER_INFO_FIELDS))
        ),
        [k for k, _ in EMPLOYER_INFO_FIELDS],
    ).fetchall()}
    rows.setdefault("company_name", "TIANMA PRECISION SDN BHD")
    rows.setdefault("ssm_registration_no", SOCSO_EIS_EMPLOYER_MYCOID)
    rows.setdefault("socso_eis_employer_code", SOCSO_EIS_EMPLOYER_CODE)
    return {k: rows.get(k) or "" for k, _ in EMPLOYER_INFO_FIELDS}


@app.route("/settings", methods=["GET", "POST"])
def payroll_settings_page():
    db = get_db()
    error = None
    if request.method == "POST":
        if request.form.get("form") == "employer_info":
            for key, _ in EMPLOYER_INFO_FIELDS:
                db.execute(
                    "INSERT INTO payroll_settings (key, value) VALUES (?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    (key, request.form.get(key, "").strip()),
                )
            db.commit()
            return redirect(url_for("payroll_settings_page"))

        if request.form.get("form") == "ocbc_bank_file":
            for key, _ in OCBC_BANK_FILE_FIELDS:
                db.execute(
                    "INSERT INTO payroll_settings (key, value) VALUES (?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    (key, request.form.get(key, "").strip()),
                )
            db.commit()
            return redirect(url_for("payroll_settings_page"))

        raw = request.form.get("payslip_release_day", "").strip()
        try:
            day = int(raw)
            if not 1 <= day <= 31:
                raise ValueError
        except ValueError:
            error = "Enter a whole number from 1 to 31."
        else:
            db.execute(
                """INSERT INTO payroll_settings (key, value) VALUES ('payslip_release_day', ?)
                   ON CONFLICT(key) DO UPDATE SET value=excluded.value""",
                (str(day),),
            )
            db.commit()

    row = db.execute("SELECT value FROM payroll_settings WHERE key='payslip_release_day'").fetchone()
    release_day = int(row["value"]) if row else PAYMENT_DAY
    logo_row = db.execute("SELECT value FROM payroll_settings WHERE key='company_logo_filename'").fetchone()
    return render_template("settings.html", release_day=release_day, error=error,
                            payment_day=PAYMENT_DAY, employer_info_fields=EMPLOYER_INFO_FIELDS,
                            employer_info=get_employer_info(db),
                            ocbc_bank_file_fields=OCBC_BANK_FILE_FIELDS,
                            ocbc_bank_file_settings=get_ocbc_bank_file_settings(db),
                            company_logo_filename=logo_row["value"] if logo_row else None)


@app.route("/hr/company-logo")
def company_logo():
    """Serves the uploaded company logo (stored under UPLOAD_DIR, the
    persistent volume, not static/ which resets on every deploy)."""
    db = get_db()
    row = db.execute("SELECT value FROM payroll_settings WHERE key='company_logo_filename'").fetchone()
    if not row or not row["value"]:
        abort(404)
    return send_from_directory(os.path.join(UPLOAD_DIR, "company"), row["value"])


@app.route("/hr/company-logo/upload", methods=["POST"])
def company_logo_upload():
    db = get_db()
    file = request.files.get("logo")
    if file is None or file.filename == "":
        return redirect(url_for("payroll_settings_page"))
    original_name = secure_filename(file.filename)
    ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
    if ext not in ALLOWED_PHOTO_EXTENSIONS:
        return "File type not allowed. Use JPG or PNG.", 400

    company_dir = os.path.join(UPLOAD_DIR, "company")
    os.makedirs(company_dir, exist_ok=True)
    old_row = db.execute("SELECT value FROM payroll_settings WHERE key='company_logo_filename'").fetchone()
    if old_row and old_row["value"]:
        old_path = os.path.join(company_dir, old_row["value"])
        if os.path.exists(old_path):
            os.remove(old_path)

    stored_name = f"logo_{uuid.uuid4().hex}.{ext}"
    file.save(os.path.join(company_dir, stored_name))
    db.execute(
        "INSERT INTO payroll_settings (key, value) VALUES ('company_logo_filename', ?) "
        "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
        (stored_name,),
    )
    db.commit()
    return redirect(url_for("payroll_settings_page"))


# ---------------- Mobile Clock-In ----------------

@app.route("/hr/clockin-locations")
def clockin_locations_page():
    """Geofence locations for the mobile Clock In/Out feature, grouped by
    Base (MY/ZJ/CD) - a Base can have any number of locations (e.g.
    several factory sites within MY); staff clocking in via the Staff
    Portal must be within `radius_meters` of at least one location
    belonging to their own Base. Each row can be filled in by typing
    coordinates, or by standing at the location and clicking "Use my
    current location" (browser geolocation)."""
    db = get_db()
    locations_by_base = {base: [] for base in BASE_OPTIONS}
    for r in db.execute("SELECT * FROM clockin_locations ORDER BY base, id").fetchall():
        locations_by_base.setdefault(r["base"], []).append(r)
    pilot_count = db.execute(
        "SELECT COUNT(*) AS c FROM employees WHERE mobile_clockin_enabled='Y'"
    ).fetchone()["c"]
    return render_template("clockin_locations.html", bases=BASE_OPTIONS,
                            locations_by_base=locations_by_base, pilot_count=pilot_count)


@app.route("/hr/clockin-locations/add", methods=["POST"])
def clockin_location_add():
    db = get_db()
    base = request.form.get("base")
    if base not in BASE_OPTIONS:
        abort(400)
    label = request.form.get("label", "").strip()
    lat_raw = request.form.get("lat", "").strip()
    lng_raw = request.form.get("lng", "").strip()
    radius_raw = request.form.get("radius", "").strip()
    db.execute(
        "INSERT INTO clockin_locations (base, label, latitude, longitude, radius_meters) VALUES (?,?,?,?,?)",
        (base, label, float(lat_raw) if lat_raw else None, float(lng_raw) if lng_raw else None,
         float(radius_raw) if radius_raw else 300),
    )
    db.commit()
    return redirect(url_for("clockin_locations_page"))


@app.route("/hr/clockin-locations/<int:location_id>/save", methods=["POST"])
def clockin_location_save(location_id):
    db = get_db()
    label = request.form.get("label", "").strip()
    lat_raw = request.form.get("lat", "").strip()
    lng_raw = request.form.get("lng", "").strip()
    radius_raw = request.form.get("radius", "").strip()
    db.execute(
        "UPDATE clockin_locations SET label=?, latitude=?, longitude=?, radius_meters=? WHERE id=?",
        (label, float(lat_raw) if lat_raw else None, float(lng_raw) if lng_raw else None,
         float(radius_raw) if radius_raw else 300, location_id),
    )
    db.commit()
    return redirect(url_for("clockin_locations_page"))


@app.route("/hr/clockin-locations/<int:location_id>/delete", methods=["POST"])
def clockin_location_delete(location_id):
    db = get_db()
    db.execute("DELETE FROM clockin_locations WHERE id=?", (location_id,))
    db.commit()
    return redirect(url_for("clockin_locations_page"))


@app.route("/where-am-i")
def where_am_i():
    """Public, no-login GPS helper - a staff member (e.g. at a China Base
    HR can't visit in person to set up) opens this on their own phone,
    taps the button, and gets their coordinates in large text to
    screenshot/copy and send back to HR for the Clock-In Locations
    page. Reads nothing, saves nothing - purely client-side."""
    return render_template("where_am_i.html")


# ---------------- Recruitment / Careers ----------------
# Public online version of the paper "TM-Job Application Form": candidates
# fill it in themselves at /careers/apply (no login, same treatment as
# /where-am-i above), HR reviews and decides at /hr/recruitment.

RECRUITMENT_UPLOAD_DIR_NAME = "recruitment"

# Repeating sections use a fixed number of blank row slots on the form
# (simplest thing that works for a form this size on a phone) rather than
# JS-driven add/remove rows; only non-blank rows are kept when saving.
CAREERS_FAMILY_ROWS = 4
CAREERS_EDUCATION_ROWS = 3
CAREERS_OTHER_QUALIFICATION_ROWS = 2
CAREERS_LANGUAGE_ROWS = 3
CAREERS_EMPLOYMENT_ROWS = 3

# Form field name -> doc_type label stored against each uploaded file. Each
# field accepts multiple files (e.g. several certificates at once).
CAREERS_DOCUMENT_FIELDS = [
    ("doc_resume", "Resume / CV"),
    ("doc_certificates", "Certificate / Diploma"),
    ("doc_license", "License"),
    ("doc_other", "Other Supporting Document"),
]


def _collect_indexed_rows(form, prefix, fields, count):
    """Collects form fields named '{prefix}_{field}_{i}' for i in
    range(count) into a list of dicts, one per row, dropping rows where
    every field is blank."""
    rows = []
    for i in range(count):
        row = {f: (form.get(f"{prefix}_{f}_{i}", "") or "").strip() for f in fields}
        if any(row.values()):
            rows.append(row)
    return rows


@app.route("/careers/apply", methods=["GET", "POST"])
def careers_apply():
    if request.method == "GET":
        return render_template(
            "careers_apply.html",
            family_rows=range(CAREERS_FAMILY_ROWS), education_rows=range(CAREERS_EDUCATION_ROWS),
            other_qualification_rows=range(CAREERS_OTHER_QUALIFICATION_ROWS),
            language_rows=range(CAREERS_LANGUAGE_ROWS), employment_rows=range(CAREERS_EMPLOYMENT_ROWS),
        )

    f = request.form
    full_name = (f.get("full_name") or "").strip()
    if not full_name or f.get("declaration_agreed") != "on":
        return "Full name and agreeing to the declaration are both required.", 400

    family = _collect_indexed_rows(f, "family", ["name", "relationship", "dob", "occupation", "employer"], CAREERS_FAMILY_ROWS)
    education = _collect_indexed_rows(f, "edu", ["from", "to", "institution", "certificate"], CAREERS_EDUCATION_ROWS)
    other_quals = _collect_indexed_rows(f, "oq", ["from", "to", "institution", "course"], CAREERS_OTHER_QUALIFICATION_ROWS)
    languages = _collect_indexed_rows(f, "lang", ["language", "speak", "read", "write"], CAREERS_LANGUAGE_ROWS)
    employment = _collect_indexed_rows(
        f, "emp",
        ["employer_name", "job_title", "supervisor_title", "from", "to", "duties",
         "basic_salary", "gross_salary", "bonus_months", "other_allowances", "reasons_leaving"],
        CAREERS_EMPLOYMENT_ROWS,
    )

    db = get_db()
    now = datetime.datetime.now(MYT).isoformat(timespec="seconds")
    cur = db.execute(
        """INSERT INTO job_applications (
            submitted_at, status, position_applied,
            salutation, full_name, chinese_name, gender, ic_passport_no, marital_status, ic_color,
            date_of_birth, age, height_cm, weight_kg,
            address, home_tel_no, office_tel_no, home_telephone, handphone_no, email,
            religion, race, dialect, place_of_birth, nationality,
            driving_license, driving_license_class, car_owner,
            national_service_status, national_service_ord, national_service_vocation, national_service_last_rank,
            family_particulars_json, education_json, other_qualifications_json, languages_json,
            computer_skills,
            health_illness, health_illness_details, health_treatment, health_treatment_details,
            smoke_vape, smoke_vape_details, hobbies, memberships,
            employment_history_json, notice_period, earliest_start_date, expected_salary,
            reference_1_name, reference_1_occupation, reference_1_address, reference_1_tel, reference_1_years_known,
            reference_2_name, reference_2_occupation, reference_2_address, reference_2_tel, reference_2_years_known,
            supp_relatives_in_group, supp_relatives_in_group_details,
            supp_family_similar_industry, supp_family_similar_industry_details,
            supp_suspended_discharged, supp_suspended_discharged_details,
            supp_financial_embarrassment, supp_financial_embarrassment_details,
            supp_police_investigation, supp_police_investigation_details,
            supp_business_share, supp_business_share_details,
            supp_directorship, supp_directorship_details,
            emergency_contact_1_name, emergency_contact_1_relationship, emergency_contact_1_address,
            emergency_contact_1_email, emergency_contact_1_home_tel, emergency_contact_1_office_tel, emergency_contact_1_handphone,
            emergency_contact_2_name, emergency_contact_2_relationship, emergency_contact_2_address,
            emergency_contact_2_email, emergency_contact_2_home_tel, emergency_contact_2_office_tel, emergency_contact_2_handphone,
            declaration_agreed, applicant_signature_name, declaration_date
        ) VALUES (?,?,?, ?,?,?,?,?,?,?, ?,?,?,?, ?,?,?,?,?,?, ?,?,?,?,?, ?,?,?, ?,?,?,?, ?,?,?,?, ?, ?,?,?,?, ?,?,?,?, ?,?,?,?, ?,?,?,?,?, ?,?,?,?,?, ?,?,?,?,?,?,?,?,?,?,?,?,?,? , ?,?,?,?,?,?,?, ?,?,?,?,?,?,?, ?,?,?)""",
        (
            now, "New", f.get("position_applied"),
            f.get("salutation"), full_name, f.get("chinese_name"), f.get("gender"), f.get("ic_passport_no"), f.get("marital_status"), f.get("ic_color"),
            f.get("date_of_birth"), f.get("age"), f.get("height_cm"), f.get("weight_kg"),
            f.get("address"), f.get("home_tel_no"), f.get("office_tel_no"), f.get("home_telephone"), f.get("handphone_no"), f.get("email"),
            f.get("religion"), f.get("race"), f.get("dialect"), f.get("place_of_birth"), f.get("nationality"),
            f.get("driving_license"), f.get("driving_license_class"), f.get("car_owner"),
            f.get("national_service_status"), f.get("national_service_ord"), f.get("national_service_vocation"), f.get("national_service_last_rank"),
            json.dumps(family), json.dumps(education), json.dumps(other_quals), json.dumps(languages),
            f.get("computer_skills"),
            f.get("health_illness"), f.get("health_illness_details"), f.get("health_treatment"), f.get("health_treatment_details"),
            f.get("smoke_vape"), f.get("smoke_vape_details"), f.get("hobbies"), f.get("memberships"),
            json.dumps(employment), f.get("notice_period"), f.get("earliest_start_date"), f.get("expected_salary"),
            f.get("reference_1_name"), f.get("reference_1_occupation"), f.get("reference_1_address"), f.get("reference_1_tel"), f.get("reference_1_years_known"),
            f.get("reference_2_name"), f.get("reference_2_occupation"), f.get("reference_2_address"), f.get("reference_2_tel"), f.get("reference_2_years_known"),
            f.get("supp_relatives_in_group"), f.get("supp_relatives_in_group_details"),
            f.get("supp_family_similar_industry"), f.get("supp_family_similar_industry_details"),
            f.get("supp_suspended_discharged"), f.get("supp_suspended_discharged_details"),
            f.get("supp_financial_embarrassment"), f.get("supp_financial_embarrassment_details"),
            f.get("supp_police_investigation"), f.get("supp_police_investigation_details"),
            f.get("supp_business_share"), f.get("supp_business_share_details"),
            f.get("supp_directorship"), f.get("supp_directorship_details"),
            f.get("emergency_contact_1_name"), f.get("emergency_contact_1_relationship"), f.get("emergency_contact_1_address"),
            f.get("emergency_contact_1_email"), f.get("emergency_contact_1_home_tel"), f.get("emergency_contact_1_office_tel"), f.get("emergency_contact_1_handphone"),
            f.get("emergency_contact_2_name"), f.get("emergency_contact_2_relationship"), f.get("emergency_contact_2_address"),
            f.get("emergency_contact_2_email"), f.get("emergency_contact_2_home_tel"), f.get("emergency_contact_2_office_tel"), f.get("emergency_contact_2_handphone"),
            "Y", full_name, f.get("declaration_date"),
        ),
    )
    app_id = cur.lastrowid
    app_dir = os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id))

    photo = request.files.get("photo")
    if photo and photo.filename:
        original_name = secure_filename(photo.filename)
        ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
        if ext in ALLOWED_PHOTO_EXTENSIONS:
            os.makedirs(app_dir, exist_ok=True)
            stored_name = f"photo_{uuid.uuid4().hex}.{ext}"
            photo.save(os.path.join(app_dir, stored_name))
            db.execute("UPDATE job_applications SET photo_stored_name=? WHERE id=?", (stored_name, app_id))

    for field_name, doc_type in CAREERS_DOCUMENT_FIELDS:
        for doc_file in request.files.getlist(field_name):
            if not doc_file or not doc_file.filename:
                continue
            original_name = secure_filename(doc_file.filename)
            ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
            if ext not in ALLOWED_DOC_EXTENSIONS:
                continue
            os.makedirs(app_dir, exist_ok=True)
            stored_name = f"{uuid.uuid4().hex}_{original_name}"
            doc_file.save(os.path.join(app_dir, stored_name))
            db.execute(
                """INSERT INTO job_application_documents (application_id, doc_type, original_name, stored_name, uploaded_at)
                   VALUES (?,?,?,?,?)""",
                (app_id, doc_type, original_name, stored_name, now),
            )

    db.commit()
    return redirect(url_for("careers_thank_you"))


@app.route("/careers/thank-you")
def careers_thank_you():
    return render_template("careers_thank_you.html")


def _can_review_application(application):
    """Full HR (role='admin') can always see everything; a role='approver'
    reviewer account only sees the one application it's been assigned to
    (job_applications.assigned_reviewer_username), same restriction shape
    as a Leave Approver only seeing their own assigned employees."""
    if session.get("hr_role") != "approver":
        return True
    return application["assigned_reviewer_username"] == session.get("hr_username")


@app.route("/hr/recruitment/<int:app_id>/generate-bank-info-link", methods=["POST"])
def recruitment_generate_bank_info_link(app_id):
    """Creates (if not already set) a long random token for this
    application, giving HR a no-login link to send the candidate so they
    can fill in their own Bank Name/Account No/EPF No/Tax No directly -
    see careers_bank_info() below. The token never expires/rotates once
    generated, so the same link keeps working if HR needs to resend it."""
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    if not application["bank_info_token"]:
        db.execute(
            "UPDATE job_applications SET bank_info_token=? WHERE id=?",
            (uuid.uuid4().hex, app_id),
        )
        db.commit()
    return redirect(url_for("recruitment_detail", app_id=app_id))


@app.route("/careers/bank-info/<token>", methods=["GET", "POST"])
def careers_bank_info(token):
    """Public, no-login page a candidate reaches via the link HR sends
    them (see recruitment_generate_bank_info_link above) - lets them type
    in their own Bank Name/Account No/EPF No/Tax No directly into their
    job_applications row, the same 'For Official Use' fields HR would
    otherwise have to type in by hand from a phone call or message. The
    token is a long random uuid4 hex, unguessable, so knowing it is
    treated as the candidate's authorization - same trust model as the
    /careers/apply form itself having no login."""
    db = get_db()
    _ensure_candidate_lock_columns(db)
    application = db.execute(
        "SELECT * FROM job_applications WHERE bank_info_token=?", (token,)
    ).fetchone()
    if application is None:
        abort(404)
    if application["docs_locked"] == "Y":
        return redirect(url_for("careers_documents", token=token))
    if request.method == "POST":
        # Only the bank details: EPF / tax numbers are filled in by HR (a candidate would otherwise blank them).
        db.execute(
            """UPDATE job_applications SET bank_name=?, bank_account_no=? WHERE id=?""",
            ((request.form.get("bank_name") or "").strip() or None,
             (request.form.get("bank_account_no") or "").strip() or None, application["id"]),
        )
        db.commit()
        application = db.execute("SELECT * FROM job_applications WHERE id=?", (application["id"],)).fetchone()
        return render_template("careers_bank_info.html", a=application, saved=True, token=token, position=_offered_position(db, application))
    return render_template("careers_bank_info.html", a=application, saved=False, token=token, position=_offered_position(db, application))


# ---- Candidate document checklist (public link, same token as the bank-details link) ----
# One link per candidate: they upload each required document into its own slot and HR sees a tick-list
# (Recruitment list column + candidate page), so nothing is forgotten.
CANDIDATE_DOC_CHECKLIST = [
    # key, label (stored as the document type), hint shown to the candidate, images only?
    ("signed_loe", "Signed Letter of Employment", "Sign the letter we sent you, then upload a clear photo or scan.", False),
    ("ic", "I/C copy (front and back)", "Front and back of your I/C. You can choose 2 files, or one file with both sides.", False),
    ("medical", "Medical check-up report", "The report from your medical check-up.", False),
    ("passport", "Passport copy", "The photo page of your passport. No passport yet? Apply for one now and upload it when you receive it.", False),
    ("visa", "Visa Copy", "A copy of your visa (the page showing your name and visa details), e.g. the China visa for work trips. Still applying? Upload it when you receive it.", False),
    ("photo", "Passport-size photo", "A recent passport-size photo (JPG or PNG).", True),
    ("bank_proof", "Bank account proof (statement or bank book)", "A bank statement, or the first page of your bank book, showing your name and account number.", False),
]
WORKWEAR_SIZES = ["XS", "S", "M", "L", "XL", "XXL", "XXXL"]
# The factory's workwear chart: weight (kg) down, height (cm) across; "" = no size listed for that combination.
WORKWEAR_CHART_HEIGHTS = [154, 158, 162, 166, 170, 174, 178, 182, 186]
WORKWEAR_CHART = [
    (40, ["XS", "XS", "", "", "", "", "", "", ""]),
    (45, ["XS", "XS", "XS", "", "", "", "", "", ""]),
    (50, ["S", "S", "XS, S", "XS", "S", "M", "", "", ""]),
    (55, ["M", "M", "S, M", "S, M", "S", "M", "", "", ""]),
    (60, ["", "L", "M, L", "M", "S, M", "M", "", "", ""]),
    (65, ["", "", "L, XL", "L", "M", "L", "XL", "XXL", ""]),
    (70, ["", "", "XL", "XL", "L", "L", "XL", "XXL", "XXL"]),
    (75, ["", "", "", "XXL", "XL", "XL", "XXL", "XXL", "XXL"]),
    (80, ["", "", "", "XXL", "XXL", "XL", "XXL", "XXL", "XXXL"]),
    (85, ["", "", "", "", "XXXL", "XXL", "XXXL", "XXXL", "XXXL"]),
    (90, ["", "", "", "", "", "XXXL", "XXXL", "XXXL", "XXXL"]),
]
SHOE_SIZES = {str(n): 225 + (n - 35) * 5 for n in range(35, 46)}      # EU size -> foot length (mm), as on the factory's chart
CANDIDATE_DOC_MAX_BYTES = 10 * 1024 * 1024
CANDIDATE_DOC_MAX_PER_ITEM = 6


def _visa_required(application):
    """A visa copy is needed from foreign candidates only. HR can force it with visa_override ('Y' = needed,
    'N' = not needed); otherwise it follows the nationality on the application (Malaysian = not needed)."""
    keys = application.keys()
    override = (application["visa_override"] or "") if "visa_override" in keys else ""
    if override == "Y":
        return True
    if override == "N":
        return False
    nat = ((application["nationality"] or "") if "nationality" in keys else "").strip().lower()
    return "malaysia" not in nat


def _candidate_checklist(db, application):
    """[{key, label, hint, images_only, count, done}] - the tick-list for one candidate (last item: bank details)."""
    have = {}
    for r in db.execute("SELECT doc_type, COUNT(*) AS n FROM job_application_documents WHERE application_id=? GROUP BY doc_type",
                        (application["id"],)).fetchall():
        have[r["doc_type"]] = r["n"]
    items = [{"key": k, "label": lbl, "hint": hint, "images_only": img, "count": have.get(lbl, 0), "done": have.get(lbl, 0) > 0}
             for k, lbl, hint, img in CANDIDATE_DOC_CHECKLIST if k != "visa" or _visa_required(application)]
    ww, shoe = (application["workwear_size"] or "") if "workwear_size" in application.keys() else "", \
               (application["shoe_size"] or "") if "shoe_size" in application.keys() else ""
    sizes_done = bool(ww and shoe)
    sizes_item = {"key": "sizes", "label": "Workwear size and shoe size", "hint": "For your work uniform and safety shoes.", "images_only": False,
                  "count": 1 if sizes_done else 0, "done": sizes_done, "workwear": ww, "shoe": shoe,
                  "value": (f"{ww} / shoe {shoe}" if sizes_done else ((f"{ww}" if ww else "") + (f" / shoe {shoe}" if shoe else "")).strip(" /"))}
    idx = next((n for n, i in enumerate(items) if i["key"] == "photo"), len(items) - 1) + 1
    items.insert(idx, sizes_item)
    bank_done = bool((application["bank_name"] or "").strip() and (application["bank_account_no"] or "").strip())
    items.append({"key": "bank", "label": "Bank name and account number", "hint": "For salary payment.", "images_only": False,
                  "count": 1 if bank_done else 0, "done": bank_done})
    return items


def _candidate_link(application):
    """The candidate's upload link, always https on the live site (the proxy hands the app plain http)."""
    url = url_for("careers_documents", token=application["bank_info_token"], _external=True)
    if url.startswith("http://") and not url.startswith(("http://localhost", "http://127.0.0.1")):
        url = "https://" + url[len("http://"):]
    return url


@app.route("/hr/recruitment/<int:app_id>/name", methods=["POST"])
def recruitment_set_name(app_id):
    """HR corrects a candidate's name (e.g. the candidate typed their I/C number into the name box)."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    if db.execute("SELECT 1 FROM job_applications WHERE id=?", (app_id,)).fetchone() is None:
        abort(404)
    name = " ".join((request.form.get("full_name") or "").split())[:200]
    if name:
        db.execute("UPDATE job_applications SET full_name=? WHERE id=?", (name, app_id))
        db.commit()
    return redirect(url_for("recruitment_detail", app_id=app_id))


@app.route("/hr/recruitment/<int:app_id>/date-of-birth", methods=["POST"])
def recruitment_set_dob(app_id):
    """HR corrects a candidate's date of birth (e.g. the candidate typed day and month the wrong way round); the
    age is worked out again from it."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    if db.execute("SELECT 1 FROM job_applications WHERE id=?", (app_id,)).fetchone() is None:
        abort(404)
    raw = (request.form.get("date_of_birth") or "").strip()
    try:
        dob = datetime.date.fromisoformat(raw)
    except ValueError:
        return redirect(url_for("recruitment_detail", app_id=app_id))
    today = datetime.datetime.now(MYT).date()
    if not (datetime.date(1940, 1, 1) <= dob <= today):
        return redirect(url_for("recruitment_detail", app_id=app_id))
    age = today.year - dob.year - ((today.month, today.day) < (dob.month, dob.day))
    db.execute("UPDATE job_applications SET date_of_birth=?, age=? WHERE id=?", (dob.isoformat(), str(age), app_id))
    db.commit()
    return redirect(url_for("recruitment_detail", app_id=app_id) + "#personal-info")


@app.route("/hr/recruitment/<int:app_id>/family-dob/<int:idx>", methods=["POST"])
def recruitment_set_family_dob(app_id, idx):
    """HR corrects the date of birth of one family member on the application (the list is kept in the
    application's family_particulars_json)."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    row = db.execute("SELECT family_particulars_json FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if row is None:
        abort(404)
    back = url_for("recruitment_detail", app_id=app_id) + "#family"
    try:
        family = json.loads(row["family_particulars_json"] or "[]")
        dob = datetime.date.fromisoformat((request.form.get("dob") or "").strip())
    except (ValueError, TypeError):
        return redirect(back)
    if not (0 <= idx < len(family)) or not (datetime.date(1900, 1, 1) <= dob <= datetime.datetime.now(MYT).date()):
        return redirect(back)
    family[idx]["dob"] = dob.isoformat()
    db.execute("UPDATE job_applications SET family_particulars_json=? WHERE id=?", (json.dumps(family, ensure_ascii=False), app_id))
    db.commit()
    return redirect(back)


@app.route("/hr/recruitment/<int:app_id>/sizes", methods=["POST"])
def recruitment_set_sizes(app_id):
    """HR enters / corrects the candidate's workwear and shoe size (e.g. sent by WhatsApp)."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    _ensure_candidate_lock_columns(db)
    if db.execute("SELECT 1 FROM job_applications WHERE id=?", (app_id,)).fetchone() is None:
        abort(404)
    ww, shoe = request.form.get("workwear_size", ""), request.form.get("shoe_size", "")
    db.execute("UPDATE job_applications SET workwear_size=?, shoe_size=? WHERE id=?",
               (ww if ww in WORKWEAR_SIZES else None, shoe if shoe in SHOE_SIZES else None, app_id))
    db.commit()
    return redirect(url_for("recruitment_detail", app_id=app_id) + "#employment-letter")


@app.route("/hr/recruitment/<int:app_id>/visa-required", methods=["POST"])
def recruitment_set_visa_required(app_id):
    """HR says whether this candidate needs to supply a visa copy (auto = by nationality, Malaysian = not needed)."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    _ensure_candidate_lock_columns(db)
    if db.execute("SELECT 1 FROM job_applications WHERE id=?", (app_id,)).fetchone() is None:
        abort(404)
    val = request.form.get("visa_override", "")
    db.execute("UPDATE job_applications SET visa_override=? WHERE id=?", (val if val in ("Y", "N") else None, app_id))
    db.commit()
    return redirect(url_for("recruitment_detail", app_id=app_id) + "#employment-letter")


def _candidate_reminder(application, checklist):
    """A ready-to-send WhatsApp message listing what is still missing, with the upload link (None if nothing is missing)."""
    missing = [i["label"] for i in checklist if not i["done"]]
    if not missing or not application["bank_info_token"]:
        return None
    name = (application["full_name"] or "there").strip().title()      # the full name
    url = _candidate_link(application)
    return (f"Hi {name},\n\nPlease upload the following for your Tianma Precision job offer:\n"
            + "\n".join(f"- {m}" for m in missing)
            + f"\n\nUpload here: {url}\n\nThank you.\nLinda Lim, HR, Tianma Precision Sdn Bhd")


def _checklist_progress_map(db, applications):
    """{application_id: (done, total)} for the Recruitment list."""
    total = len(CANDIDATE_DOC_CHECKLIST) + 2        # + sizes + bank details (less 1 if no visa is needed)
    labels = {lbl: k for k, lbl, _h, _i in CANDIDATE_DOC_CHECKLIST}
    have = {}
    for r in db.execute("SELECT DISTINCT application_id, doc_type FROM job_application_documents").fetchall():
        if r["doc_type"] in labels:
            have.setdefault(r["application_id"], set()).add(r["doc_type"])
    out = {}
    for a in applications:
        got = set(have.get(a["id"], ()))
        a_total = total
        if not _visa_required(a):
            got.discard("Visa Copy")
            a_total -= 1
        done = len(got)
        if (a["bank_name"] or "").strip() and (a["bank_account_no"] or "").strip():
            done += 1
        if "workwear_size" in a.keys() and a["workwear_size"] and a["shoe_size"]:
            done += 1
        out[a["id"]] = (done, a_total)
    return out


def _offered_position(db, application):
    """The position offered in the Employment Letter box, else the one applied for."""
    try:
        row = db.execute("SELECT position FROM job_application_offers WHERE application_id=?", (application["id"],)).fetchone()
        offered = (row["position"] or "").strip() if row else ""
    except sqlite3.OperationalError:
        offered = ""
    return offered or application["position_applied"]


def _ensure_candidate_lock_columns(db):
    """Columns for "HR has reviewed the documents - locked" and the candidate's re-upload request (added on first use)."""
    try:
        cols = [r[1] for r in db.execute("PRAGMA table_info(job_applications)").fetchall()]
        for col in ("docs_locked", "docs_locked_by", "docs_locked_at", "reupload_request", "reupload_requested_at", "docs_seen_at",
                    "workwear_size", "shoe_size", "visa_override"):
            if col not in cols:
                db.execute(f"ALTER TABLE job_applications ADD COLUMN {col} TEXT")
        db.commit()
    except sqlite3.OperationalError:
        pass


@app.route("/hr/recruitment/<int:app_id>/documents-review", methods=["POST"])
def recruitment_documents_review(app_id):
    """HR confirms the candidate's documents are complete and correct (lock), lets the candidate re-upload (unlock /
    approve a re-upload request), or declines a re-upload request."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    _ensure_candidate_lock_columns(db)
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    action = request.form.get("action")
    now = datetime.datetime.now(MYT).isoformat(timespec="seconds")
    back = url_for("recruitment_detail", app_id=app_id) + "#employment-letter"
    if action == "lock":
        if not all(i["done"] for i in _candidate_checklist(db, application)):
            return redirect(back)       # only when every item has been received
        hr_user = db.execute("SELECT full_name FROM hr_users WHERE username=?", (session.get("hr_username"),)).fetchone()
        db.execute("UPDATE job_applications SET docs_locked='Y', docs_locked_by=?, docs_locked_at=?, reupload_request=NULL, "
                   "reupload_requested_at=NULL WHERE id=?", ((hr_user["full_name"] if hr_user else session.get("hr_username")), now, app_id))
    elif action == "unlock":
        db.execute("UPDATE job_applications SET docs_locked=NULL, reupload_request=NULL, reupload_requested_at=NULL WHERE id=?", (app_id,))
    elif action == "decline":
        db.execute("UPDATE job_applications SET reupload_request=NULL, reupload_requested_at=NULL WHERE id=?", (app_id,))
    db.commit()
    return redirect(back)


@app.route("/careers/documents/<token>/request-reupload", methods=["POST"])
def careers_documents_request_reupload(token):
    """A candidate whose documents are locked asks HR for permission to replace something."""
    db = get_db()
    _ensure_candidate_lock_columns(db)
    application = db.execute("SELECT * FROM job_applications WHERE bank_info_token=?", (token,)).fetchone()
    if application is None:
        abort(404)
    msg = (request.form.get("reason") or "").strip()[:500]
    if application["docs_locked"] == "Y" and msg:
        db.execute("UPDATE job_applications SET reupload_request=?, reupload_requested_at=? WHERE id=?",
                   (msg, datetime.datetime.now(MYT).isoformat(timespec="seconds"), application["id"]))
        db.commit()
    return redirect(url_for("careers_documents", token=token, asked="1"))


def _ensure_doc_source(db):
    """job_application_documents.source ('candidate' / 'hr') and a log of files a candidate deleted - added on first use."""
    try:
        cols = [r[1] for r in db.execute("PRAGMA table_info(job_application_documents)").fetchall()]
        if cols and "source" not in cols:
            db.execute("ALTER TABLE job_application_documents ADD COLUMN source TEXT")
        db.execute("""CREATE TABLE IF NOT EXISTS candidate_doc_deletions (
            id INTEGER PRIMARY KEY AUTOINCREMENT, application_id INTEGER NOT NULL, doc_type TEXT, original_name TEXT, deleted_at TEXT)""")
        db.commit()
    except sqlite3.OperationalError:
        pass


@app.route("/careers/documents/<token>/file/<int:doc_id>")
def careers_documents_file(token, doc_id):
    """The candidate opens a file that is on his checklist (uploaded by him, or added by HR for him)."""
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE bank_info_token=?", (token,)).fetchone()
    if application is None:
        abort(404)
    doc = db.execute("SELECT * FROM job_application_documents WHERE id=? AND application_id=?", (doc_id, application["id"])).fetchone()
    if doc is None or doc["doc_type"] not in {lbl for _k, lbl, _h, _i in CANDIDATE_DOC_CHECKLIST}:
        abort(404)
    resp = send_from_directory(os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(application["id"])), doc["stored_name"],
                               as_attachment=False, download_name=doc["original_name"])
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["Cache-Control"] = "private, no-store"
    return resp


@app.route("/careers/documents/<token>/delete/<int:doc_id>", methods=["POST"])
def careers_documents_delete(token, doc_id):
    """A candidate removes a file THEY uploaded (e.g. the wrong one) - only while HR has not locked the documents."""
    db = get_db()
    _ensure_candidate_lock_columns(db)
    _ensure_doc_source(db)
    application = db.execute("SELECT * FROM job_applications WHERE bank_info_token=?", (token,)).fetchone()
    if application is None:
        abort(404)
    if application["docs_locked"] != "Y":
        doc = db.execute("SELECT * FROM job_application_documents WHERE id=? AND application_id=? AND source='candidate'",
                         (doc_id, application["id"])).fetchone()
        if doc is not None and doc["doc_type"] in {lbl for _k, lbl, _h, _i in CANDIDATE_DOC_CHECKLIST}:
            try:
                os.remove(os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(application["id"]), doc["stored_name"]))
            except OSError:
                pass
            db.execute("DELETE FROM job_application_documents WHERE id=?", (doc_id,))
            if application["photo_stored_name"] == doc["stored_name"]:
                db.execute("UPDATE job_applications SET photo_stored_name=NULL WHERE id=?", (application["id"],))
            db.execute("INSERT INTO candidate_doc_deletions (application_id, doc_type, original_name, deleted_at) VALUES (?,?,?,?)",
                       (application["id"], doc["doc_type"], doc["original_name"], datetime.datetime.now(MYT).isoformat(timespec="seconds")))
            db.commit()
    return redirect(url_for("careers_documents", token=token, deleted="1"))


def _take_new_candidate_files(db, application):
    """Files the candidate uploaded since HR last opened this page (shown once), then marks them seen."""
    if session.get("hr_role") == "approver":
        return []
    _ensure_doc_source(db)
    seen = ""
    try:
        seen = application["docs_seen_at"] or ""
    except (IndexError, KeyError):
        pass
    rows = db.execute("""SELECT doc_type, original_name, uploaded_at FROM job_application_documents
                         WHERE application_id=? AND source='candidate' AND uploaded_at > ? ORDER BY id""",
                      (application["id"], seen)).fetchall()
    db.execute("UPDATE job_applications SET docs_seen_at=? WHERE id=?",
               (datetime.datetime.now(MYT).isoformat(timespec="seconds"), application["id"]))
    db.commit()
    return rows


def _unseen_uploads_map(db):
    """{application_id: number of candidate files HR has not looked at yet} for the Recruitment list."""
    _ensure_candidate_lock_columns(db)
    _ensure_doc_source(db)
    return {r["application_id"]: r["n"] for r in db.execute(
        """SELECT d.application_id, COUNT(*) AS n FROM job_application_documents d
           JOIN job_applications ja ON ja.id = d.application_id
           WHERE d.source='candidate' AND d.uploaded_at > COALESCE(ja.docs_seen_at, '') GROUP BY d.application_id""").fetchall()}


def _deleted_by_candidate(db, app_id):
    _ensure_doc_source(db)
    return db.execute("SELECT doc_type, original_name, deleted_at FROM candidate_doc_deletions WHERE application_id=? ORDER BY id DESC LIMIT 8",
                      (app_id,)).fetchall()


@app.route("/careers/documents/<token>", methods=["GET", "POST"])
def careers_documents(token):
    """Public page for a candidate to upload the documents HR asked for (no login - the long random token in the
    link is the authorisation, same as the bank-details page)."""
    db = get_db()
    _ensure_candidate_lock_columns(db)
    _ensure_doc_source(db)
    application = db.execute("SELECT * FROM job_applications WHERE bank_info_token=?", (token,)).fetchone()
    if application is None:
        abort(404)
    message, errors = None, []
    locked = application["docs_locked"] == "Y"
    if locked and request.method == "POST":
        return redirect(url_for("careers_documents", token=token))   # reviewed by HR: no changes without approval
    if request.method == "POST":
        app_dir = os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(application["id"]))
        now = datetime.datetime.now(MYT).isoformat(timespec="seconds")
        saved = 0
        ww, shoe = request.form.get("workwear_size", ""), request.form.get("shoe_size", "")
        if ww in WORKWEAR_SIZES or shoe in SHOE_SIZES:
            db.execute("UPDATE job_applications SET workwear_size=COALESCE(NULLIF(?, ''), workwear_size), "
                       "shoe_size=COALESCE(NULLIF(?, ''), shoe_size) WHERE id=?",
                       (ww if ww in WORKWEAR_SIZES else "", shoe if shoe in SHOE_SIZES else "", application["id"]))
            db.commit()
            application = db.execute("SELECT * FROM job_applications WHERE id=?", (application["id"],)).fetchone()
            saved += 1
        existing = {r["doc_type"]: r["n"] for r in db.execute(
            "SELECT doc_type, COUNT(*) AS n FROM job_application_documents WHERE application_id=? GROUP BY doc_type",
            (application["id"],)).fetchall()}
        for key, label, _hint, images_only in CANDIDATE_DOC_CHECKLIST:
            for f in request.files.getlist("file_" + key):
                if not f or not f.filename:
                    continue
                original = secure_filename(f.filename)
                ext = original.rsplit(".", 1)[-1].lower() if "." in original else ""
                allowed = {"jpg", "jpeg", "png"} if images_only else ALLOWED_DOC_EXTENSIONS
                if ext not in allowed:
                    errors.append(f"{label}: {f.filename} - only " + (", ".join(sorted(allowed))).upper() + " files are accepted.")
                    continue
                f.stream.seek(0, os.SEEK_END)
                size = f.stream.tell()
                f.stream.seek(0)
                if size > CANDIDATE_DOC_MAX_BYTES:
                    errors.append(f"{label}: {f.filename} is too large (maximum 10 MB).")
                    continue
                if existing.get(label, 0) >= CANDIDATE_DOC_MAX_PER_ITEM:
                    errors.append(f"{label}: too many files already uploaded - please contact HR.")
                    continue
                os.makedirs(app_dir, exist_ok=True)
                stored = f"{uuid.uuid4().hex}_{original}"
                f.save(os.path.join(app_dir, stored))
                db.execute(
                    """INSERT INTO job_application_documents (application_id, doc_type, original_name, stored_name, uploaded_at, source)
                       VALUES (?,?,?,?,?,'candidate')""", (application["id"], label, original, stored, now))
                if key == "photo" and not application["photo_stored_name"] and ext in ALLOWED_PHOTO_EXTENSIONS:
                    db.execute("UPDATE job_applications SET photo_stored_name=? WHERE id=?", (stored, application["id"]))
                    application = db.execute("SELECT * FROM job_applications WHERE id=?", (application["id"],)).fetchone()
                existing[label] = existing.get(label, 0) + 1
                saved += 1
        db.commit()
        if saved:
            message = "Thank you - your upload / sizes have been received."
        elif not errors:
            message = "Please choose a file first."
    checklist = _candidate_checklist(db, application)
    offered = None
    try:
        row = db.execute("SELECT position FROM job_application_offers WHERE application_id=?", (application["id"],)).fetchone()
        offered = (row["position"] or "").strip() if row else None
    except sqlite3.OperationalError:
        pass
    if request.args.get("asked") and locked:
        message = "Your request has been sent to HR. They will let you know."
    if request.args.get("deleted") and not locked:
        message = "The file has been deleted. You can upload the correct one."
    files_by_label = {}
    for r in db.execute("SELECT id, doc_type, original_name, source FROM job_application_documents WHERE application_id=? ORDER BY id",
                        (application["id"],)).fetchall():
        files_by_label.setdefault(r["doc_type"], []).append(r)
    return render_template("careers_documents.html", a=application, items=checklist, token=token, locked=locked,
                           workwear_sizes=WORKWEAR_SIZES, shoe_sizes=SHOE_SIZES,
                           chart_heights=WORKWEAR_CHART_HEIGHTS, chart_rows=WORKWEAR_CHART,
                           files_by_label=files_by_label,
                           position=offered or application["position_applied"],   # the position offered, not the one applied for
                           done=sum(1 for i in checklist if i["done"]), total=len(checklist), message=message, errors=errors)


@app.route("/hr/recruitment/<int:app_id>/photo")
def recruitment_photo(app_id):
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None or not application["photo_stored_name"]:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id)), application["photo_stored_name"],
    )


@app.route("/hr/recruitment/<int:app_id>/photo/upload", methods=["POST"])
def recruitment_photo_upload(app_id):
    """Lets HR attach/replace a candidate's photo after the fact - e.g.
    they left the (optional) photo field blank on /careers/apply but sent
    one separately. Same convention as upload_photo() for employees."""
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if session.get("hr_role") == "approver":
        abort(403)
    file = request.files.get("photo")
    if file is None or file.filename == "":
        return redirect(url_for("recruitment_detail", app_id=app_id))
    original_name = secure_filename(file.filename)
    ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
    if ext not in ALLOWED_PHOTO_EXTENSIONS:
        return "File type not allowed. Use JPG or PNG.", 400
    app_dir = os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id))
    os.makedirs(app_dir, exist_ok=True)
    if application["photo_stored_name"]:
        old_path = os.path.join(app_dir, application["photo_stored_name"])
        if os.path.exists(old_path):
            os.remove(old_path)
    stored_name = f"photo_{uuid.uuid4().hex}.{ext}"
    file.save(os.path.join(app_dir, stored_name))
    db.execute("UPDATE job_applications SET photo_stored_name=? WHERE id=?", (stored_name, app_id))
    db.commit()
    return redirect(url_for("recruitment_detail", app_id=app_id))


@app.route("/hr/recruitment/<int:app_id>/documents/upload", methods=["POST"])
def recruitment_document_upload(app_id):
    """HR adds one or more files (resume, certificate, offer reply, etc.) to a
    candidate after the fact - they show under Supporting Documents."""
    db = get_db()
    _ensure_doc_source(db)
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if session.get("hr_role") == "approver":
        abort(403)
    doc_type = (request.form.get("doc_type") or "").strip() or "Other Supporting Document"
    custom = (request.form.get("doc_type_other") or "").strip()
    if doc_type == "Other" and custom:
        doc_type = custom[:80]
    files = [f for f in request.files.getlist("files") if f and f.filename]
    if not files:
        return redirect(url_for("recruitment_detail", app_id=app_id))
    app_dir = os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id))
    now = datetime.datetime.now(MYT).isoformat(timespec="seconds")
    bad = []
    for f in files:
        original_name = secure_filename(f.filename)
        ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
        if ext not in ALLOWED_DOC_EXTENSIONS:
            bad.append(f.filename)
            continue
        os.makedirs(app_dir, exist_ok=True)
        stored_name = f"{uuid.uuid4().hex}_{original_name}"
        f.save(os.path.join(app_dir, stored_name))
        db.execute(
            """INSERT INTO job_application_documents (application_id, doc_type, original_name, stored_name, uploaded_at, source)
               VALUES (?,?,?,?,?,'hr')""",
            (app_id, doc_type, original_name, stored_name, now),
        )
    db.commit()
    if bad:
        from markupsafe import escape
        return ("These files were NOT uploaded (only PDF, Word, JPG or PNG are allowed): "
                + ", ".join(str(escape(b)) for b in bad)
                + f'. Any other files were saved. <a href="{url_for("recruitment_detail", app_id=app_id)}">Back to candidate</a>')
    return redirect(url_for("recruitment_detail", app_id=app_id))


def _offers_map(db):
    """{application_id: (position, salary, join_date)} saved in each candidate's Employment Letter box -
    what we actually offered, shown on the recruitment list."""
    try:
        return {r["application_id"]: (r["position"], r["salary"], r["join_date"])
                for r in db.execute("SELECT application_id, position, salary, join_date FROM job_application_offers").fetchall()}
    except sqlite3.OperationalError:
        return {}


def _loe_refs_map(db):
    """{application_id: Letter of Employment Ref} for the recruitment list."""
    try:
        return {r["application_id"]: r["ref_no"] for r in db.execute("SELECT application_id, ref_no FROM loe_refs").fetchall()}
    except sqlite3.OperationalError:
        return {}


def _hired_emp_ids(db, applications):
    """{application_id: emp_id} for listed candidates who already exist in Employees (same IC / passport number)."""
    out = {}
    for a in applications:
        ic = (a["ic_passport_no"] or "").replace("-", "").replace(" ", "")
        if not ic:
            continue
        r = db.execute("SELECT emp_id FROM employees WHERE ic_passport_no=?", (ic,)).fetchone()
        if r is not None:
            out[a["id"]] = r["emp_id"]
    return out


@app.route("/hr/recruitment")
def recruitment_list():
    db = get_db()
    _ensure_candidate_lock_columns(db)
    # Default view = "active": New / Reviewed / Shortlisted, so Hired and Not Suitable
    # candidates are out of the way (still one click away via their own filter or "all").
    status_filter = request.args.get("status", "")
    scope_where, scope_params = [], []
    if session.get("hr_role") == "approver":
        scope_where.append("assigned_reviewer_username=?")
        scope_params.append(session["hr_username"])
    where, params = list(scope_where), list(scope_params)
    # HR can narrow the list to what one reviewer can see ("__none__" = candidates nobody is assigned to).
    viewer_filter = "" if session.get("hr_role") == "approver" else (request.args.get("viewer") or "")
    if viewer_filter == "__none__":
        where.append("(assigned_reviewer_username IS NULL OR assigned_reviewer_username='')")
    elif viewer_filter:
        where.append("assigned_reviewer_username=?")
        params.append(viewer_filter)
    position_filter = sorted({v.strip().upper() for v in request.args.getlist("position") if v.strip()})
    if position_filter:
        where.append("UPPER(TRIM(COALESCE(position_applied,''))) IN (" + ",".join("?" * len(position_filter)) + ")")
        params.extend(position_filter)
    if status_filter == "all":
        pass
    elif status_filter == "interview":
        # Candidates with an interview date from today on, soonest first (see ORDER BY below).
        where.append("interview_date IS NOT NULL AND interview_date >= ? AND status NOT IN ('Hired', 'Not Suitable')")
        params.append(datetime.datetime.now(MYT).date().isoformat())
    elif status_filter:
        where.append("status=?")
        params.append(status_filter)
    else:
        where.append("status IN ('New', 'Reviewed', 'Shortlisted', 'Interviewed')")
    query = "SELECT * FROM job_applications"
    if where:
        query += " WHERE " + " AND ".join(where)
    # Pipeline order (New -> Reviewed -> Shortlisted -> Interviewed -> Hired -> Not Suitable), newest first within each stage.
    if status_filter == "interview":
        query += " ORDER BY interview_date, COALESCE(interview_time, '')"
    else:
        query += (" ORDER BY CASE status WHEN 'New' THEN 1 WHEN 'Reviewed' THEN 2 WHEN 'Shortlisted' THEN 3 "
                  "WHEN 'Interviewed' THEN 4 WHEN 'Hired' THEN 5 WHEN 'Not Suitable' THEN 6 ELSE 7 END, submitted_at DESC")
    applications = db.execute(query, params).fetchall()
    count_query = "SELECT status, COUNT(*) AS n FROM job_applications"
    if scope_where:
        count_query += " WHERE " + " AND ".join(scope_where)
    counts = {r["status"]: r["n"] for r in db.execute(count_query + " GROUP BY status", scope_params).fetchall()}
    reviewers = db.execute(
        "SELECT username, full_name FROM hr_users WHERE role='approver' AND can_review_recruitment='Y' ORDER BY full_name"
    ).fetchall()
    scope_sql = (" WHERE " + " AND ".join(scope_where)) if scope_where else ""
    positions = [r[0] for r in db.execute(
        "SELECT DISTINCT UPPER(TRIM(position_applied)) FROM job_applications" + scope_sql +
        (" AND" if scope_where else " WHERE") + " TRIM(COALESCE(position_applied,''))<>'' ORDER BY 1", scope_params).fetchall()]
    viewer_counts = {r["u"]: r["n"] for r in db.execute(
        "SELECT COALESCE(NULLIF(assigned_reviewer_username,''), '__none__') AS u, COUNT(*) AS n "
        "FROM job_applications WHERE status IN ('New','Reviewed','Shortlisted','Interviewed') GROUP BY u").fetchall()}
    interview_where = " AND ".join(scope_where + ["interview_date IS NOT NULL AND interview_date >= ? AND status NOT IN ('Hired', 'Not Suitable')"])
    try:
        interview_n = db.execute(
            "SELECT COUNT(*) FROM job_applications WHERE " + interview_where,
            scope_params + [datetime.datetime.now(MYT).date().isoformat()],
        ).fetchone()[0]
    except sqlite3.OperationalError:
        interview_n = 0
    return render_template(
        "recruitment_list.html", applications=applications, status_filter=status_filter, counts=counts,
        doc_progress=_checklist_progress_map(db, applications), unseen_uploads=_unseen_uploads_map(db), doc_total=len(CANDIDATE_DOC_CHECKLIST) + 2,
        interview_n=interview_n, today_iso=datetime.datetime.now(MYT).date().isoformat(),
        apply_url=url_for("careers_apply", _external=True), reviewers=reviewers,
        reviewer_names={r["username"]: r["full_name"] for r in reviewers},
        loe_refs=_loe_refs_map(db), offers=_offers_map(db), hired_emp_ids=_hired_emp_ids(db, applications),
        viewer_filter=viewer_filter, viewer_counts=viewer_counts,
        position_filter=position_filter, positions=positions,
    )


@app.route("/hr/recruitment/assign-reviewer", methods=["POST"])
def recruitment_assign_reviewer():
    """Bulk version of the Reviewer dropdown on a candidate's page: tick candidates on the list, pick a
    reviewer, and those candidates become visible to that reviewer (blank = take the reviewer off)."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    reviewer = (request.form.get("reviewer") or "").strip() or None
    if reviewer is not None:
        ok = db.execute(
            "SELECT 1 FROM hr_users WHERE username=? AND role='approver' AND can_review_recruitment='Y'", (reviewer,)
        ).fetchone()
        if ok is None:
            return "That reviewer account is not set up to review recruitment.", 400
    ids = []
    for v in request.form.getlist("app_ids"):
        if v.isdigit():
            ids.append(int(v))
    if ids:
        db.executemany("UPDATE job_applications SET assigned_reviewer_username=? WHERE id=?", [(reviewer, i) for i in ids])
        db.commit()
    back = request.form.get("back") or ""
    return redirect(back if back.startswith("/hr/recruitment") else url_for("recruitment_list"))


@app.route("/hr/recruitment/create", methods=["POST"])
def recruitment_create():
    """Lets HR add a candidate directly - e.g. a resume that came in by
    email/referral instead of through /careers/apply - with just a name,
    position, and (optionally) a resume file and reviewer, rather than
    requiring the candidate to fill in the full form themselves. Every
    other field on job_applications is nullable, so this is a valid
    (if sparse) application row - the detail page just shows "-" for
    whatever wasn't given, same as any candidate who skipped a field."""
    db = get_db()
    if session.get("hr_role") == "approver":
        abort(403)
    full_name = (request.form.get("full_name") or "").strip()
    if not full_name:
        return "Full name is required.", 400
    now = datetime.datetime.now(MYT).isoformat(timespec="seconds")
    cur = db.execute(
        """INSERT INTO job_applications (submitted_at, status, position_applied, full_name,
               assigned_reviewer_username, declaration_agreed)
           VALUES (?, 'New', ?, ?, ?, 'N')""",
        (now, request.form.get("position_applied") or None, full_name,
         request.form.get("assigned_reviewer_username") or None),
    )
    app_id = cur.lastrowid

    resume = request.files.get("resume")
    if resume and resume.filename:
        original_name = secure_filename(resume.filename)
        ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
        if ext in ALLOWED_DOC_EXTENSIONS:
            app_dir = os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id))
            os.makedirs(app_dir, exist_ok=True)
            stored_name = f"{uuid.uuid4().hex}_{original_name}"
            resume.save(os.path.join(app_dir, stored_name))
            db.execute(
                """INSERT INTO job_application_documents (application_id, doc_type, original_name, stored_name, uploaded_at)
                   VALUES (?, 'Resume / CV', ?, ?, ?)""",
                (app_id, original_name, stored_name, now),
            )

    db.commit()
    return redirect(url_for("recruitment_detail", app_id=app_id))


@app.route("/hr/recruitment/<int:app_id>")
def recruitment_detail(app_id):
    db = get_db()
    _ensure_candidate_lock_columns(db)
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    documents = db.execute(
        "SELECT * FROM job_application_documents WHERE application_id=? ORDER BY id", (app_id,)
    ).fetchall()
    reviewers = db.execute(
        "SELECT username, full_name FROM hr_users WHERE role='approver' AND can_review_recruitment='Y' ORDER BY full_name"
    ).fetchall()
    commenters = [r["full_name"] for r in db.execute(
        "SELECT full_name FROM hr_users WHERE full_name IS NOT NULL AND full_name != '' ORDER BY full_name"
    ).fetchall()]
    return render_template(
        "recruitment_detail.html", a=application, documents=documents, reviewers=reviewers,
        rating_fields=INTERVIEW_RATING_FIELDS, recommendations=INTERVIEW_RECOMMENDATIONS,
        commenters=commenters, assessments=_load_assessments(db, app_id), slots=INTERVIEW_SLOTS,
        offer=_load_offer(db, application),
        custom_letter=_custom_letter_name(app_id),
        has_signature=_director_signature() is not None,
        deleted_by_candidate=_deleted_by_candidate(db, app_id),
        workwear_sizes=WORKWEAR_SIZES, shoe_sizes=SHOE_SIZES,
        new_candidate_files=_take_new_candidate_files(db, application),
        candidate_link=_candidate_link(application) if application["bank_info_token"] else None,
        checklist=_candidate_checklist(db, application),
        checklist_reminder=_candidate_reminder(application, _candidate_checklist(db, application)),
        visa_required=_visa_required(application),
        family=json.loads(application["family_particulars_json"] or "[]"),
        education=json.loads(application["education_json"] or "[]"),
        other_quals=json.loads(application["other_qualifications_json"] or "[]"),
        languages=json.loads(application["languages_json"] or "[]"),
        employment=json.loads(application["employment_history_json"] or "[]"),
    )


INTERVIEW_RATING_FIELDS = [
    ("r_technical", "Technical skill"), ("r_experience", "Experience"),
    ("r_communication", "Communication"), ("r_attitude", "Attitude"), ("r_teamwork", "Teamwork"),
]
INTERVIEW_RECOMMENDATIONS = ["Proceed to offer", "Second interview", "Keep in view", "Reject"]
INTERVIEW_SLOTS = (1, 2, 3)


def _load_assessments(db, app_id):
    """{slot: row} for the (up to three) interviewers' assessments of one candidate."""
    try:
        return {r["slot"]: r for r in db.execute(
            "SELECT * FROM job_application_assessments WHERE application_id=?", (app_id,)).fetchall()}
    except sqlite3.OperationalError:
        return {}


@app.route("/hr/recruitment/<int:app_id>/assessment/<int:slot>", methods=["POST"])
def recruitment_assessment_save(app_id, slot):
    """Saves one interviewer's assessment (Interviewer 1, 2 or 3) for a candidate: name, salary
    expectation, availability, 1-5 ratings, strengths/concerns, recommendation and notes. Same
    access rule as the rest of the candidate page: full HR, or the reviewer it was assigned to."""
    if slot not in INTERVIEW_SLOTS:
        abort(404)
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    f = request.form

    def text(name):
        return (f.get(name) or "").strip() or None

    def rating(name):
        v = f.get(name, "")
        return v if v in ("1", "2", "3", "4", "5") else None

    rec = f.get("recommendation")
    db.execute(
        """INSERT INTO job_application_assessments (application_id, slot, interviewer, expected_salary, current_salary,
               notice_period, available_from, r_technical, r_experience, r_communication, r_attitude, r_teamwork,
               strengths, concerns, recommendation, notes, saved_by, saved_at)
           VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
           ON CONFLICT(application_id, slot) DO UPDATE SET
               interviewer=excluded.interviewer, expected_salary=excluded.expected_salary,
               current_salary=excluded.current_salary, notice_period=excluded.notice_period,
               available_from=excluded.available_from, r_technical=excluded.r_technical,
               r_experience=excluded.r_experience, r_communication=excluded.r_communication,
               r_attitude=excluded.r_attitude, r_teamwork=excluded.r_teamwork, strengths=excluded.strengths,
               concerns=excluded.concerns, recommendation=excluded.recommendation, notes=excluded.notes,
               saved_by=excluded.saved_by, saved_at=excluded.saved_at""",
        (app_id, slot, text("interviewer"), text("expected_salary"), text("current_salary"), text("notice_period"),
         f.get("available_from") or None, rating("r_technical"), rating("r_experience"), rating("r_communication"),
         rating("r_attitude"), rating("r_teamwork"), text("strengths"), text("concerns"),
         rec if rec in INTERVIEW_RECOMMENDATIONS else None, text("notes"),
         session.get("hr_username"), datetime.datetime.now(MYT).isoformat(timespec="seconds")),
    )
    db.commit()
    return redirect(url_for("recruitment_detail", app_id=app_id) + f"#assessment-{slot}")


@app.route("/hr/recruitment/<int:app_id>/interview-sheet")
def recruitment_interview_sheet(app_id):
    """One-page printable interview sheet for one interviewer (?slot=1, 2 or 3): candidate and
    interview details, with that interviewer's assessment filled in as far as it has been
    entered and blank lines/boxes for the rest, so it can also be written on by hand."""
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    slot = request.args.get("slot", type=int)
    if slot not in INTERVIEW_SLOTS:
        slot = 1
    assess = _load_assessments(db, app_id).get(slot)
    return render_template("recruitment_interview_sheet.html", a=application, s=assess, slot=slot,
                           rating_fields=INTERVIEW_RATING_FIELDS, recommendations=INTERVIEW_RECOMMENDATIONS)


DEFAULT_OFFER_SALARY = 2000.0


def _loe_ref(db, app_id, letter_year, assign=True):
    """The candidate's Letter of Employment Ref, e.g. TMB/HR/LOE/2026-01. A candidate keeps the same number
    every time; the first time a letter is produced they get the next number of that year (01, 02, ...)."""
    db.execute("""CREATE TABLE IF NOT EXISTS loe_refs (
        application_id INTEGER PRIMARY KEY, year INTEGER, seq INTEGER, ref_no TEXT)""")
    row = db.execute("SELECT ref_no FROM loe_refs WHERE application_id=?", (app_id,)).fetchone()
    if row:
        return row["ref_no"]
    if not assign:
        return ""
    seq = (db.execute("SELECT COALESCE(MAX(seq),0) FROM loe_refs WHERE year=?", (letter_year,)).fetchone()[0] or 0) + 1
    ref = f"TMB/HR/LOE/{letter_year}-{seq:02d}"
    db.execute("INSERT INTO loe_refs (application_id, year, seq, ref_no) VALUES (?,?,?,?)", (app_id, letter_year, seq, ref))
    db.commit()
    return ref


def _load_offer(db, application):
    """The saved Employment Letter details for a candidate, or sensible defaults if HR
    hasn't saved any yet (position from the application, RM2,000, shift, overseas clauses on)."""
    try:
        row = db.execute("SELECT * FROM job_application_offers WHERE application_id=?",
                         (application["id"],)).fetchone()
    except sqlite3.OperationalError:
        row = None
    today = datetime.datetime.now(MYT).date().isoformat()
    offer = {
        "position": (application["position_applied"] or "").strip().title(),
        "join_date": "", "salary": DEFAULT_OFFER_SALARY, "schedule": "shift",
        "include_overseas": "Y", "letter_date": today,
        "salutation_line": employment_letter.default_salutation(
            application["full_name"], application["salutation"], application["gender"]),
        "saved": False, "saved_by": None, "saved_at": None,
    }
    try:
        offer["ref_no"] = _loe_ref(db, application["id"], 0, assign=False)
    except sqlite3.OperationalError:
        offer["ref_no"] = ""
    if row:
        for k in ("position", "join_date", "salary", "schedule", "include_overseas", "letter_date",
                  "salutation_line", "saved_by", "saved_at"):
            if row[k] not in (None, ""):
                offer[k] = row[k]
        offer["saved"] = True
    return offer


@app.route("/hr/recruitment/<int:app_id>/employment-letter", methods=["POST"])
def recruitment_employment_letter_save(app_id):
    """Saves the Employment Letter fields (position, join date, salary, schedule, overseas/bond
    clauses, letter date, 'Dear ...' line). With action=download it also sends the Word letter."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    f = request.form
    try:
        salary = round(float((f.get("salary") or "").replace(",", "")), 2)
    except ValueError:
        salary = DEFAULT_OFFER_SALARY
    schedule = f.get("schedule") if f.get("schedule") in employment_letter.SCHEDULES else "shift"
    db.execute(
        """INSERT INTO job_application_offers (application_id, position, join_date, salary, schedule,
               include_overseas, letter_date, salutation_line, saved_by, saved_at)
           VALUES (?,?,?,?,?,?,?,?,?,?)
           ON CONFLICT(application_id) DO UPDATE SET position=excluded.position, join_date=excluded.join_date,
               salary=excluded.salary, schedule=excluded.schedule, include_overseas=excluded.include_overseas,
               letter_date=excluded.letter_date, salutation_line=excluded.salutation_line,
               saved_by=excluded.saved_by, saved_at=excluded.saved_at""",
        (app_id, (f.get("position") or "").strip() or None, f.get("join_date") or None, salary, schedule,
         "Y" if f.get("include_overseas") else "N", f.get("letter_date") or None,
         (f.get("salutation_line") or "").strip() or None,
         session.get("hr_username"), datetime.datetime.now(MYT).isoformat(timespec="seconds")),
    )
    new_ref = (f.get("ref_no") or "").strip()
    if new_ref:
        m = re.search(r"(\d{4})[-/](\d+)$", new_ref)
        db.execute(
            """INSERT INTO loe_refs (application_id, year, seq, ref_no) VALUES (?,?,?,?)
               ON CONFLICT(application_id) DO UPDATE SET year=excluded.year, seq=excluded.seq, ref_no=excluded.ref_no""",
            (app_id, int(m.group(1)) if m else None, int(m.group(2)) if m else 0, new_ref))
    db.commit()
    if f.get("action") == "download":
        return redirect(url_for("recruitment_employment_letter_download", app_id=app_id))
    if f.get("action") == "view":
        return redirect(url_for("recruitment_employment_letter_view", app_id=app_id))
    if f.get("action") == "pdf":
        return redirect(url_for("recruitment_employment_letter_pdf", app_id=app_id))
    return redirect(url_for("recruitment_detail", app_id=app_id) + "#employment-letter")


def _custom_letter_path(app_id):
    return os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id), "custom_letter.docx")


def _custom_letter_name(app_id):
    """The original file name of the Word letter HR uploaded for this candidate, or None."""
    if os.path.exists(_custom_letter_path(app_id)):
        try:
            with open(_custom_letter_path(app_id) + ".name", encoding="utf-8") as f:
                return f.read().strip() or "custom_letter.docx"
        except OSError:
            return "custom_letter.docx"
    return None


@app.route("/hr/recruitment/<int:app_id>/employment-letter/custom", methods=["POST"])
def recruitment_employment_letter_custom_upload(app_id):
    """Use HR's own Word letter for this candidate instead of the standard template. The letter is used as it
    is; only its Ref line is filled in."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    if db.execute("SELECT 1 FROM job_applications WHERE id=?", (app_id,)).fetchone() is None:
        abort(404)
    f = request.files.get("letter")
    if f is None or not f.filename:
        return redirect(url_for("recruitment_detail", app_id=app_id) + "#employment-letter")
    if not f.filename.lower().endswith(".docx"):
        return "Please upload a Word (.docx) file.", 400
    data = f.read()
    if len(data) > 8 * 1024 * 1024:
        return "File too large (max 8 MB).", 400
    try:
        import docx as _docx
        _docx.Document(io.BytesIO(data))
    except Exception:
        return "That file could not be read as a Word document.", 400
    path = _custom_letter_path(app_id)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as out:
        out.write(data)
    with open(path + ".name", "w", encoding="utf-8") as out:
        out.write(secure_filename(f.filename))
    return redirect(url_for("recruitment_detail", app_id=app_id) + "#employment-letter")


@app.route("/hr/recruitment/<int:app_id>/employment-letter/custom/remove", methods=["POST"])
def recruitment_employment_letter_custom_remove(app_id):
    if session.get("hr_role") == "approver":
        abort(403)
    for suffix in ("", ".name"):
        try:
            os.remove(_custom_letter_path(app_id) + suffix)
        except OSError:
            pass
    return redirect(url_for("recruitment_detail", app_id=app_id) + "#employment-letter")


@app.route("/hr/recruitment/<int:app_id>/letter-ref", methods=["POST"])
def recruitment_set_letter_ref(app_id):
    """Key in / change a candidate's Letter of Employment Ref straight from the Recruitment list."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    if db.execute("SELECT 1 FROM job_applications WHERE id=?", (app_id,)).fetchone() is None:
        abort(404)
    ref = (request.form.get("ref_no") or "").strip()
    if ref:
        _loe_ref(db, app_id, 0, assign=False)   # makes sure the table exists
        m = re.search(r"(\d{4})[-/](\d+)$", ref)
        db.execute(
            """INSERT INTO loe_refs (application_id, year, seq, ref_no) VALUES (?,?,?,?)
               ON CONFLICT(application_id) DO UPDATE SET year=excluded.year, seq=excluded.seq, ref_no=excluded.ref_no""",
            (app_id, int(m.group(1)) if m else None, int(m.group(2)) if m else 0, ref))
        db.commit()
    back = request.form.get("back") or ""
    return redirect(back if back.startswith("/hr/recruitment") else url_for("recruitment_list"))


def _signature_path():
    # Kept in the uploads folder (not in the code repository, which is public).
    return os.path.join(UPLOAD_DIR, "signature", "director_signature.png")


def _director_signature():
    """PNG bytes of the director's signature uploaded by HR, or None."""
    try:
        with open(_signature_path(), "rb") as f:
            return f.read()
    except OSError:
        return None


def _clean_signature_image(data):
    """A photo/scan of a signature -> transparent-background PNG (dark ink), cropped to the strokes.
    An image that already has transparency is only cropped and resized."""
    img = PILImage.open(io.BytesIO(data))
    img.load()
    img = img.convert("RGBA")
    alpha = img.split()[3]
    if alpha.getextrema()[0] == 255:                       # opaque: paper background -> make it transparent
        grey = img.convert("L")
        hist = grey.histogram()
        total, acc, bg = sum(hist), 0, 255
        for v in range(256):                               # paper = the 90th-percentile brightness
            acc += hist[v]
            if acc >= 0.9 * total:
                bg = v
                break
        lo, hi = bg - 20, max(bg - 150, 0)
        lut = [0 if v >= lo else (255 if v <= hi else int(255 * (lo - v) / (lo - hi))) for v in range(256)]
        alpha = grey.point(lut)
        alpha = alpha.point([0 if v < 30 else v for v in range(256)])
        ink = PILImage.new("RGBA", img.size, (15, 20, 45, 0))
        ink.putalpha(alpha)
        img = ink
    box = img.split()[3].getbbox()
    if box is None:
        raise ValueError("No signature strokes found in that image.")
    img = img.crop(box)
    if img.width > 900:
        img = img.resize((900, max(1, int(img.height * 900 / img.width))), PILImage.LANCZOS)
    canvas = PILImage.new("RGBA", (img.width + 24, img.height + 24), (0, 0, 0, 0))
    canvas.paste(img, (12, 12))
    out = io.BytesIO()
    canvas.save(out, "PNG")
    return out.getvalue()


@app.route("/hr/letter-signature", methods=["GET", "POST"])
def letter_signature():
    """HR uploads the director's signature once; it is then printed on every Employment Letter
    (View / PDF / Word) between "Sincerely," and the director's name."""
    if session.get("hr_role") == "approver":
        abort(403)
    message = None
    if request.method == "POST":
        if request.form.get("action") == "remove":
            try:
                os.remove(_signature_path())
            except OSError:
                pass
            message = "Signature removed. Letters now have blank space to sign by hand."
        else:
            f = request.files.get("signature")
            if f is None or not f.filename:
                message = "Choose an image file first."
            elif f.filename.rsplit(".", 1)[-1].lower() not in ("png", "jpg", "jpeg"):
                message = "Please upload a PNG or JPG image."
            else:
                try:
                    data = f.read()
                    if len(data) > 8 * 1024 * 1024:
                        raise ValueError("File too large (max 8 MB).")
                    png = _clean_signature_image(data)
                    os.makedirs(os.path.dirname(_signature_path()), exist_ok=True)
                    with open(_signature_path(), "wb") as out:
                        out.write(png)
                    message = "Signature saved. It now appears on the Employment Letters."
                except Exception as exc:  # unreadable image etc.
                    message = f"Could not use that image: {exc}"
    return render_template("letter_signature.html", has_signature=_director_signature() is not None, message=message)


@app.route("/hr/letter-signature/image")
def letter_signature_image():
    if session.get("hr_role") == "approver":
        abort(403)
    data = _director_signature()
    if data is None:
        abort(404)
    return Response(data, mimetype="image/png", headers={"Cache-Control": "no-store"})


def _sign_letter(content):
    sig = _director_signature()
    return employment_letter.add_signature(content, sig) if sig else content


def _employment_letter_content(app_id):
    """(application, docx bytes) for a candidate's Employment Letter built from the saved offer details."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    offer = _load_offer(db, application)

    def as_date(s, fallback):
        try:
            return datetime.date.fromisoformat(s)
        except (TypeError, ValueError):
            return fallback

    today = datetime.datetime.now(MYT).date()
    letter_date = as_date(offer["letter_date"], today)
    if _custom_letter_name(app_id):
        with open(_custom_letter_path(app_id), "rb") as fh:
            custom = fh.read()
        return application, _sign_letter(employment_letter.set_ref_on_letter(custom, _loe_ref(db, app_id, letter_date.year)))
    data = {
        "ref": _loe_ref(db, app_id, letter_date.year),
        "full_name": application["full_name"], "address": application["address"],
        "ic": application["ic_passport_no"], "salutation_line": offer["salutation_line"],
        "position": offer["position"] or "________________",
        "join_date": as_date(offer["join_date"], today), "letter_date": letter_date,
        "salary": float(offer["salary"] or DEFAULT_OFFER_SALARY), "schedule": offer["schedule"],
        "include_overseas": offer["include_overseas"] == "Y",
    }
    return application, _sign_letter(employment_letter.build_letter(data))


def _letter_file_stem(application):
    """File name for the letter: Ref number first, then the staff's short name, e.g.
    LOE_2026-01_Ahmad_Aiman_Haziq (no BIN / BINTI / A/L part, no slashes)."""
    try:
        ref = _loe_ref(get_db(), application["id"], 0, assign=False) or ""
    except sqlite3.OperationalError:
        ref = ""
    ref = ref.split("LOE/")[-1] if "LOE/" in ref else ref
    ref = re.sub(r"[^A-Za-z0-9-]+", "-", ref).strip("-")
    name = (application["full_name"] or "Candidate").strip()
    name = re.split(r"\s+(?:BIN|BINTI|BT|B\.|A/L|A/P|ANAK)\s+", name, flags=re.I)[0]
    name = re.sub(r"[^A-Za-z ]+", "", name).strip().title().replace(" ", "_")
    return "_".join(x for x in ("LOE", ref, name) if x)


@app.route("/hr/recruitment/<int:app_id>/employment-letter.docx")
def recruitment_employment_letter_download(app_id):
    """Word Letter of Employment built from letter_templates/employment_letter.docx with this
    candidate's name/IC/address from the application and the saved offer details."""
    application, content = _employment_letter_content(app_id)
    return send_file(io.BytesIO(content), as_attachment=True,
                     download_name=f"{_letter_file_stem(application)}.docx",
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


@app.route("/hr/recruitment/<int:app_id>/employment-letter.pdf")
def recruitment_employment_letter_pdf(app_id):
    """The same letter as a PDF (built from the Word letter's content, so the two always match)."""
    application, content = _employment_letter_content(app_id)
    pdf = letter_render.render_pdf(content)
    return send_file(io.BytesIO(pdf), as_attachment=True, download_name=f"{_letter_file_stem(application)}.pdf",
                     mimetype="application/pdf")


@app.route("/hr/recruitment/<int:app_id>/employment-letter/view")
def recruitment_employment_letter_view(app_id):
    """The same letter shown in the browser (with Print / Download PDF / Download Word buttons)."""
    application, content = _employment_letter_content(app_id)
    page = letter_render.render_html(
        content, f"Letter of Employment - {application['full_name']}",
        pdf_url=url_for("recruitment_employment_letter_pdf", app_id=app_id),
        word_url=url_for("recruitment_employment_letter_download", app_id=app_id),
        back_url=url_for("recruitment_detail", app_id=app_id) + "#employment-letter")
    return Response(page, mimetype="text/html")


def _suggest_emp_id_for(db, full_name):
    """Next free Employee ID for a new hire: the first letter of the name + the next number in that letter
    (e.g. a name starting with M -> M009 when M008 is the highest), like the existing IDs."""
    letter = next((ch.upper() for ch in (full_name or "") if ch.isalpha()), "")
    if not letter:
        return ""
    return _next_emp_id_suggestions(db).get(letter, f"{letter}001")


@app.route("/hr/recruitment/<int:app_id>/create-employee")
def recruitment_create_employee(app_id):
    """Opens the New Employee form pre-filled with everything this hired
    candidate already gave us (name, IC, DOB, contact info, address,
    bank/EPF/tax details), so HR doesn't have to retype it - same "New
    Employee" form/route as always (add_employee), nothing is saved
    until HR reviews, picks an Employee ID, fills in salary/position/
    department/work pattern (none of which the application has), and
    clicks Save. Date Joined defaults to today; HR can change it to the
    candidate's actual start date."""
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    prefill = {
        "full_name": application["full_name"],
        "ic_passport_no": application["ic_passport_no"],
        "date_of_birth": application["date_of_birth"],
        "marital_status": application["marital_status"],
        "race": application["race"],
        "religion": application["religion"],
        "email": application["email"],
        "hp_no": application["handphone_no"],
        "phone_number": application["home_tel_no"],
        "address": application["address"],
        "bank_name": application["bank_name"],
        "bank_account_no": application["bank_account_no"],
        "epf_no": application["epf_no"],
        "tax_no": application["tax_no"],
        "position": application["position_applied"],
        "department": application["appointment_department"],
        "date_joined": datetime.date.today().isoformat(),
        "emp_id": _suggest_emp_id_for(db, application["full_name"]),
        "emergency_contact_1_name": application["emergency_contact_1_name"],
        "emergency_contact_1_relationship": application["emergency_contact_1_relationship"],
        "emergency_contact_1_phone": (
            application["emergency_contact_1_handphone"]
            or application["emergency_contact_1_home_tel"]
            or application["emergency_contact_1_office_tel"]
        ),
        "emergency_contact_2_name": application["emergency_contact_2_name"],
        "emergency_contact_2_relationship": application["emergency_contact_2_relationship"],
        "emergency_contact_2_phone": (
            application["emergency_contact_2_handphone"]
            or application["emergency_contact_2_home_tel"]
            or application["emergency_contact_2_office_tel"]
        ),
    }
    # What was agreed in the Employment Letter box wins over what the candidate applied for.
    offer = db.execute("SELECT position, join_date, salary FROM job_application_offers WHERE application_id=?", (app_id,)).fetchone()
    if offer is not None:
        if offer["position"]:
            prefill["position"] = offer["position"]
        if offer["join_date"]:
            prefill["date_joined"] = offer["join_date"]
        if offer["salary"]:
            prefill["basic_salary"] = float(offer["salary"])
    error = None
    ic = (application["ic_passport_no"] or "").replace("-", "").replace(" ", "")
    if ic:
        dup = db.execute("SELECT emp_id, full_name FROM employees WHERE ic_passport_no=?", (ic,)).fetchone()
        if dup is not None:
            error = (f"Careful: {dup['emp_id']} - {dup['full_name']} already has this IC / passport number. "
                     "Check before saving, or you will have two records for the same person.")
    clockin_locations = db.execute(
        "SELECT id, base, label FROM clockin_locations ORDER BY base, id"
    ).fetchall()
    return render_template(
        "employee_edit.html", emp=prefill, is_new=True, error=error,
        race_options=RACE_OPTIONS, religion_options=RELIGION_OPTIONS,
        holiday_state_options=HOLIDAY_STATE_OPTIONS, base_options=BASE_OPTIONS,
        clockin_locations=clockin_locations,
        emp_id_suggestions=_next_emp_id_suggestions(db),
        source_application_id=app_id,
    )


def _copy_application_documents_to_employee(db, app_id, emp_id):
    """Transfers a job application's paperwork over to the new
    employee's own Documents list, so HR doesn't have to download from
    Recruitment and re-upload by hand. Two parts: (1) the actual filled
    application form itself, freshly generated the same way the
    Recruitment detail page's "Download Combined PDF" does, filed as
    'Job Application Form' - this is the one that always exists, even
    when the candidate uploaded no separate files (e.g. only a photo);
    (2) any uploaded resume/certificate/license/other files, filed as
    'Other' with the original recruitment doc_type kept in Notes, since
    employee documents don't have separate Resume/Certificate
    categories. A source file that's gone missing from disk is skipped
    rather than failing outright."""
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        return 0
    dest_dir = os.path.join(UPLOAD_DIR, emp_id)
    os.makedirs(dest_dir, exist_ok=True)
    now = datetime.datetime.now().isoformat(timespec="seconds")
    copied = 0

    docs = db.execute(
        "SELECT * FROM job_application_documents WHERE application_id=? ORDER BY id", (app_id,)
    ).fetchall()
    form_pdf_bytes = _build_application_form_pdf(
        application,
        json.loads(application["family_particulars_json"] or "[]"),
        json.loads(application["education_json"] or "[]"),
        json.loads(application["other_qualifications_json"] or "[]"),
        json.loads(application["languages_json"] or "[]"),
        json.loads(application["employment_history_json"] or "[]"),
        docs,
        photo_path=(
            os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id), application["photo_stored_name"])
            if application["photo_stored_name"] else None
        ),
    )
    form_stored_name = f"{uuid.uuid4().hex}_Job_Application_Form.pdf"
    with open(os.path.join(dest_dir, form_stored_name), "wb") as f:
        f.write(form_pdf_bytes)
    db.execute(
        """INSERT INTO employee_documents (emp_id, doc_type, original_name, stored_name, notes, uploaded_at)
           VALUES (?,?,?,?,?,?)""",
        (emp_id, "Job Application Form", f"{application['full_name'] or emp_id} - Job Application Form.pdf",
         form_stored_name, f"Transferred from Recruitment application #{app_id}", now),
    )
    copied += 1

    src_dir = os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id))
    for d in docs:
        if d["doc_type"] == SIGNED_LOE_TYPE:
            if _file_signed_loe(db, emp_id, app_id, d) == "new":
                copied += 1
            continue
        src_path = os.path.join(src_dir, d["stored_name"])
        if not os.path.exists(src_path):
            continue
        new_stored_name = f"{uuid.uuid4().hex}_{d['original_name']}"
        shutil.copy2(src_path, os.path.join(dest_dir, new_stored_name))
        db.execute(
            """INSERT INTO employee_documents (emp_id, doc_type, original_name, stored_name, notes, uploaded_at)
               VALUES (?,?,?,?,?,?)""",
            (emp_id, "Other", d["original_name"], new_stored_name,
             f"Transferred from Recruitment application #{app_id} ({d['doc_type']})", now),
        )
        copied += 1
    return copied


SIGNED_LOE_TYPE = "Signed Letter of Employment"     # the label of the candidate's upload box on the careers documents page


def _recruitment_app_ids_for(db, emp):
    ic = (emp["ic_passport_no"] or "").replace("-", "").replace(" ", "")
    if not ic:
        return []
    return [a["id"] for a in db.execute("SELECT id, ic_passport_no FROM job_applications").fetchall()
            if (a["ic_passport_no"] or "").replace("-", "").replace(" ", "") == ic]


def _file_signed_loe(db, emp_id, app_id, d):
    """Files one candidate-uploaded signed Letter of Employment under the employee's Documents as 'Letter of Employment'.
    Safe to repeat: returns 'already' if it is filed, 'converted' if an earlier general transfer had put it under 'Other',
    'new' if the file was copied now (or 'missing' if the file is gone from disk)."""
    marker = f"[rec-doc #{d['id']}]"
    if db.execute("SELECT 1 FROM employee_documents WHERE emp_id=? AND notes LIKE ?", (emp_id, "%" + marker + "%")).fetchone():
        return "already"
    note = f"Signed by the employee - from Recruitment application #{app_id} {marker}"
    old = db.execute("SELECT id FROM employee_documents WHERE emp_id=? AND original_name=? AND notes LIKE ?",
                     (emp_id, d["original_name"], f"Transferred from Recruitment application #{app_id} ({SIGNED_LOE_TYPE})%")).fetchone()
    if old is not None:
        db.execute("UPDATE employee_documents SET doc_type='Letter of Employment', notes=? WHERE id=?", (note, old["id"]))
        return "converted"
    src = os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id), d["stored_name"])
    if not os.path.exists(src):
        return "missing"
    dest_dir = os.path.join(UPLOAD_DIR, emp_id)
    os.makedirs(dest_dir, exist_ok=True)
    stored = f"{uuid.uuid4().hex}_{d['original_name']}"
    shutil.copy2(src, os.path.join(dest_dir, stored))
    db.execute("""INSERT INTO employee_documents (emp_id, doc_type, original_name, stored_name, notes, uploaded_at)
                  VALUES (?,?,?,?,?,?)""",
               (emp_id, "Letter of Employment", d["original_name"], stored, note, datetime.datetime.now().isoformat(timespec="seconds")))
    return "new"


def _signed_loe_info(db, emp):
    """For the employee's Documents box: how many signed Letters of Employment from Recruitment are still to be filed,
    and whether the matching candidate has not uploaded one yet."""
    pending, has_app, has_any = 0, False, False
    for aid in _recruitment_app_ids_for(db, emp):
        has_app = True
        for d in db.execute("SELECT * FROM job_application_documents WHERE application_id=? AND doc_type=?", (aid, SIGNED_LOE_TYPE)).fetchall():
            has_any = True
            if not db.execute("SELECT 1 FROM employee_documents WHERE emp_id=? AND notes LIKE ?",
                              (emp["emp_id"], f"%[rec-doc #{d['id']}]%")).fetchone():
                pending += 1
    return {"pending": pending, "no_upload_yet": has_app and not has_any}


@app.route("/employees/<emp_id>/transfer-signed-loe", methods=["POST"])
def transfer_signed_loe(emp_id):
    """Copies the signed Letter of Employment the candidate uploaded (Recruitment) into this employee's Documents."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        abort(404)
    for aid in _recruitment_app_ids_for(db, emp):
        for d in db.execute("SELECT * FROM job_application_documents WHERE application_id=? AND doc_type=? ORDER BY id", (aid, SIGNED_LOE_TYPE)).fetchall():
            _file_signed_loe(db, emp_id, aid, d)
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id) + "#documents")


@app.route("/hr/recruitment/<int:app_id>/transfer-documents", methods=["POST"])
def recruitment_transfer_documents(app_id):
    """Manual counterpart to the automatic transfer in add_employee() -
    for an employee that was already created before this document
    transfer existed, or created without going through Create Employee
    Record at all. HR types in the target Employee ID and every
    document on this application gets copied over."""
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    emp_id = (request.form.get("emp_id") or "").strip()
    if not emp_id or db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return redirect(url_for("recruitment_detail", app_id=app_id))
    _copy_application_documents_to_employee(db, app_id, emp_id)
    db.commit()
    return redirect(url_for("edit_employee", emp_id=emp_id))


def _esc(value):
    """Escapes user-typed text for safe embedding inside a reportlab
    Paragraph, which interprets a small subset of HTML/XML markup in its
    string - without this, a stray '&' or '<' in someone's typed address
    or name would break PDF generation for that application."""
    return xml_escape(str(value)) if value else ""


def _application_pdf_styles():
    styles = getSampleStyleSheet()
    font = "STSong-Light"
    return {
        "company": ParagraphStyle("TMBCompany", parent=styles["Normal"], fontName=font, fontSize=10, alignment=1, spaceAfter=2),
        "title": ParagraphStyle("TMBTitle", parent=styles["Title"], fontName=font, fontSize=14, spaceAfter=8),
        "section": ParagraphStyle(
            "TMBSection", parent=styles["Heading2"], fontName=font, fontSize=10.5, spaceBefore=12, spaceAfter=5,
            textColor=colors.white, backColor=colors.HexColor("#374151"), leftIndent=4, borderPadding=4,
        ),
        "value": ParagraphStyle("TMBValue", parent=styles["Normal"], fontName=font, fontSize=9.5, leading=13),
        "cell": ParagraphStyle("TMBCell", parent=styles["Normal"], fontName=font, fontSize=8.5, leading=11),
        "header_cell": ParagraphStyle("TMBHeaderCell", parent=styles["Normal"], fontName=font, fontSize=8.5, leading=11),
    }


# English label/question text -> Simplified Chinese, reused verbatim from the
# same translations already built into recruitment_detail.html's bilingual
# toggle - kept as one flat dict (rather than per-string keys) so every
# hardcoded label in _build_application_form_pdf can just be wrapped in t().
PDF_TX = {
    "APPLICATION FORM": "求职申请表", "Position Applied For": "应聘职位",
    "PERSONAL INFORMATION": "个人资料", "Full Name": "姓名", "Chinese Name": "中文姓名",
    "Gender": "性别", "IC / Passport No": "身份证/护照号码", "Marital Status": "婚姻状况",
    "IC Colour": "身份证颜色", "Date of Birth": "出生日期", "Age": "年龄",
    "Height (cm)": "身高（厘米）", "Weight (kg)": "体重（公斤）", "Home Tel No": "住宅电话号码",
    "Office Tel No": "办公室电话号码", "Handphone No": "手机号码", "E-mail": "电子邮箱",
    "Religion": "宗教信仰", "Race": "种族", "Dialect": "方言", "Place of Birth": "出生地点",
    "Nationality": "国籍", "Driving License": "驾驶执照", "Car Owner": "是否拥有汽车",
    "National Service": "国民服役状况", "ORD / Vocation / Rank": "退伍日期/职务/军阶",
    "Address": "地址",
    "FAMILY PARTICULARS (Spouse, Children, Parents, Siblings)": "家庭成员资料（配偶、子女、父母、兄弟姐妹）",
    "Name": "姓名", "Relationship": "关系", "DOB": "出生日期", "Occupation": "职业",
    "Employer / School": "雇主/学校",
    "EDUCATIONAL BACKGROUND": "教育背景", "From": "起始", "To": "结束", "Institution": "院校",
    "Certificate / Diploma / Degree": "证书/文凭/学位",
    "OTHER QUALIFICATIONS / COURSES CURRENTLY ATTENDING": "其他资格证书/目前在读课程",
    "Course": "课程",
    "LANGUAGE AND DIALECT PROFICIENCY": "语言及方言能力", "Language": "语言", "Speak": "口语",
    "Read": "阅读", "Write": "写作",
    "COMPUTER LITERACY AND OTHER SKILLS": "电脑技能及其他技能",
    "HEALTH AND INTERESTS": "健康状况及兴趣爱好",
    "Mental/physical illness or serious condition": "精神/身体疾病或严重疾病",
    "Pre-existing illness / long-term treatment": "既往病史/长期治疗",
    "Smoke / Vape": "吸烟/电子烟", "Hobbies, Interests and Games": "爱好、兴趣及运动",
    "Club / Association Memberships": "俱乐部/社团会员资格",
    "EMPLOYMENT HISTORY (start with your present/most recent employer)": "工作经历（请从目前/最近的雇主开始填写）",
    "Supervisor's Title": "主管职位名称", "Basic Salary": "基本薪金", "Gross Salary": "总薪金",
    "13th Month Bonus (Months)": "第13个月花红（月数）", "Other Allowances": "其他津贴",
    "Reasons for Leaving": "离职原因", "Major Duties & Responsibilities": "主要职责",
    "Length of Notice Required": "所需通知期", "Earliest Start Date": "最早可上班日期",
    "Expected Salary": "期望薪金",
    "REFERENCES (do not include relatives; one should have supervised you before)": "推荐人（请勿填写亲属，其中一位应曾是您的主管）",
    "Contact Tel No": "联络电话号码", "Years Known": "认识年数",
    "SUPPLEMENTARY INFORMATION": "补充资料", "Question": "问题", "Answer": "答案", "Details": "详情",
    "Relatives/friends employed by or dealing with Tianma Group": "亲属/朋友受雇于或与天马集团有业务往来",
    "Immediate family working in a similar industry": "直系亲属从事相关行业",
    "Suspended, discharged or dismissed by a previous employer": "曾被前雇主停职、革职或解雇",
    "Under financial embarrassment": "陷入财务困境",
    "Under police investigation / charged / convicted": "接受警方调查/被起诉/被定罪",
    "Share in a business undertaking (non public-listed)": "持有非上市商业机构股权",
    "Holding directorship or other appointment": "担任董事或其他职务",
    "PERSON TO CONTACT IN CASE OF EMERGENCY": "紧急联络人", "Contact": "联络人",
    "Home": "住宅", "Office": "办公室", "Mobile": "手机",
    "DECLARATION": "声明", "Agreed": "已同意",
    "Electronic signature (typed name)": "电子签名（打字姓名）", "Date": "日期",
    "SUPPORTING DOCUMENTS INCLUDED IN THIS PDF": "本PDF包含的证明文件",
    "Type": "类型", "File": "文件", "None given.": "未填写。",
    "I declare that the information given by me in this application for employment is accurate and true. "
    "By providing the information set out in this form, I agree and consent to the Company and its related "
    "corporations collecting, using, disclosing and sharing my personal data as set out in the Group's Data "
    "Protection Policy, accessible at http://www.tianmaco.com.":
        "本人声明，本求职申请表中所提供的资料均属准确真实。本人透过提供本表格所载资料，同意并允许公司及其关联企业收集、使用、"
        "披露及分享本人的个人资料，详情载于集团的《数据保护政策》，可于 http://www.tianmaco.com 查阅。",
}
PDF_YN_ZH = {"Yes": "是", "No": "否"}
PDF_SALUTATION_ZH = {"Mr.": "先生", "Mdm.": "夫人", "Ms.": "女士"}
PDF_GENDER_ZH = {"Male": "男", "Female": "女"}
PDF_MARITAL_ZH = {"Single": "单身", "Married": "已婚", "Divorced": "离异", "Widowed": "丧偶"}
PDF_NS_ZH = {"Completed": "已完成", "Exempted": "已豁免", "Reservist": "后备军人", "Others": "其他"}
PDF_PROF_ZH = {"Slight": "略懂", "Fair": "一般", "Fluent": "流利"}
PDF_DOC_TYPE_ZH = {"Resume / CV": "简历", "Certificate / Diploma": "证书/文凭", "License": "执照", "Other Supporting Document": "其他证明文件"}


def _build_application_form_pdf(a, family, education, other_quals, languages, employment, documents, photo_path=None, lang="en"):
    """Renders the application's data (same fields as the Recruitment
    detail page) as a fresh, clean PDF using reportlab - not a copy of
    the on-screen HTML, since that page's CSS (grid layout, print
    media) isn't something a Python PDF library can reliably reproduce.
    Used by recruitment_combined_pdf() as the first pages of the merged
    PDF, followed by the candidate's actual uploaded documents.
    photo_path, if given and it exists on disk, is the candidate's own
    uploaded photo (job_applications.photo_stored_name) - placed top
    right, same spot as the photo box on the paper form. lang="zh"
    switches every static label/question to Simplified Chinese via
    PDF_TX (see above) - free-text answers the candidate typed always
    stay exactly as submitted, same rule as the on-screen toggle."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4, topMargin=1.5 * cm, bottomMargin=1.5 * cm, leftMargin=1.5 * cm, rightMargin=1.5 * cm,
    )
    s = _application_pdf_styles()
    story = []

    def t(text):
        return PDF_TX.get(text, text) if lang == "zh" else text

    def tv(value, value_map):
        return value_map.get(value, value) if (lang == "zh" and value) else value

    logo_path = os.path.join(app.static_folder, "img", "tmb_logo.jpg")
    photo_draw_w = 2.5 * cm
    photo_flowable = ""
    if photo_path and os.path.exists(photo_path):
        with PILImage.open(photo_path) as im:
            photo_w, photo_h = im.size
        photo_draw_h = photo_draw_w * photo_h / photo_w
        photo_flowable = RLImage(photo_path, width=photo_draw_w, height=photo_draw_h)
    if os.path.exists(logo_path):
        with PILImage.open(logo_path) as im:
            logo_w, logo_h = im.size
        logo_draw_h = 0.8 * cm
        logo_draw_w = logo_draw_h * logo_w / logo_h
        header_row = [
            RLImage(logo_path, width=logo_draw_w, height=logo_draw_h),
            [Paragraph("TIANMA PRECISION SDN. BHD.", s["company"]), Paragraph(t("APPLICATION FORM"), s["title"])],
        ]
        col_widths = [logo_draw_w + 0.3 * cm, doc.width - logo_draw_w - photo_draw_w - 0.6 * cm]
        if photo_flowable:
            header_row.append(photo_flowable)
            col_widths.append(photo_draw_w + 0.3 * cm)
        header_tbl = Table([header_row], colWidths=col_widths)
        header_tbl.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (-1, 0), (-1, 0), "RIGHT")]))
        story.append(header_tbl)
        story.append(Spacer(1, 6))
    else:
        story.append(Paragraph("TIANMA PRECISION SDN. BHD.", s["company"]))
        story.append(Paragraph(t("APPLICATION FORM"), s["title"]))
    story.append(Paragraph(f"<b>{t('Position Applied For')}:</b> {_esc(a['position_applied'])}", s["value"]))
    story.append(Spacer(1, 8))

    def section(title):
        story.append(Paragraph(t(title), s["section"]))

    def kv_grid(pairs, cols=2):
        rows = []
        for i in range(0, len(pairs), cols):
            row = [Paragraph(f"<b>{_esc(t(label))}:</b> {_esc(value) or '-'}", s["value"]) for label, value in pairs[i:i + cols]]
            while len(row) < cols:
                row.append("")
            rows.append(row)
        tbl = Table(rows, colWidths=[doc.width / cols] * cols)
        tbl.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
        story.append(tbl)

    def data_table(headers, rows):
        rows = [r for r in rows if any(r)]
        if not rows:
            story.append(Paragraph(t("None given."), s["value"]))
            return
        table_data = [[Paragraph(_esc(t(h)), s["header_cell"]) for h in headers]]
        for r in rows:
            table_data.append([Paragraph(_esc(c), s["cell"]) for c in r])
        tbl = Table(table_data, colWidths=[doc.width / len(headers)] * len(headers), repeatRows=1)
        tbl.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e5e7eb")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(tbl)

    section("PERSONAL INFORMATION")
    kv_grid([
        ("Full Name", f"{tv(a['salutation'], PDF_SALUTATION_ZH) or ''} {a['full_name'] or ''}".strip()),
        ("Chinese Name", a["chinese_name"]), ("Gender", tv(a["gender"], PDF_GENDER_ZH)),
        ("IC / Passport No", a["ic_passport_no"]), ("Marital Status", tv(a["marital_status"], PDF_MARITAL_ZH)),
        ("IC Colour", a["ic_color"]), ("Date of Birth", a["date_of_birth"]),
        ("Age", a["age"]), ("Height (cm)", a["height_cm"]), ("Weight (kg)", a["weight_kg"]),
        ("Home Tel No", a["home_tel_no"]), ("Office Tel No", a["office_tel_no"]),
        ("Handphone No", a["handphone_no"]), ("E-mail", a["email"]),
        ("Religion", a["religion"]), ("Race", a["race"]), ("Dialect", a["dialect"]),
        ("Place of Birth", a["place_of_birth"]), ("Nationality", a["nationality"]),
        ("Driving License", f"{tv(a['driving_license'], PDF_YN_ZH) or ''} {a['driving_license_class'] or ''}".strip()),
        ("Car Owner", tv(a["car_owner"], PDF_YN_ZH)), ("National Service", tv(a["national_service_status"], PDF_NS_ZH)),
        ("ORD / Vocation / Rank", f"{a['national_service_ord'] or '-'} / {a['national_service_vocation'] or '-'} / {a['national_service_last_rank'] or '-'}"),
    ])
    story.append(Paragraph(f"<b>{t('Address')}:</b> {_esc(a['address']) or '-'}", s["value"]))

    section("FAMILY PARTICULARS (Spouse, Children, Parents, Siblings)")
    data_table(["Name", "Relationship", "DOB", "Occupation", "Employer / School"],
               [[r.get("name"), r.get("relationship"), r.get("dob"), r.get("occupation"), r.get("employer")] for r in family])

    section("EDUCATIONAL BACKGROUND")
    data_table(["From", "To", "Institution", "Certificate / Diploma / Degree"],
               [[r.get("from"), r.get("to"), r.get("institution"), r.get("certificate")] for r in education])

    if other_quals:
        section("OTHER QUALIFICATIONS / COURSES CURRENTLY ATTENDING")
        data_table(["From", "To", "Institution", "Course"],
                   [[r.get("from"), r.get("to"), r.get("institution"), r.get("course")] for r in other_quals])

    section("LANGUAGE AND DIALECT PROFICIENCY")
    data_table(["Language", "Speak", "Read", "Write"],
               [[r.get("language"), tv(r.get("speak"), PDF_PROF_ZH), tv(r.get("read"), PDF_PROF_ZH), tv(r.get("write"), PDF_PROF_ZH)] for r in languages])

    if a["computer_skills"]:
        section("COMPUTER LITERACY AND OTHER SKILLS")
        story.append(Paragraph(_esc(a["computer_skills"]), s["value"]))

    section("HEALTH AND INTERESTS")
    for label, ans_key, detail_key in [
        ("Mental/physical illness or serious condition", "health_illness", "health_illness_details"),
        ("Pre-existing illness / long-term treatment", "health_treatment", "health_treatment_details"),
        ("Smoke / Vape", "smoke_vape", "smoke_vape_details"),
    ]:
        text = f"<b>{t(label)}:</b> {_esc(tv(a[ans_key], PDF_YN_ZH)) or '-'}"
        if a[detail_key]:
            text += f" - {_esc(a[detail_key])}"
        story.append(Paragraph(text, s["value"]))
    if a["hobbies"]:
        story.append(Paragraph(f"<b>{t('Hobbies, Interests and Games')}:</b> {_esc(a['hobbies'])}", s["value"]))
    if a["memberships"]:
        story.append(Paragraph(f"<b>{t('Club / Association Memberships')}:</b> {_esc(a['memberships'])}", s["value"]))

    section("EMPLOYMENT HISTORY (start with your present/most recent employer)")
    if employment:
        for r in employment:
            story.append(Paragraph(
                f"<b>{_esc(r.get('employer_name'))}</b> - {_esc(r.get('job_title'))} "
                f"({_esc(r.get('from'))} to {_esc(r.get('to'))})", s["value"],
            ))
            kv_grid([
                ("Supervisor's Title", r.get("supervisor_title")), ("Basic Salary", r.get("basic_salary")),
                ("Gross Salary", r.get("gross_salary")), ("13th Month Bonus (Months)", r.get("bonus_months")),
                ("Other Allowances", r.get("other_allowances")), ("Reasons for Leaving", r.get("reasons_leaving")),
            ])
            if r.get("duties"):
                story.append(Paragraph(f"<b>{t('Major Duties & Responsibilities')}:</b> {_esc(r['duties'])}", s["value"]))
            story.append(Spacer(1, 6))
    else:
        story.append(Paragraph(t("None given."), s["value"]))
    kv_grid([
        ("Length of Notice Required", a["notice_period"]), ("Earliest Start Date", a["earliest_start_date"]),
        ("Expected Salary", a["expected_salary"]),
    ])

    section("REFERENCES (do not include relatives; one should have supervised you before)")
    data_table(["Name", "Occupation", "Address", "Contact Tel No", "Years Known"], [
        [a["reference_1_name"], a["reference_1_occupation"], a["reference_1_address"], a["reference_1_tel"], a["reference_1_years_known"]],
        [a["reference_2_name"], a["reference_2_occupation"], a["reference_2_address"], a["reference_2_tel"], a["reference_2_years_known"]],
    ])

    section("SUPPLEMENTARY INFORMATION")
    supp_labels = [
        ("supp_relatives_in_group", "Relatives/friends employed by or dealing with Tianma Group"),
        ("supp_family_similar_industry", "Immediate family working in a similar industry"),
        ("supp_suspended_discharged", "Suspended, discharged or dismissed by a previous employer"),
        ("supp_financial_embarrassment", "Under financial embarrassment"),
        ("supp_police_investigation", "Under police investigation / charged / convicted"),
        ("supp_business_share", "Share in a business undertaking (non public-listed)"),
        ("supp_directorship", "Holding directorship or other appointment"),
    ]
    data_table(["Question", "Answer", "Details"],
               [[t(label), tv(a[key], PDF_YN_ZH) or "-", a[key + "_details"] or ""] for key, label in supp_labels])

    section("PERSON TO CONTACT IN CASE OF EMERGENCY")
    any_contact = False
    for n in (1, 2):
        name = a[f"emergency_contact_{n}_name"]
        if not name:
            continue
        any_contact = True
        story.append(Paragraph(
            f"<b>{t('Contact')} {n}:</b> {_esc(name)} ({_esc(a[f'emergency_contact_{n}_relationship']) or '-'})<br/>"
            f"{_esc(a[f'emergency_contact_{n}_address'])}<br/>"
            f"{t('Home')}: {_esc(a[f'emergency_contact_{n}_home_tel']) or '-'} &middot; "
            f"{t('Office')}: {_esc(a[f'emergency_contact_{n}_office_tel']) or '-'} &middot; "
            f"{t('Mobile')}: {_esc(a[f'emergency_contact_{n}_handphone']) or '-'}<br/>"
            f"{_esc(a[f'emergency_contact_{n}_email'])}",
            s["value"],
        ))
    if not any_contact:
        story.append(Paragraph(t("None given."), s["value"]))

    section("DECLARATION")
    story.append(Paragraph(
        t(
            "I declare that the information given by me in this application for employment is accurate and true. "
            "By providing the information set out in this form, I agree and consent to the Company and its related "
            "corporations collecting, using, disclosing and sharing my personal data as set out in the Group's Data "
            "Protection Policy, accessible at http://www.tianmaco.com."
        ),
        s["value"],
    ))
    story.append(Paragraph(
        f"<b>{t('Agreed')}:</b> {tv('Yes' if a['declaration_agreed'] == 'Y' else 'No', PDF_YN_ZH)} &middot; "
        f"<b>{t('Electronic signature (typed name)')}:</b> {_esc(a['applicant_signature_name']) or '-'} &middot; "
        f"<b>{t('Date')}:</b> {_esc(a['declaration_date']) or '-'}",
        s["value"],
    ))

    if documents:
        section("SUPPORTING DOCUMENTS INCLUDED IN THIS PDF")
        data_table(["Type", "File"], [[tv(d["doc_type"], PDF_DOC_TYPE_ZH), d["original_name"]] for d in documents])

    doc.build(story)
    buf.seek(0)
    return buf.read()


def _image_to_pdf_page_bytes(image_path):
    """Renders one image file as a single full A4 PDF page, scaled to
    fit - so a candidate's JPG/PNG certificate can be appended into the
    merged PDF alongside real PDF documents, instead of just being
    listed by name."""
    buf = io.BytesIO()
    c = pdfcanvas.Canvas(buf, pagesize=A4)
    page_w, page_h = A4
    margin = 1.5 * cm
    max_w, max_h = page_w - 2 * margin, page_h - 2 * margin
    with PILImage.open(image_path) as im:
        im_w, im_h = im.size
    scale = min(max_w / im_w, max_h / im_h, 1.0)
    draw_w, draw_h = im_w * scale, im_h * scale
    x, y = (page_w - draw_w) / 2, (page_h - draw_h) / 2
    c.drawImage(image_path, x, y, width=draw_w, height=draw_h, preserveAspectRatio=True, mask="auto")
    c.showPage()
    c.save()
    buf.seek(0)
    return buf.read()


# What to print, per checklist item: images go two to a page (I/C front + back, bank proof) or one per page.
PRINT_A4_KINDS = {"ic": 2, "passport": 2, "visa": 2, "bank_proof": 2, "signed_loe": 1, "medical": 1, "photo": 1}


def _trim_photo_background(im):
    """Cuts away the table / cloth around a photographed card or passport page and straightens it, leaving white
    paper around it. Only when a clear card-shaped object sits on a fairly even background - otherwise (busy
    background, scan already trimmed, anything unsure) the picture is returned exactly as it was."""
    from PIL import ImageChops, ImageDraw, ImageFilter
    resample = getattr(PILImage, "Resampling", PILImage)
    small = im.copy()
    small.thumbnail((500, 500))
    w, h = small.size
    ring = max(2, min(w, h) // 100)
    edge = []
    for box in ((0, 0, w, ring), (0, h - ring, w, h), (0, 0, ring, h), (w - ring, 0, w, h)):
        edge += list(small.crop(box).getdata())
    bg = tuple(sorted(p[i] for p in edge)[len(edge) // 2] for i in range(3))
    if sum(max(abs(p[i] - bg[i]) for i in range(3)) <= 45 for p in edge) < 0.7 * len(edge):
        return im
    r, g, b = ImageChops.difference(small, PILImage.new("RGB", small.size, bg)).split()
    mask = ImageChops.lighter(ImageChops.lighter(r, g), b).point(lambda v: 255 if v > 45 else 0)
    mask = mask.filter(ImageFilter.MinFilter(5)).filter(ImageFilter.MaxFilter(5))   # drop specks

    def area(angle):
        found = mask.rotate(angle).getbbox()
        return (found[2] - found[0]) * (found[3] - found[1]) if found else w * h

    angle = min((a / 4 for a in range(-32, 33)), key=lambda a: (area(a), abs(a)))   # up to 8 degrees of tilt
    turned = mask.rotate(angle)

    def longest_run(values):
        limit, best, start = max(values) * 0.5, (0, 0), None
        for i, v in enumerate(list(values) + [-1]):
            if v > limit and start is None:
                start = i
            elif v <= limit and start is not None:
                if i - start > best[1] - best[0]:
                    best = (start, i)
                start = None
        return best

    top, bottom = longest_run(list(turned.resize((1, h), resample.BOX).getdata()))
    left, right = longest_run(list(turned.resize((w, 1), resample.BOX).getdata()))
    bw, bh = right - left, bottom - top
    if bw <= 0 or bh <= 0 or not 0.2 <= bw * bh / (w * h) <= 0.985:
        return im
    if not 1.2 <= max(bw, bh) / min(bw, bh) <= 1.85:      # ID cards are about 1.59, passport pages about 1.42
        return im
    filled = list(turned.crop((left, top, right, bottom)).resize((1, 1), resample.BOX).getdata())[0]
    if filled < 0.7 * 255:
        return im
    whole = im.rotate(angle, resample=resample.BICUBIC, fillcolor=bg)
    sx, sy = im.width / w, im.height / h
    inset = max(1, round(0.004 * bw * sx))
    card = whole.crop((round(left * sx) + inset, round(top * sy) + inset,
                       round(right * sx) - inset, round(bottom * sy) - inset))
    corners = PILImage.new("L", card.size, 0)
    ImageDraw.Draw(corners).rounded_rectangle((0, 0, card.width - 1, card.height - 1),
                                              radius=round(0.038 * max(card.size)), fill=255)
    out = PILImage.new("RGB", card.size, "white")
    out.paste(card, mask=corners)
    return out


def _brighten_for_print(im, level):
    """Phone photos of cards print darker than they look on screen: stretches the picture's own darkest-to-lightest
    range, lifts the middle tones (level 1 = brighter, 2 = extra bright) and sharpens lightly. Colours are kept."""
    from PIL import ImageFilter
    gamma = {1: 0.78, 2: 0.6}.get(level)
    if gamma is None:
        return im
    counts = im.convert("L").histogram()[:253]   # pure white (the paper round a trimmed card) doesn't count
    total = sum(counts)
    if not total:
        return im

    def level_at(share):
        seen = 0
        for value, n in enumerate(counts):
            seen += n
            if seen >= share * total:
                return value
        return 252

    low, high = min(level_at(0.01), 70), max(level_at(0.985), 150)
    table = [round(252 * min(max((v - low) / (high - low), 0), 1) ** gamma) for v in range(255)] + [255]
    return im.point(table * 3).filter(ImageFilter.UnsharpMask(radius=2, percent=70, threshold=3))


def _a4_print_pdf(app_dir, docs, title, per_page, trim=False, light=0):
    """One A4 PDF of a candidate's uploaded files for printing: JPG/PNG are straightened (phone photos are often
    sideways), shrunk to fit and placed `per_page` to a page (I/C front above back); PDFs are appended as they are."""
    from PIL import ImageOps
    writer = PdfWriter()
    images = []   # (PIL image, caption)
    pdfs_after = []

    def flush(imgs):
        for start in range(0, len(imgs), per_page):
            group = imgs[start:start + per_page]
            buf = io.BytesIO()
            cv = pdfcanvas.Canvas(buf, pagesize=A4)
            pw, ph = A4
            margin = 1.5 * cm
            cv.setFont("Helvetica", 8)
            cv.setFillColor(colors.HexColor("#6b7280"))
            if title:
                cv.drawString(margin, ph - 1.0 * cm, title)
            slot_h = (ph - 2 * margin - 0.6 * cm) / per_page
            for n, (im, caption) in enumerate(group):
                max_w, max_h = pw - 2 * margin, slot_h - 0.8 * cm
                scale = min(max_w / im.width, max_h / im.height)
                dw, dh = im.width * scale, im.height * scale
                top = ph - margin - 0.6 * cm - n * slot_h
                x, y = (pw - dw) / 2, top - 0.5 * cm - dh
                ib = io.BytesIO()
                im.save(ib, "JPEG", quality=88)
                ib.seek(0)
                cv.drawImage(ImageReader(ib), x, y, width=dw, height=dh)
                if title:
                    cv.setFont("Helvetica", 7)
                    cv.drawString(x, y - 0.35 * cm, caption)
            cv.showPage()
            cv.save()
            buf.seek(0)
            for page in PdfReader(buf).pages:
                writer.add_page(page)

    for d in docs:
        path = os.path.join(app_dir, d["stored_name"])
        if not os.path.exists(path):
            continue
        ext = d["stored_name"].rsplit(".", 1)[-1].lower()
        try:
            if ext in ("jpg", "jpeg", "png"):
                with PILImage.open(path) as im:
                    im = ImageOps.exif_transpose(im)
                    if im.mode in ("RGBA", "LA", "P"):
                        bg = PILImage.new("RGB", im.size, "white")
                        im = im.convert("RGBA")
                        bg.paste(im, mask=im.split()[3])
                        im = bg
                    im = im.convert("RGB")
                    if max(im.size) > 2400:
                        im.thumbnail((2400, 2400))
                    if trim:
                        im = _trim_photo_background(im)
                    if light:
                        im = _brighten_for_print(im, light)
                    images.append((im.copy(), d["original_name"]))
            elif ext == "pdf":
                flush(images); images = []
                for page in PdfReader(path).pages:
                    writer.add_page(page)
        except Exception:
            continue
    flush(images)
    if len(writer.pages) == 0:
        return None
    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()


@app.route("/hr/recruitment/<int:app_id>/print/<kind>")
def recruitment_print_a4(app_id, kind):
    """A4 print-out of one checklist item's files (e.g. the I/C: front and back on one page)."""
    if kind not in PRINT_A4_KINDS:
        abort(404)
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    label = next(lbl for k, lbl, _h, _i in CANDIDATE_DOC_CHECKLIST if k == kind)
    docs = db.execute("SELECT * FROM job_application_documents WHERE application_id=? AND doc_type=? ORDER BY id",
                      (app_id, label)).fetchall()
    app_dir = os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id))
    pdf = _a4_print_pdf(app_dir, docs, f"{label} - {application['full_name']}", PRINT_A4_KINDS[kind])
    if pdf is None:
        return "No printable file has been uploaded for this item yet.", 404
    safe = "".join(ch if ch.isalnum() or ch in " -_" else "" for ch in (application["full_name"] or "candidate")).strip().replace(" ", "_")
    return send_file(io.BytesIO(pdf), mimetype="application/pdf", as_attachment=False,
                     download_name=f"{kind}_{safe}_A4.pdf")


@app.route("/hr/recruitment/<int:app_id>/combined-pdf")
def recruitment_combined_pdf(app_id):
    """Merges a freshly generated PDF of the application's data with
    every uploaded supporting document (PDFs appended as-is, JPG/PNG
    images converted to a full page each) into one downloadable PDF -
    so HR gets the actual document content in one file, not just a list
    of links that only work on-screen. A document that's gone missing
    from disk, or fails to parse (corrupt/encrypted PDF), is silently
    skipped rather than failing the whole download."""
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    documents = db.execute(
        "SELECT * FROM job_application_documents WHERE application_id=? ORDER BY id", (app_id,)
    ).fetchall()
    family = json.loads(application["family_particulars_json"] or "[]")
    education = json.loads(application["education_json"] or "[]")
    other_quals = json.loads(application["other_qualifications_json"] or "[]")
    languages = json.loads(application["languages_json"] or "[]")
    employment = json.loads(application["employment_history_json"] or "[]")

    app_dir = os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id))
    photo_path = os.path.join(app_dir, application["photo_stored_name"]) if application["photo_stored_name"] else None
    lang = "zh" if request.args.get("lang") == "zh" else "en"
    form_pdf_bytes = _build_application_form_pdf(
        application, family, education, other_quals, languages, employment, documents, photo_path=photo_path, lang=lang,
    )

    writer = PdfWriter()
    for page in PdfReader(io.BytesIO(form_pdf_bytes)).pages:
        writer.add_page(page)

    for d in documents:
        path = os.path.join(app_dir, d["stored_name"])
        if not os.path.exists(path):
            continue
        ext = d["stored_name"].rsplit(".", 1)[-1].lower()
        try:
            if ext == "pdf":
                for page in PdfReader(path).pages:
                    writer.add_page(page)
            elif ext in ("jpg", "jpeg", "png"):
                for page in PdfReader(io.BytesIO(_image_to_pdf_page_bytes(path))).pages:
                    writer.add_page(page)
        except Exception:
            continue

    out = io.BytesIO()
    writer.write(out)
    out.seek(0)
    safe_name = "".join(ch if ch.isalnum() or ch in " -_" else "" for ch in (application["full_name"] or "application")).strip().replace(" ", "_")
    return send_file(
        out, mimetype="application/pdf", as_attachment=True,
        download_name=f"{safe_name or 'application'}_application.pdf",
    )


@app.route("/hr/recruitment/<int:app_id>/documents/<int:doc_id>")
def recruitment_document(app_id, doc_id):
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    doc = db.execute(
        "SELECT * FROM job_application_documents WHERE id=? AND application_id=?", (doc_id, app_id)
    ).fetchone()
    if doc is None:
        abort(404)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id)), doc["stored_name"],
        as_attachment=False, download_name=doc["original_name"],
    )


@app.route("/hr/recruitment/<int:app_id>/update", methods=["POST"])
def recruitment_update(app_id):
    db = get_db()
    application = db.execute("SELECT * FROM job_applications WHERE id=?", (app_id,)).fetchone()
    if application is None:
        abort(404)
    if not _can_review_application(application):
        abort(403)
    if session.get("hr_role") == "approver":
        # A reviewer can update their own review, but only full HR
        # reassigns who the application is handed to.
        db.execute(
            """UPDATE job_applications SET status=?, decision=?, comments=?, appointment_department=?,
               official_use_date=?, reviewed_by=?, reviewed_at=?,
               interview_date=?, interview_time=?, interview_notes=?, interview_interviewer=? WHERE id=?""",
            (request.form.get("status"), request.form.get("decision"), request.form.get("comments"),
             request.form.get("appointment_department"), request.form.get("official_use_date"),
             session.get("hr_username"), datetime.datetime.now(MYT).isoformat(timespec="seconds"),
             request.form.get("interview_date") or None, request.form.get("interview_time") or None,
             (request.form.get("interview_notes") or "").strip() or None,
             (request.form.get("interview_interviewer") or "").strip() or None, app_id),
        )
    else:
        db.execute(
            """UPDATE job_applications SET status=?, decision=?, comments=?, appointment_department=?,
               official_use_date=?, reviewed_by=?, reviewed_at=?, assigned_reviewer_username=?,
               position_applied=?, bank_name=?, bank_account_no=?, epf_no=?, tax_no=?,
               interview_date=?, interview_time=?, interview_notes=?, interview_interviewer=? WHERE id=?""",
            (request.form.get("status"), request.form.get("decision"), request.form.get("comments"),
             request.form.get("appointment_department"), request.form.get("official_use_date"),
             session.get("hr_username"), datetime.datetime.now(MYT).isoformat(timespec="seconds"),
             request.form.get("assigned_reviewer_username") or None,
             request.form.get("position_applied") or None,
             request.form.get("bank_name") or None, request.form.get("bank_account_no") or None,
             request.form.get("epf_no") or None, request.form.get("tax_no") or None,
             request.form.get("interview_date") or None, request.form.get("interview_time") or None,
             (request.form.get("interview_notes") or "").strip() or None,
             (request.form.get("interview_interviewer") or "").strip() or None, app_id),
        )
    db.commit()
    return redirect(url_for("recruitment_detail", app_id=app_id))


@app.route("/hr/recruitment/<int:app_id>/delete", methods=["POST"])
def recruitment_delete(app_id):
    """Permanently removes an application (e.g. a duplicate or test entry)
    - the row, its documents, and its uploaded files. Full HR only."""
    db = get_db()
    if session.get("hr_role") == "approver":
        abort(403)
    if db.execute("SELECT 1 FROM job_applications WHERE id=?", (app_id,)).fetchone() is None:
        abort(404)
    db.execute("DELETE FROM job_application_documents WHERE application_id=?", (app_id,))
    db.execute("DELETE FROM job_applications WHERE id=?", (app_id,))
    db.commit()
    app_dir = os.path.join(UPLOAD_DIR, RECRUITMENT_UPLOAD_DIR_NAME, str(app_id))
    if os.path.isdir(app_dir):
        shutil.rmtree(app_dir)
    return redirect(url_for("recruitment_list"))


# ---------------- Public Holidays ----------------

@app.route("/holidays", methods=["GET", "POST"])
def holidays():
    db = get_db()
    if request.method == "POST":
        date = request.form.get("date")
        name = request.form.get("name")
        remarks = request.form.get("remarks") or None
        state = request.form.get("state") or "MY"
        if date and name:
            day = datetime.date.fromisoformat(date).strftime("%A")
            db.execute(
                "INSERT INTO public_holidays (date, day, name, remarks, state) VALUES (?,?,?,?,?)",
                (date, day, name, remarks, state),
            )
            db.commit()
        return redirect(url_for("holidays"))
    rows = db.execute("SELECT * FROM public_holidays ORDER BY date").fetchall()
    return render_template("holidays.html", holidays=rows, base_options=BASE_OPTIONS)


@app.route("/holidays/<int:holiday_id>/delete", methods=["POST"])
def delete_holiday(holiday_id):
    db = get_db()
    db.execute("DELETE FROM public_holidays WHERE id=?", (holiday_id,))
    db.commit()
    return redirect(url_for("holidays"))


# ---------------- Export API (for the Staff Leave Portal) ----------------
# Read-only JSON feed the Staff Leave Portal's HR dashboard pulls from to
# publish a month's payroll figures as staff payslips. CORS is wide open
# since this only ever serves localhost-to-localhost during development.

@app.route("/api/payroll-export/<int:year>/<int:month>")
def api_payroll_export(year, month):
    from flask import jsonify

    db = get_db()
    emps = db.execute(
        """SELECT emp_id, full_name, department, position, status, ic_passport_no,
                  date_of_birth, marital_status, date_joined, last_working_day,
                  probation_end_date, confirmation_date
           FROM employees ORDER BY emp_id"""
    ).fetchall()
    finalized_ids = {
        r["emp_id"] for r in db.execute(
            "SELECT emp_id FROM payroll_runs WHERE year=? AND month=?", (year, month)
        ).fetchall()
    }

    employees_out = []
    for e in emps:
        p = payroll_calc.get_payroll_result(db, e["emp_id"], year, month)
        employees_out.append({
            "empId": e["emp_id"],
            "name": e["full_name"],
            "department": e["department"],
            "position": e["position"],
            "status": e["status"],
            "icPassport": e["ic_passport_no"],
            "dob": e["date_of_birth"],
            "maritalStatus": e["marital_status"],
            "dateJoined": e["date_joined"],
            "lastWorkingDay": e["last_working_day"],
            "probationEndDate": e["probation_end_date"],
            "confirmationDate": e["confirmation_date"],
            "finalized": e["emp_id"] in finalized_ids,
            "payroll": {
                "basic": p["basic_salary"],
                "fixedAllow": p["fixed_allowance"],
                "varAllow": p["variable_allowance"],
                "transport": p["transport_allowance"],
                "meal": p["meal_allowance"],
                "cewi": p["cewi_allowance"],
                "ot15h": p["ot_hours_1_5"],
                "ot20h": p["ot_hours_2_0"],
                "ot30h": p["ot_hours_3_0"],
                "otRate": p["ot_hourly_rate"],
                "totalOt": p["ot_pay"],
                "gross": p["gross_pay"],
                "epfEmp": p["epf_employee"],
                "epfEr": p["epf_employer"],
                "socsoEmp": p["socso_employee"],
                "socsoEr": p["socso_employer"],
                "eisEmp": p["eis_employee"],
                "eisEr": p["eis_employer"],
                "pcb": p["pcb"],
                "skbbk": p["skbbk_employee"],
                "hrdLevy": p["hrd_levy_employer"],
                "netPay": p["net_pay"],
            },
        })

    resp = jsonify({
        "year": year,
        "month": month,
        "monthName": MONTH_NAMES[month],
        "employees": employees_out,
    })
    resp.headers["Access-Control-Allow-Origin"] = "*"
    return resp


# ---------------- Staff Portal: Pages ----------------

@app.route("/portal")
@portal_login_required
def portal_dashboard():
    db = get_db()
    emp = current_portal_employee(db)
    today = datetime.date.today()

    recent_runs = db.execute(
        """SELECT year, month, net_pay FROM payroll_runs WHERE emp_id=?
           ORDER BY year DESC, month DESC LIMIT 12""",
        (emp["emp_id"],),
    ).fetchall()
    latest_run = next(
        (r for r in recent_runs if today >= payslip_release_date(db, r["year"], r["month"])), None
    )

    al_used = db.execute(
        """SELECT COALESCE(SUM(al_days), 0) AS used FROM attendance_monthly
           WHERE emp_id=? AND year=?""",
        (emp["emp_id"], today.year),
    ).fetchone()["used"]
    prorated_al, _al_note = _prorated_al_note(emp, today.year)
    al_entitlement = prorated_al if prorated_al is not None else (emp["annual_leave_entitlement"] or 0)
    al_balance = round(al_entitlement + _al_bf_for_year(emp, today.year) - al_used, 2)

    pending_leave = db.execute(
        """SELECT COUNT(*) AS n FROM leave_requests WHERE emp_id=? AND status='Pending'""",
        (emp["emp_id"],),
    ).fetchone()["n"]
    pending_trip = db.execute(
        """SELECT COUNT(*) AS n FROM business_trips WHERE emp_id=? AND status='Pending'""",
        (emp["emp_id"],),
    ).fetchone()["n"]
    pending_own_ot = 0
    if emp["ot_approval_required"] == "Y":
        pending_own_ot = db.execute(
            """SELECT COUNT(*) AS n FROM ot_claims WHERE emp_id=? AND status='Pending'""",
            (emp["emp_id"],),
        ).fetchone()["n"]

    # If this employee is also an HR/approver user (e.g. Mr Kee = K003 and
    # hr_users 'kee'), surface their own supervisor reminders here too, so
    # they don't need a separate HR login just to see them.
    supervisor = None
    if emp["hr_username"]:
        hr_user = db.execute(
            "SELECT username, can_approve_leave, can_approve_appraisal, can_approve_ot, can_review_recruitment FROM hr_users WHERE username=?",
            (emp["hr_username"],),
        ).fetchone()
        if hr_user:
            team_pending_leave = 0
            team_pending_trip = 0
            if hr_user["can_approve_leave"] == "Y":
                team_pending_leave = db.execute(
                    """SELECT COUNT(*) AS c FROM leave_requests lr
                       JOIN employees e ON e.emp_id = lr.emp_id
                       WHERE lr.status='Pending' AND e.leave_approver_username=?""",
                    (hr_user["username"],),
                ).fetchone()["c"]
                team_pending_trip = db.execute(
                    """SELECT COUNT(*) AS c FROM business_trips bt
                       JOIN employees e ON e.emp_id = bt.emp_id
                       WHERE bt.status='Pending' AND e.leave_approver_username=?""",
                    (hr_user["username"],),
                ).fetchone()["c"]
            team_pending_appraisal = 0
            if hr_user["can_approve_appraisal"] == "Y":
                team_pending_appraisal = db.execute(
                    """SELECT COUNT(*) AS c FROM employees e
                       WHERE e.appraisal_supervisor_username=? AND e.status != 'Inactive'
                         AND NOT EXISTS (SELECT 1 FROM appraisals a WHERE a.emp_id = e.emp_id)""",
                    (hr_user["username"],),
                ).fetchone()["c"]
            # can_approve_ot is a single company-wide approver (not a per-
            # employee assignment like Leave Approver), so this counts every
            # pending OT claim, not just this supervisor's own team.
            team_pending_ot = 0
            if hr_user["can_approve_ot"] == "Y":
                team_pending_ot = db.execute(
                    "SELECT COUNT(*) AS c FROM ot_claims WHERE status='Pending'"
                ).fetchone()["c"]
            team_pending_recruitment = 0
            if hr_user["can_review_recruitment"] == "Y":
                team_pending_recruitment = db.execute(
                    "SELECT COUNT(*) AS c FROM job_applications WHERE status='New' AND assigned_reviewer_username=?",
                    (hr_user["username"],),
                ).fetchone()["c"]
            if (hr_user["can_approve_leave"] == "Y" or hr_user["can_approve_appraisal"] == "Y"
                    or hr_user["can_approve_ot"] == "Y" or hr_user["can_review_recruitment"] == "Y"):
                supervisor = {"pending_leave": team_pending_leave, "pending_trip": team_pending_trip,
                              "pending_appraisal": team_pending_appraisal, "pending_ot": team_pending_ot,
                              "pending_recruitment": team_pending_recruitment}

    return render_template(
        "portal_dashboard.html", emp=emp, latest_run=latest_run,
        al_balance=al_balance, pending_leave=pending_leave, pending_trip=pending_trip,
        pending_own_ot=pending_own_ot, supervisor=supervisor,
    )


@app.route("/portal/payslips")
@portal_login_required
def portal_payslips():
    db = get_db()
    emp = current_portal_employee(db)
    today = datetime.date.today()
    all_rows = db.execute(
        """SELECT year, month, net_pay, finalized_at FROM payroll_runs
           WHERE emp_id=? ORDER BY year DESC, month DESC""",
        (emp["emp_id"],),
    ).fetchall()
    # Only months whose release date has arrived are shown at all - a row
    # (and its Net Pay figure) simply doesn't exist yet from the employee's
    # point of view before then, not just the itemized breakdown.
    rows = [r for r in all_rows if today >= payslip_release_date(db, r["year"], r["month"])]
    # A payroll_runs row can exist for a month before someone actually
    # joined (e.g. finalized while their Date Joined was still wrong/unset,
    # later corrected to net RM0.00) - don't show that month at all rather
    # than a confusing zero payslip for a month they weren't employed.
    date_joined = payroll_calc._parse_date(emp["date_joined"])
    last_working_day = payroll_calc._parse_date(emp["last_working_day"])
    def _was_employed(year, month):
        days_in_month = calendar.monthrange(year, month)[1]
        month_start = datetime.date(year, month, 1)
        month_end = datetime.date(year, month, days_in_month)
        if date_joined and date_joined > month_end:
            return False
        if last_working_day and last_working_day < month_start:
            return False
        return True
    rows = [r for r in rows if _was_employed(r["year"], r["month"])]
    return render_template("portal_payslips.html", emp=emp, rows=rows)


@app.route("/portal/payslips/<int:year>/<int:month>")
@portal_login_required
def portal_payslip(year, month):
    db = get_db()
    emp = current_portal_employee(db)
    finalized = db.execute(
        "SELECT 1 FROM payroll_runs WHERE emp_id=? AND year=? AND month=?",
        (emp["emp_id"], year, month),
    ).fetchone()
    if not finalized:
        return "Payslip not available for this month yet.", 404
    if datetime.date.today() < payslip_release_date(db, year, month):
        return "This payslip hasn't been released yet. Please check back later.", 404
    result = payroll_calc.get_payroll_result(db, emp["emp_id"], year, month)
    return render_template("portal_payslip.html", emp=emp, r=result, year=year, month=month,
                            socso_base=_payslip_socso_base(db, result),
                            payment_date=payment_date_for(year, month),
                            days_in_month=calendar.monthrange(year, month)[1])


@app.route("/portal/attendance")
@portal_login_required
def portal_attendance():
    db = get_db()
    emp = current_portal_employee(db)
    year = request.args.get("year", type=int) or datetime.date.today().year

    rows = db.execute(
        """SELECT * FROM attendance_monthly WHERE emp_id=? AND year=? ORDER BY month""",
        (emp["emp_id"], year),
    ).fetchall()

    # A row can exist for a month before someone actually joined (or after
    # they left) from a bulk-seeded/imported attendance table - exclude
    # those from what the employee sees and from their leave-balance sums.
    date_joined = payroll_calc._parse_date(emp["date_joined"])
    last_working_day = payroll_calc._parse_date(emp["last_working_day"])
    def _was_employed(month):
        days_in_month = calendar.monthrange(year, month)[1]
        month_start = datetime.date(year, month, 1)
        month_end = datetime.date(year, month, days_in_month)
        if date_joined and date_joined > month_end:
            return False
        if last_working_day and last_working_day < month_start:
            return False
        return True
    today = datetime.date.today()
    def _not_future(month):
        return (year, month) <= (today.year, today.month)
    rows = [r for r in rows if _was_employed(r["month"]) and _not_future(r["month"])]

    al_used = sum(r["al_days"] or 0 for r in rows)
    mc_used = sum(r["mc_days"] or 0 for r in rows)
    hl_used = sum(r["hl_days"] or 0 for r in rows)
    prorated_al, _al_note = _prorated_al_note(emp, year)
    al_entitlement = prorated_al if prorated_al is not None else (emp["annual_leave_entitlement"] or 0)
    al_balance = round(al_entitlement + _al_bf_for_year(emp, year) - al_used, 2)
    mc_balance = (emp["mc_entitlement"] or 0) - mc_used
    hl_balance = (emp["hospitalisation_leave_entitlement"] or 0) - hl_used

    years = db.execute(
        "SELECT DISTINCT year FROM attendance_monthly WHERE emp_id=? ORDER BY year DESC",
        (emp["emp_id"],),
    ).fetchall()
    if not years:
        years = [{"year": year}]

    return render_template(
        "portal_attendance.html", emp=emp, rows=rows, year=year, years=years,
        al_used=al_used, mc_used=mc_used, al_balance=al_balance, mc_balance=mc_balance,
        hl_used=hl_used, hl_balance=hl_balance,
    )


# A Clock Out within this many minutes of the Clock In is an accidental double tap, not the end of
# the working day: it is ignored, and if one was already saved a later Clock Out replaces it.
CLOCK_REPEAT_WINDOW_MINUTES = 10


def _accidental_clock_out(row):
    """True if this day's saved Time Out is within the repeat window of its Time In."""
    if not row or not row["time_in"] or not row["time_out"]:
        return False
    t_in, t_out = _hhmm_to_minutes(row["time_in"]), _hhmm_to_minutes(row["time_out"])
    return t_in is not None and t_out is not None and 0 <= t_out - t_in < CLOCK_REPEAT_WINDOW_MINUTES


@app.route("/portal/clock", methods=["GET", "POST"])
@portal_login_required
def portal_clock():
    """Pilot mobile clock-in/out feature - only shown to employees with
    mobile_clockin_enabled='Y'. Requires GPS coordinates within the
    radius of at least one location belonging to the employee's Base
    (see clockin_locations admin page - a Base can have several
    locations, e.g. multiple sites within MY); writes straight into
    today's attendance_daily Time In/Out, same field HR fills in
    manually, with no separate approval step. Every attempt (accepted
    or rejected) is logged to clockin_events for an audit trail."""
    db = get_db()
    emp = current_portal_employee(db)
    if emp["mobile_clockin_enabled"] != "Y":
        return "Mobile clock-in isn't enabled for your account yet.", 403

    # An employee assigned a specific clockin_location_id is restricted to
    # just that one site; otherwise (the default) they're free to clock in
    # at any location under their own Base.
    if emp["clockin_location_id"]:
        locations = db.execute(
            "SELECT * FROM clockin_locations WHERE id=? AND latitude IS NOT NULL AND longitude IS NOT NULL",
            (emp["clockin_location_id"],),
        ).fetchall()
    elif emp["base"]:
        locations = db.execute(
            "SELECT * FROM clockin_locations WHERE base=? AND latitude IS NOT NULL AND longitude IS NOT NULL",
            (emp["base"],),
        ).fetchall()
    else:
        locations = []

    error = None
    event_logged = False
    if request.method == "POST":
        action = request.form.get("action")
        lat_raw = request.form.get("lat")
        lng_raw = request.form.get("lng")
        existing_today = db.execute(
            "SELECT * FROM attendance_daily WHERE emp_id=? AND date=?",
            (emp["emp_id"], datetime.datetime.now(MYT).date().isoformat()),
        ).fetchone()
        if action not in ("in", "out"):
            error = "Invalid request."
        # A repeat tap (double-tap, browser back button, etc.) is rejected
        # rather than silently overwriting the first clock-in/out already
        # on file for today.
        elif action == "in" and existing_today and existing_today["time_in"]:
            error = f"You already clocked in at {existing_today['time_in']} today."
        elif action == "out" and existing_today and existing_today["time_out"] and not _accidental_clock_out(existing_today):
            error = f"You already clocked out at {existing_today['time_out']} today."
        elif action == "out" and not (existing_today and existing_today["time_in"]):
            error = "You haven't clocked in yet today."
        elif action == "out" and _hhmm_to_minutes(existing_today["time_in"]) is not None and (
                datetime.datetime.now(MYT).hour * 60 + datetime.datetime.now(MYT).minute
                - _hhmm_to_minutes(existing_today["time_in"])) < CLOCK_REPEAT_WINDOW_MINUTES:
            # Tapped again right after clocking in - almost certainly a double tap, so keep the
            # Clock In and ignore this one; the real Clock Out can still be done later.
            error = (f"You clocked in at {existing_today['time_in']} just now - this tap was ignored. "
                     "Please clock out when you finish work.")
        elif not lat_raw or not lng_raw:
            error = "Couldn't read your phone's location. Please allow location access and try again."
        elif not locations:
            error = "No clock-in location has been set up for your Base yet - ask HR to configure it."
        else:
            lat, lng = float(lat_raw), float(lng_raw)
            # Accepted if within radius of ANY of this Base's locations -
            # for the rejection message, report distance/radius/label of
            # whichever location is closest.
            nearest = min(locations, key=lambda loc: _haversine_meters(lat, lng, loc["latitude"], loc["longitude"]))
            distance = _haversine_meters(lat, lng, nearest["latitude"], nearest["longitude"])
            accepted = any(
                _haversine_meters(lat, lng, loc["latitude"], loc["longitude"]) <= loc["radius_meters"]
                for loc in locations
            )
            now = datetime.datetime.now(MYT)
            date_str = now.date().isoformat()
            time_str = now.strftime("%H:%M")
            db.execute(
                """INSERT INTO clockin_events (emp_id, event_type, event_at, accepted, latitude, longitude, distance_meters)
                   VALUES (?,?,?,?,?,?,?)""",
                (emp["emp_id"], action, now.isoformat(timespec="seconds"), "Y" if accepted else "N",
                 lat, lng, round(distance, 1)),
            )
            event_logged = True
            if not accepted:
                error = f"You're about {round(distance)}m from {nearest['label'] or 'your nearest work site'} - move closer and try again (allowed: {int(nearest['radius_meters'])}m)."
            elif action == "in":
                db.execute(
                    """INSERT INTO attendance_daily (emp_id, date, day_type, time_in)
                       VALUES (?,?,'WORKED',?)
                       ON CONFLICT(emp_id, date) DO UPDATE SET time_in=excluded.time_in""",
                    (emp["emp_id"], date_str, time_str),
                )
                _sync_daily_to_monthly(db, emp["emp_id"], now.year, now.month)
            else:
                db.execute(
                    """INSERT INTO attendance_daily (emp_id, date, day_type, time_out)
                       VALUES (?,?,'WORKED',?)
                       ON CONFLICT(emp_id, date) DO UPDATE SET time_out=excluded.time_out""",
                    (emp["emp_id"], date_str, time_str),
                )
                _sync_daily_to_monthly(db, emp["emp_id"], now.year, now.month)
            db.commit()
            if accepted:
                return redirect(url_for("portal_clock"))

    if request.method == "POST" and error and not event_logged:
        # Attempts turned away before a location was checked (phone location not read, "already clocked in",
        # tapped twice ...) used to leave no trace, so a missing Clock Out could not be explained later.
        try:
            db.execute("""CREATE TABLE IF NOT EXISTS clockin_failures (
                id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL, event_type TEXT, event_at TEXT NOT NULL,
                reason TEXT, user_agent TEXT)""")
            db.execute("INSERT INTO clockin_failures (emp_id, event_type, event_at, reason, user_agent) VALUES (?,?,?,?,?)",
                       (emp["emp_id"], request.form.get("action"), datetime.datetime.now(MYT).isoformat(timespec="seconds"),
                        error, (request.headers.get("User-Agent") or "")[:200]))
            db.commit()
        except sqlite3.Error:
            pass
    today_str = datetime.datetime.now(MYT).date().isoformat()
    today_row = db.execute(
        "SELECT * FROM attendance_daily WHERE emp_id=? AND date=?", (emp["emp_id"], today_str)
    ).fetchone()
    return render_template("portal_clock.html", emp=emp, locations=locations, today_row=today_row, error=error,
                           accidental_out=_accidental_clock_out(today_row))


@app.route("/portal/clock/location-error", methods=["POST"])
@portal_login_required
def portal_clock_location_error():
    """The phone could not give a location, so nothing was sent to /portal/clock. The page reports it here so
    a missing Clock In/Out can be explained later (see the clockin_failures table)."""
    db = get_db()
    try:
        db.execute("""CREATE TABLE IF NOT EXISTS clockin_failures (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL, event_type TEXT, event_at TEXT NOT NULL,
            reason TEXT, user_agent TEXT)""")
        db.execute("INSERT INTO clockin_failures (emp_id, event_type, event_at, reason, user_agent) VALUES (?,?,?,?,?)",
                   (session["portal_emp_id"], request.form.get("action"),
                    datetime.datetime.now(MYT).isoformat(timespec="seconds"),
                    "Phone location error - " + (request.form.get("reason") or "")[:200],
                    (request.headers.get("User-Agent") or "")[:200]))
        db.commit()
    except sqlite3.Error:
        pass
    return ("", 204)


LEAVE_HALF_DAY_SESSIONS = ("AM", "PM")


def _al_days_available(db, emp_id, year, exclude_request_id=None):
    """Annual Leave days still free to book in `year`: entitlement (prorated for the year, as on the
    Leave Taken Report) + B/F + adjustments, less days already used (attendance_monthly, the same figure
    as the report's AL Used) and less AL days in other still-Pending requests."""
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return None
    prorated, _note = _prorated_al_note(emp, year)
    entitlement = prorated if prorated is not None else (emp["annual_leave_entitlement"] or 0)
    used = db.execute(
        "SELECT COALESCE(SUM(al_days),0) FROM attendance_monthly WHERE emp_id=? AND year=?", (emp_id, year)
    ).fetchone()[0] or 0
    pending = db.execute(
        """SELECT COALESCE(SUM(days),0) FROM leave_requests
           WHERE emp_id=? AND leave_type='Annual Leave' AND status='Pending' AND start_date LIKE ? AND id != ?""",
        (emp_id, f"{year:04d}-%", exclude_request_id or -1),
    ).fetchone()[0] or 0
    return round(entitlement + _al_bf_for_year(emp, year) - used - pending, 2)


def _al_over_balance_message(db, emp_id, start_date, days, exclude_request_id=None):
    """None if the Annual Leave fits within the balance, else a message to show. Staff can't book more AL
    than they have; use Unpaid Leave for the rest (or HR credits days on the AL Adjustment Log)."""
    try:
        year = int(start_date[:4])
    except (TypeError, ValueError):
        return None
    free = _al_days_available(db, emp_id, year, exclude_request_id)
    if free is None or days <= free + 1e-9:
        return None
    return (f"Not enough Annual Leave: this request is {days:g} day(s) but only {max(free, 0):g} day(s) are left "
            f"for {year} (after approved leave and other pending requests). Apply the extra days as Unpaid Leave, "
            "or ask HR if you think your balance is wrong.")


def _validate_and_create_leave_request(db, emp_id, leave_type, start_date, end_date, reason, files, status,
                                        reviewed_by=None, half_day=None):
    """Shared validation + insert for a new leave_requests row - used by
    both the employee's own portal submission (status='Pending') and
    HR keying one in on an employee's behalf (status='Approved' or
    'Pending'). Returns (leave_request_id, None) on success, or
    (None, error_message) if validation failed. Does not commit - the
    caller commits once, alongside whatever else belongs in the same
    request (e.g. syncing an Approved entry onto Attendance)."""
    has_file = len(files) > 0
    if not leave_type or not start_date or not end_date:
        return None, "Leave type, start date, and end date are required."
    if end_date < start_date:
        return None, "End date cannot be before start date."
    half_day = half_day if half_day in LEAVE_HALF_DAY_SESSIONS else None
    if half_day:
        if end_date != start_date:
            return None, "A half-day leave must be a single date (start and end date the same)."
        if leave_type not in LEAVE_TYPE_TO_DAY_TYPE:
            return None, f"Half-day is not available for {leave_type}."
        half_emp = db.execute("SELECT work_pattern, base FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
        if half_emp is not None:
            on_holiday = db.execute(
                "SELECT 1 FROM public_holidays WHERE date=? AND state=?", (start_date, half_emp["base"] or "MY")
            ).fetchone() is not None
            if _default_day_type_for_pattern(
                half_emp["work_pattern"], datetime.date.fromisoformat(start_date).weekday(), is_holiday=on_holiday
            ) != "WORKED":
                return None, "That date is not a normal working day for this employee, so half-day leave doesn't apply."
    if leave_type in LEAVE_DOC_REQUIRED_TYPES and not has_file:
        return None, f"{leave_type} requires a supporting document (e.g. medical certificate) to be uploaded."
    if leave_type in LEAVE_DOC_REQUIRED_TYPES and not reason:
        return None, f"{leave_type} requires the name of the illness/diagnosis to be stated."
    if has_file:
        for f in files:
            original_name = secure_filename(f.filename)
            ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
            if ext not in ALLOWED_DOC_EXTENSIONS:
                return None, "Supporting document(s) must be PDF, Word files, or images (JPG/PNG)."

    if status == "Approved" and _approved_leave_overlaps(db, emp_id, leave_type, start_date, end_date, half_day):
        return None, (
            f"This employee already has an Approved {leave_type} request overlapping these dates - "
            "check the existing one on Leave Requests before adding another for the same days."
        )

    if status == "Approved" and half_day and _half_day_other_type_conflict(db, None, emp_id, leave_type, start_date):
        return None, (
            "Another type of leave is already approved on this date - a half-day can't be combined with it "
            "automatically. Adjust the existing leave first."
        )

    if half_day:
        days = 0.5
    elif leave_type in WORKING_DAY_LEAVE_TYPES:
        working = _leave_working_dates(db, emp_id, start_date, end_date)
        if not working:
            return None, ("Every day in that range is a Rest / Off day or a public holiday for this employee, "
                          "so there is no leave to take. Choose working days.")
        days = float(len(working))                 # Sundays, Rest / Off days and public holidays are not leave days
    else:
        days = (datetime.date.fromisoformat(end_date) - datetime.date.fromisoformat(start_date)).days + 1
    if leave_type == "Annual Leave":
        over = _al_over_balance_message(db, emp_id, start_date, days)
        if over:
            return None, over
    now = datetime.datetime.now().isoformat(timespec="seconds")
    cols = ["emp_id", "leave_type", "start_date", "end_date", "days", "reason", "status", "submitted_at"]
    vals = [emp_id, leave_type, start_date, end_date, days, reason, status, now]
    if status == "Approved":
        cols += ["reviewed_by", "reviewed_at"]
        vals += [reviewed_by, now]
    if half_day:
        # Only named when used, so whole-day requests keep working on a
        # database that hasn't had the half_day column migrated in yet.
        cols.append("half_day")
        vals.append(half_day)
    cur = db.execute(
        f"INSERT INTO leave_requests ({', '.join(cols)}) VALUES ({', '.join('?' * len(cols))})", vals
    )
    leave_request_id = cur.lastrowid
    if has_file:
        emp_dir = os.path.join(UPLOAD_DIR, emp_id)
        os.makedirs(emp_dir, exist_ok=True)
        for f in files:
            original_name = secure_filename(f.filename)
            stored_name = f"{uuid.uuid4().hex}_{original_name}"
            f.save(os.path.join(emp_dir, stored_name))
            db.execute(
                """INSERT INTO leave_request_documents (leave_request_id, original_name, stored_name, uploaded_at)
                   VALUES (?,?,?,?)""",
                (leave_request_id, original_name, stored_name, now),
            )
    return leave_request_id, None


@app.route("/portal/leave", methods=["GET", "POST"])
@portal_login_required
def portal_leave():
    db = get_db()
    emp = current_portal_employee(db)
    error = None
    _normalise_pending_leave_days(db)
    if request.args.get("doc_msg") == "last":
        error = ("A medical leave request must keep at least one document. Upload the correct file first "
                 "(+ Add), then delete the wrong one.")
    if request.method == "POST":
        leave_type = request.form.get("leave_type", "").strip()
        start_date = request.form.get("start_date", "")
        end_date = request.form.get("end_date", "")
        reason = request.form.get("reason", "").strip() or None
        files = [f for f in request.files.getlist("supporting_doc") if f.filename]
        half_day = request.form.get("half_day", "").strip() or None
        if half_day in LEAVE_HALF_DAY_SESSIONS and start_date:
            end_date = start_date  # half-day is always a single date
        leave_request_id, error = _validate_and_create_leave_request(
            db, emp["emp_id"], leave_type, start_date, end_date, reason, files, "Pending", half_day=half_day
        )
        if error is None:
            db.commit()
            return redirect(url_for("portal_leave"))

    my_requests = db.execute(
        """SELECT * FROM leave_requests WHERE emp_id=? ORDER BY start_date DESC, submitted_at DESC""",
        (emp["emp_id"],),
    ).fetchall()
    # The employee's Movement Notices (Unrecorded Leave, Home Leave, Business Trip, Out-Duty, Training)
    # belong in the same record, so everything they were away is in one list. They don't touch the Annual
    # Leave balance and can't be changed from here, so they carry source='trip'.
    leave_rows = [dict(r, source="leave") for r in my_requests]
    trip_docs_all = _business_trip_extra_docs(db)
    unrecorded_used = 0.0
    home_leave_used = 0.0
    for t in db.execute("""SELECT * FROM business_trips WHERE emp_id=?""", (emp["emp_id"],)).fetchall():
        days = len(_trip_dates(db, emp["emp_id"], t["notice_type"], t["start_date"], t["end_date"]))
        _th = t["half_day"] if "half_day" in t.keys() and t["half_day"] in ("AM", "PM") else None
        if _th:
            days = 0.5
        if t["status"] == "Approved" and t["start_date"][:4] == str(datetime.date.today().year):
            if t["notice_type"] == "Unrecorded Leave":
                unrecorded_used += days
            elif t["notice_type"] == "Home Leave (Malaysia)":
                home_leave_used += days
        leave_rows.append({
            "source": "trip", "id": t["id"], "leave_type": t["notice_type"], "start_date": t["start_date"],
            "end_date": t["end_date"], "half_day": ("t" + _th) if _th else None, "days": days, "reason": t["purpose"],
            "status": t["status"], "review_notes": t["review_notes"], "submitted_at": t["submitted_at"],
            "main_doc": t["supporting_doc_original"] if t["supporting_doc_stored"] else None,
            "extra_docs": trip_docs_all.get(t["id"], []),
        })
    leave_rows.sort(key=lambda r: (r["start_date"], r["submitted_at"] or ""), reverse=True)
    my_requests = leave_rows
    documents_by_request = {}
    for doc in db.execute(
        """SELECT lrd.* FROM leave_request_documents lrd
           JOIN leave_requests lr ON lr.id = lrd.leave_request_id
           WHERE lr.emp_id=? ORDER BY lrd.uploaded_at""",
        (emp["emp_id"],),
    ).fetchall():
        documents_by_request.setdefault(doc["leave_request_id"], []).append(doc)

    cur_year = datetime.date.today().year
    year_rows = db.execute(
        "SELECT * FROM attendance_monthly WHERE emp_id=? AND year=?", (emp["emp_id"], cur_year)
    ).fetchall()
    al_used = sum(r["al_days"] or 0 for r in year_rows)
    mc_used = sum(r["mc_days"] or 0 for r in year_rows)
    hl_used = sum(r["hl_days"] or 0 for r in year_rows)
    ul_used = sum(r["ul_days"] or 0 for r in year_rows)
    prorated_al, _al_note = _prorated_al_note(emp, cur_year)
    al_entitlement = prorated_al if prorated_al is not None else (emp["annual_leave_entitlement"] or 0)
    al_balance = round(al_entitlement + _al_bf_for_year(emp, cur_year) - al_used, 2)
    mc_balance = (emp["mc_entitlement"] or 0) - mc_used
    hl_balance = (emp["hospitalisation_leave_entitlement"] or 0) - hl_used
    # What HR has credited/deducted on the AL Adjustment Log (e.g. a replacement day for working a
    # rest day / public holiday), so staff can see where their balance came from.
    try:
        al_adjustments = db.execute(
            "SELECT adj_date, days, reason FROM al_adjustments WHERE emp_id=? ORDER BY adj_date DESC, created_at DESC",
            (emp["emp_id"],),
        ).fetchall()
    except sqlite3.OperationalError:
        al_adjustments = []

    # Latest change/cancellation request per leave request, so the template
    # can show "Change requested" (Pending), the outcome (Rejected, with
    # HR's note - Approved ones simply vanish along with the deleted leave
    # request itself) instead of the button, keyed to whichever request is
    # newest if an employee has tried more than once.
    change_by_leave_id = {}
    try:
        for chg in db.execute(
            """SELECT * FROM leave_change_requests WHERE emp_id=? ORDER BY submitted_at""", (emp["emp_id"],)
        ).fetchall():
            change_by_leave_id[chg["leave_request_id"]] = chg
    except sqlite3.OperationalError:
        pass

    return render_template("portal_leave.html", emp=emp, requests=my_requests, error=error,
                            al_balance=al_balance, mc_balance=mc_balance, hl_balance=hl_balance,
                            al_used=al_used, mc_used=mc_used, ul_used=ul_used, unrecorded_used=unrecorded_used,
                            home_leave_used=home_leave_used, notice_types=SELECTABLE_TRIP_TYPES,
                            change_by_leave_id=change_by_leave_id,
                            documents_by_request=documents_by_request, leave_types=LEAVE_TYPES,
                            al_entitlement=al_entitlement, al_bf=(emp["al_bf_days"] or 0),
                            al_adjustments=al_adjustments, cur_year=cur_year)


@app.route("/portal/leave/<int:request_id>/delete", methods=["POST"])
@portal_login_required
def portal_leave_delete(request_id):
    db = get_db()
    emp = current_portal_employee(db)
    _portal_delete_own_pending(db, "leave_requests", request_id, emp["emp_id"])
    return redirect(url_for("portal_leave"))


@app.route("/portal/leave/<int:request_id>/request-change", methods=["POST"])
@portal_login_required
def portal_leave_request_change(request_id):
    """Lets an employee flag one of their own Approved leave requests for
    HR to review - the self-service alternative to deleting it directly,
    since an Approved request may already be reflected in attendance,
    leave balance, or finalized payroll. Only one still-open (Pending)
    change request per leave request at a time; a Rejected one can be
    tried again with a new message."""
    db = get_db()
    emp = current_portal_employee(db)
    message = (request.form.get("message") or "").strip()
    leave_request = db.execute(
        "SELECT id FROM leave_requests WHERE id=? AND emp_id=? AND status='Approved'",
        (request_id, emp["emp_id"]),
    ).fetchone()
    already_pending = db.execute(
        "SELECT 1 FROM leave_change_requests WHERE leave_request_id=? AND status='Pending'", (request_id,)
    ).fetchone()
    if leave_request is not None and message and not already_pending:
        db.execute(
            """INSERT INTO leave_change_requests (leave_request_id, emp_id, message, submitted_at)
               VALUES (?,?,?,?)""",
            (request_id, emp["emp_id"], message, datetime.datetime.now().isoformat(timespec="seconds")),
        )
        db.commit()
    return redirect(url_for("portal_leave"))


@app.route("/leave-requests/change/<int:change_id>/review", methods=["POST"])
def review_leave_change_request(change_id):
    """HR/approver decision on a staff change/cancellation flag (see
    portal_leave_request_change). Approved = HR agrees the leave request
    should go: deletes it exactly like the admin delete_leave_request
    route does, including reversing it off attendance/attendance_monthly
    if it was Approved (which it always will be here, by construction).
    Rejected = the leave request is left exactly as it was; review_notes
    is shown back to the employee as the reason."""
    decision = request.form.get("decision")
    if decision not in ("Approved", "Rejected"):
        return "Invalid decision", 400
    notes = request.form.get("review_notes") or None
    db = get_db()
    change = db.execute(
        """SELECT cr.*, e.leave_approver_username FROM leave_change_requests cr
           JOIN employees e ON e.emp_id = cr.emp_id WHERE cr.id=?""",
        (change_id,),
    ).fetchone()
    if change is None:
        return "Change request not found", 404
    if session.get("hr_role") == "approver" and change["leave_approver_username"] != session["hr_username"]:
        abort(403)
    hr_user = db.execute("SELECT full_name FROM hr_users WHERE username=?", (session["hr_username"],)).fetchone()
    reviewer = hr_user["full_name"] if hr_user else session["hr_username"]
    db.execute(
        """UPDATE leave_change_requests SET status=?, reviewed_by=?, reviewed_at=?, review_notes=?
           WHERE id=?""",
        (decision, reviewer, datetime.datetime.now().isoformat(timespec="seconds"), notes, change_id),
    )
    if decision == "Approved":
        leave_request = db.execute(
            "SELECT * FROM leave_requests WHERE id=?", (change["leave_request_id"],)
        ).fetchone()
        if leave_request is not None:
            # leave_change_requests.leave_request_id itself references this
            # row (including the one just updated above), so it has to be
            # cleared first or the delete below fails a foreign-key check.
            db.execute("DELETE FROM leave_change_requests WHERE leave_request_id=?", (leave_request["id"],))
            db.execute("DELETE FROM leave_request_documents WHERE leave_request_id=?", (leave_request["id"],))
            db.execute("DELETE FROM leave_requests WHERE id=?", (leave_request["id"],))
            if leave_request["status"] == "Approved":
                _unsync_deleted_leave_request(db, leave_request)
    db.commit()
    return redirect(url_for("leave_requests_admin"))


@app.route("/portal/leave/<int:request_id>/document/add", methods=["POST"])
@portal_login_required
def portal_leave_document_add(request_id):
    """Lets an employee attach further supporting document(s) to a leave
    request they already submitted - e.g. a second page of a medical
    certificate - as long as it's still Pending (once reviewed, the
    record shouldn't keep changing)."""
    db = get_db()
    emp = current_portal_employee(db)
    lr = db.execute(
        "SELECT * FROM leave_requests WHERE id=? AND emp_id=? AND status='Pending'",
        (request_id, emp["emp_id"]),
    ).fetchone()
    if lr is None:
        abort(404)
    files = [f for f in request.files.getlist("supporting_doc") if f.filename]
    if not files:
        return redirect(url_for("portal_leave"))
    for f in files:
        original_name = secure_filename(f.filename)
        ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
        if ext not in ALLOWED_DOC_EXTENSIONS:
            continue
        emp_dir = os.path.join(UPLOAD_DIR, emp["emp_id"])
        os.makedirs(emp_dir, exist_ok=True)
        stored_name = f"{uuid.uuid4().hex}_{original_name}"
        f.save(os.path.join(emp_dir, stored_name))
        db.execute(
            """INSERT INTO leave_request_documents (leave_request_id, original_name, stored_name, uploaded_at)
               VALUES (?,?,?,?)""",
            (request_id, original_name, stored_name, datetime.datetime.now().isoformat(timespec="seconds")),
        )
    db.commit()
    return redirect(url_for("portal_leave"))


@app.route("/portal/leave/document/<int:doc_id>/delete", methods=["POST"])
@portal_login_required
def portal_leave_document_delete(doc_id):
    """Lets an employee remove a wrong attachment from their own leave request - only while it is
    still Pending. A Medical / Hospitalisation request must keep at least one document, so the
    last one can only be replaced (upload the right file first, then delete the wrong one)."""
    db = get_db()
    emp = current_portal_employee(db)
    doc = db.execute(
        """SELECT lrd.*, lr.leave_type FROM leave_request_documents lrd
           JOIN leave_requests lr ON lr.id = lrd.leave_request_id
           WHERE lrd.id=? AND lr.emp_id=? AND lr.status='Pending'""",
        (doc_id, emp["emp_id"]),
    ).fetchone()
    if doc is None:
        abort(404)
    remaining = db.execute("SELECT COUNT(*) AS c FROM leave_request_documents WHERE leave_request_id=?",
                           (doc["leave_request_id"],)).fetchone()["c"]
    if doc["leave_type"] in LEAVE_DOC_REQUIRED_TYPES and remaining <= 1:
        return redirect(url_for("portal_leave", doc_msg="last"))
    db.execute("DELETE FROM leave_request_documents WHERE id=?", (doc_id,))
    db.commit()
    try:
        os.remove(os.path.join(UPLOAD_DIR, emp["emp_id"], doc["stored_name"]))
    except OSError:
        pass
    return redirect(url_for("portal_leave"))


@app.route("/portal/leave/document/<int:doc_id>")
@portal_login_required
def portal_leave_document(doc_id):
    db = get_db()
    emp = current_portal_employee(db)
    doc = db.execute(
        """SELECT lrd.* FROM leave_request_documents lrd
           JOIN leave_requests lr ON lr.id = lrd.leave_request_id
           WHERE lrd.id=? AND lr.emp_id=?""",
        (doc_id, emp["emp_id"]),
    ).fetchone()
    if doc is None:
        abort(404)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, emp["emp_id"]), doc["stored_name"],
        as_attachment=False, download_name=doc["original_name"],
    )


@app.route("/portal/medical-claim", methods=["GET", "POST"])
@portal_login_required
def portal_medical_claim():
    db = get_db()
    emp = current_portal_employee(db)
    error = None
    if request.method == "POST":
        claim_date = request.form.get("claim_date", "")
        amount_raw = request.form.get("amount", "")
        clinic_name = request.form.get("clinic_name", "").strip() or None
        description = request.form.get("description", "").strip() or None
        file = request.files.get("supporting_doc")
        has_file = file is not None and file.filename != ""
        try:
            amount = float(amount_raw)
        except ValueError:
            amount = None
        if not claim_date or amount is None or amount <= 0:
            error = "Date of treatment and a valid claim amount are required."
        elif not has_file:
            error = "Please attach the receipt/invoice for this claim."
        else:
            original_name = secure_filename(file.filename)
            ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
            if ext not in ALLOWED_DOC_EXTENSIONS:
                error = "Receipt must be a PDF, Word file, or an image (JPG/PNG)."
        if error is None:
            emp_dir = os.path.join(UPLOAD_DIR, emp["emp_id"])
            os.makedirs(emp_dir, exist_ok=True)
            stored_name = f"{uuid.uuid4().hex}_{original_name}"
            file.save(os.path.join(emp_dir, stored_name))
            db.execute(
                """INSERT INTO medical_claims (emp_id, claim_date, amount, clinic_name, description, status,
                       submitted_at, supporting_doc_original, supporting_doc_stored)
                   VALUES (?,?,?,?,?,'Pending',?,?,?)""",
                (emp["emp_id"], claim_date, amount, clinic_name, description,
                 datetime.datetime.now().isoformat(timespec="seconds"),
                 original_name, stored_name),
            )
            db.commit()
            return redirect(url_for("portal_medical_claim"))

    my_claims = db.execute(
        """SELECT * FROM medical_claims WHERE emp_id=? ORDER BY submitted_at DESC""",
        (emp["emp_id"],),
    ).fetchall()

    cur_year = datetime.date.today().year
    claimed_this_year = db.execute(
        """SELECT COALESCE(SUM(amount),0) AS total FROM medical_claims
           WHERE emp_id=? AND status='Approved' AND claim_date LIKE ?""",
        (emp["emp_id"], f"{cur_year:04d}-%"),
    ).fetchone()["total"]
    claim_limit, _limit_note = _prorated_medical_claim_limit(emp, cur_year)
    claim_balance = claim_limit - claimed_this_year

    return render_template("portal_medical_claim.html", emp=emp, claims=my_claims, error=error,
                            claimed_this_year=claimed_this_year, claim_balance=claim_balance,
                            claim_limit=claim_limit)


@app.route("/portal/medical-claim/<int:claim_id>/delete", methods=["POST"])
@portal_login_required
def portal_medical_claim_delete(claim_id):
    db = get_db()
    emp = current_portal_employee(db)
    _portal_delete_own_pending(db, "medical_claims", claim_id, emp["emp_id"])
    return redirect(url_for("portal_medical_claim"))


@app.route("/portal/medical-claim/<int:claim_id>/document")
@portal_login_required
def portal_medical_claim_document(claim_id):
    db = get_db()
    emp = current_portal_employee(db)
    mc = db.execute(
        "SELECT * FROM medical_claims WHERE id=? AND emp_id=?", (claim_id, emp["emp_id"])
    ).fetchone()
    if mc is None or not mc["supporting_doc_stored"]:
        abort(404)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, emp["emp_id"]), mc["supporting_doc_stored"],
        as_attachment=False, download_name=mc["supporting_doc_original"],
    )


@app.route("/portal/business-trip/<int:trip_id>/delete", methods=["POST"])
@portal_login_required
def portal_business_trip_delete(trip_id):
    db = get_db()
    emp = current_portal_employee(db)
    _portal_delete_own_pending(db, "business_trips", trip_id, emp["emp_id"])
    return redirect(url_for("portal_business_trip"))


@app.route("/portal/business-trip/<int:trip_id>/document")
@portal_login_required
def portal_business_trip_document(trip_id):
    db = get_db()
    emp = current_portal_employee(db)
    trip = db.execute(
        "SELECT * FROM business_trips WHERE id=? AND emp_id=?", (trip_id, emp["emp_id"])
    ).fetchone()
    if trip is None or not trip["supporting_doc_stored"]:
        abort(404)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, emp["emp_id"]), trip["supporting_doc_stored"],
        as_attachment=False, download_name=trip["supporting_doc_original"],
    )


@app.route("/portal/business-trip/document/<int:doc_id>")
@portal_login_required
def portal_business_trip_extra_document(doc_id):
    db = get_db()
    emp = current_portal_employee(db)
    _ensure_business_trip_documents_table(db)
    doc = db.execute(
        """SELECT btd.* FROM business_trip_documents btd
           JOIN business_trips bt ON bt.id = btd.business_trip_id
           WHERE btd.id=? AND bt.emp_id=?""",
        (doc_id, emp["emp_id"]),
    ).fetchone()
    if doc is None:
        abort(404)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, emp["emp_id"]), doc["stored_name"],
        as_attachment=False, download_name=doc["original_name"],
    )


@app.route("/portal/business-trip/<int:trip_id>/document/add", methods=["POST"])
@portal_login_required
def portal_business_trip_document_add(trip_id):
    """Lets an employee attach further supporting document(s) to their own
    Movement Notice after submitting it - same rule as
    portal_leave_document_add: only while it's still Pending."""
    db = get_db()
    emp = current_portal_employee(db)
    trip = db.execute(
        "SELECT * FROM business_trips WHERE id=? AND emp_id=? AND status='Pending'",
        (trip_id, emp["emp_id"]),
    ).fetchone()
    if trip is None:
        abort(404)
    files = [f for f in request.files.getlist("supporting_doc") if f.filename]
    if files:
        _ensure_business_trip_documents_table(db)
    for f in files:
        original_name = secure_filename(f.filename)
        ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
        if ext not in ALLOWED_DOC_EXTENSIONS:
            continue
        emp_dir = os.path.join(UPLOAD_DIR, emp["emp_id"])
        os.makedirs(emp_dir, exist_ok=True)
        stored_name = f"{uuid.uuid4().hex}_{original_name}"
        f.save(os.path.join(emp_dir, stored_name))
        db.execute(
            """INSERT INTO business_trip_documents (business_trip_id, original_name, stored_name, uploaded_at)
               VALUES (?,?,?,?)""",
            (trip_id, original_name, stored_name, datetime.datetime.now().isoformat(timespec="seconds")),
        )
    db.commit()
    return redirect(url_for("portal_business_trip"))


TRIP_HALF_DAY_TYPES = ("Training", "Business Trip", "Out-Duty")   # the paid-leave notice types stay whole days


def _ensure_trip_half_day(db):
    """business_trips.half_day ('AM' / 'PM') for a half-day Movement Notice - added on first use, so the
    live database needs no separate migration step."""
    try:
        cols = [r[1] for r in db.execute("PRAGMA table_info(business_trips)").fetchall()]
        if cols:
            for col, kind in (("half_day", "TEXT"), ("course_title", "TEXT"), ("training_hours", "REAL")):
                if col not in cols:
                    db.execute(f"ALTER TABLE business_trips ADD COLUMN {col} {kind}")
            db.commit()
    except sqlite3.OperationalError:
        pass


def _trip_half_day(notice_type, form_value):
    """'AM' / 'PM' when HR/staff chose a half day on a notice type that allows it, else None."""
    return form_value if (form_value in ("AM", "PM") and notice_type in TRIP_HALF_DAY_TYPES) else None


def _training_purpose(notice_type, course_title, purpose):
    """A Training notice must name the course: it is kept at the front of Purpose ("Course: <title>"), so it
    shows everywhere Purpose does (Staff Portal list, Leave Requests, Business Trips, PDFs).
    Returns (purpose, error)."""
    course_title = (course_title or "").strip()
    if notice_type != "Training":
        return purpose, None
    if not course_title:
        return purpose, "Please enter the title of the course for a Training notice."
    text = "Course: " + course_title
    return (text + " - " + purpose if purpose else text), None


@app.route("/portal/business-trip", methods=["GET", "POST"])
@portal_login_required
def portal_business_trip():
    db = get_db()
    _ensure_trip_half_day(db)
    emp = current_portal_employee(db)
    error = None
    if request.method == "POST":
        notice_type = request.form.get("notice_type") or "Business Trip"
        if notice_type not in SELECTABLE_TRIP_TYPES:
            notice_type = "Business Trip"
        destination = request.form.get("destination", "").strip()
        start_date = request.form.get("start_date", "")
        end_date = request.form.get("end_date", "")
        half_day = _trip_half_day(notice_type, request.form.get("half_day"))
        if half_day and start_date:
            end_date = start_date   # a half day is a single date
        purpose = request.form.get("purpose", "").strip() or None
        purpose, course_error = _training_purpose(notice_type, request.form.get("course_title"), purpose)
        course_title = ((request.form.get("course_title") or "").strip()[:200] or None) if notice_type == "Training" else None
        training_hours, hours_error = _parse_hours(request.form.get("training_hours")) if notice_type == "Training" else (None, None)
        course_error = course_error or hours_error
        files = [f for f in request.files.getlist("supporting_doc") if f.filename]
        has_file = bool(files)
        original_name = stored_name = None
        if course_error:
            error = course_error
        elif not destination or not start_date or not end_date:
            error = "Destination, start date, and end date are required."
        elif end_date < start_date:
            error = "End date cannot be before start date."
        elif notice_type in DOC_REQUIRED_NOTICE_TYPES and not has_file:
            error = f"Please attach a supporting document for {notice_type}."
        elif has_file:
            for f in files:
                name = secure_filename(f.filename)
                ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
                if ext not in ALLOWED_DOC_EXTENSIONS:
                    error = "Supporting document must be a PDF, Word file, or an image (JPG/PNG)."
                    break
        if error is None:
            # First file is the notice's main document (business_trips columns);
            # any further ones go to business_trip_documents.
            saved = []
            if has_file:
                emp_dir = os.path.join(UPLOAD_DIR, emp["emp_id"])
                os.makedirs(emp_dir, exist_ok=True)
                for f in files:
                    name = secure_filename(f.filename)
                    stored = f"{uuid.uuid4().hex}_{name}"
                    f.save(os.path.join(emp_dir, stored))
                    saved.append((name, stored))
                original_name, stored_name = saved[0]
            cur = db.execute(
                """INSERT INTO business_trips (
                       emp_id, notice_type, destination, start_date, end_date, purpose,
                       supporting_doc_original, supporting_doc_stored, status, submitted_at, half_day,
                       course_title, training_hours
                   ) VALUES (?,?,?,?,?,?,?,?,'Pending',?,?,?,?)""",
                (emp["emp_id"], notice_type, destination, start_date, end_date, purpose,
                 original_name, stored_name,
                 datetime.datetime.now().isoformat(timespec="seconds"), half_day, course_title, training_hours),
            )
            if len(saved) > 1:
                _ensure_business_trip_documents_table(db)
                for name, stored in saved[1:]:
                    db.execute(
                        """INSERT INTO business_trip_documents (business_trip_id, original_name, stored_name, uploaded_at)
                           VALUES (?,?,?,?)""",
                        (cur.lastrowid, name, stored, datetime.datetime.now().isoformat(timespec="seconds")),
                    )
            db.commit()
            return redirect(url_for("portal_business_trip"))

    my_trips = db.execute(
        "SELECT * FROM business_trips WHERE emp_id=? ORDER BY submitted_at DESC", (emp["emp_id"],)
    ).fetchall()
    return render_template("portal_business_trip.html", emp=emp, trips=my_trips, error=error,
                            form=(request.form.to_dict() if request.method == "POST" else {}),
                            notice_types=SELECTABLE_TRIP_TYPES, trip_docs=_business_trip_extra_docs(db))


@app.route("/portal/ot-claim", methods=["GET", "POST"])
@portal_login_required
def portal_ot_claim():
    db = get_db()
    emp = current_portal_employee(db)
    error = None
    if request.method == "POST":
        claim_date = request.form.get("claim_date", "")
        time_in = request.form.get("time_in") or None
        time_out = request.form.get("time_out") or None
        ot_before_start = request.form.get("ot_before_start") or None
        ot_before_end = request.form.get("ot_before_end") or None
        ot_start = request.form.get("ot_start") or None
        ot_end = request.form.get("ot_end") or None
        ot_1_5, ot_2_0, ot_3_0 = _ot_claim_hours_from_form(db, request.form, claim_date, emp["base"])
        reason = request.form.get("reason", "").strip() or None
        if not claim_date:
            error = "Date is required."
        elif ot_1_5 <= 0 and ot_2_0 <= 0 and ot_3_0 <= 0:
            error = "Enter at least one OT hours amount (or fill in an OT time window)."
        elif not reason:
            error = "Reason is required."
        else:
            db.execute(
                """INSERT INTO ot_claims (emp_id, claim_date, time_in, time_out,
                       ot_before_start, ot_before_end, ot_start, ot_end,
                       ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, reason, status, submitted_by, submitted_at)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,'Pending','Employee',?)""",
                (emp["emp_id"], claim_date, time_in, time_out, ot_before_start, ot_before_end, ot_start, ot_end,
                 ot_1_5, ot_2_0, ot_3_0, reason,
                 datetime.datetime.now().isoformat(timespec="seconds")),
            )
            db.commit()
            return redirect(url_for("portal_ot_claim"))
    my_claims = db.execute(
        "SELECT * FROM ot_claims WHERE emp_id=? ORDER BY submitted_at DESC", (emp["emp_id"],)
    ).fetchall()
    holiday_dates = [r["date"] for r in db.execute(
        "SELECT date FROM public_holidays WHERE state=?", (emp["base"] or "MY",)
    ).fetchall()]
    schedule = [list(s) for s in _load_schedule_history(db, emp["emp_id"]).get(emp["emp_id"], [])]
    return render_template("portal_ot_claim.html", emp=emp, claims=my_claims, error=error,
                            holiday_dates=holiday_dates, schedule=schedule)


@app.route("/portal/ot-claim/<int:claim_id>/delete", methods=["POST"])
@portal_login_required
def portal_ot_claim_delete(claim_id):
    db = get_db()
    emp = current_portal_employee(db)
    _portal_delete_own_pending(db, "ot_claims", claim_id, emp["emp_id"])
    return redirect(url_for("portal_ot_claim"))


@app.route("/portal/photo")
@portal_login_required
def portal_photo():
    """Serves the logged-in employee's own photo. Always resolves the
    employee from the portal session (never a URL-supplied emp_id), so an
    employee can only ever fetch their own photo, not anyone else's."""
    db = get_db()
    emp = current_portal_employee(db)
    if not emp["photo_path"]:
        abort(404)
    return send_from_directory(os.path.join(UPLOAD_DIR, emp["emp_id"]), emp["photo_path"])


@app.route("/portal/photo/upload", methods=["POST"])
@portal_login_required
def portal_photo_upload():
    """Lets an employee upload their own profile photo from the Staff
    Portal. Same storage/validation as the HR-side upload_photo route, but
    always targets the logged-in employee's own record."""
    db = get_db()
    emp = current_portal_employee(db)
    file = request.files.get("photo")
    if file is None or file.filename == "":
        return redirect(url_for("portal_profile"))

    original_name = secure_filename(file.filename)
    ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
    if ext not in ALLOWED_PHOTO_EXTENSIONS:
        return "File type not allowed. Use JPG or PNG.", 400

    emp_dir = os.path.join(UPLOAD_DIR, emp["emp_id"])
    os.makedirs(emp_dir, exist_ok=True)
    if emp["photo_path"]:
        old_path = os.path.join(emp_dir, emp["photo_path"])
        if os.path.exists(old_path):
            os.remove(old_path)

    stored_name = f"photo_{uuid.uuid4().hex}.{ext}"
    file.save(os.path.join(emp_dir, stored_name))
    db.execute("UPDATE employees SET photo_path=? WHERE emp_id=?", (stored_name, emp["emp_id"]))
    db.commit()
    return redirect(url_for("portal_profile"))


@app.route("/portal/ic-upload", methods=["POST"])
@portal_login_required
def portal_ic_upload():
    """Lets an employee submit a photo/scan of their IC or passport from
    the Staff Portal, stored the same way as an HR-uploaded document
    (employee_documents, doc_type='IC / Passport Copy') so it shows up in
    Employee Edit's Documents section too. Always targets the logged-in
    employee's own record, never a URL-supplied emp_id."""
    db = get_db()
    emp = current_portal_employee(db)
    file = request.files.get("file")
    if file is None or file.filename == "":
        return redirect(url_for("portal_profile"))

    original_name = secure_filename(file.filename)
    ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
    if ext not in ALLOWED_DOC_EXTENSIONS:
        return "File type not allowed. Use PDF, Word, or an image (JPG/PNG).", 400

    emp_dir = os.path.join(UPLOAD_DIR, emp["emp_id"])
    os.makedirs(emp_dir, exist_ok=True)
    stored_name = f"{uuid.uuid4().hex}_{original_name}"
    file.save(os.path.join(emp_dir, stored_name))

    db.execute(
        """INSERT INTO employee_documents (emp_id, doc_type, original_name, stored_name, notes, uploaded_at)
           VALUES (?,?,?,?,?,?)""",
        (emp["emp_id"], "IC / Passport Copy", original_name, stored_name, None,
         datetime.datetime.now().isoformat(timespec="seconds")),
    )
    db.commit()
    return redirect(url_for("portal_profile", ic_uploaded=1))


@app.route("/portal/documents/<int:doc_id>/download")
@portal_login_required
def portal_document_download(doc_id):
    db = get_db()
    emp = current_portal_employee(db)
    doc = db.execute(
        "SELECT * FROM employee_documents WHERE id=? AND emp_id=?", (doc_id, emp["emp_id"]),
    ).fetchone()
    if doc is None:
        abort(404)
    return send_from_directory(os.path.join(UPLOAD_DIR, emp["emp_id"]), doc["stored_name"])


PROFILE_FIELD_LABELS = {
    "phone_number": "Phone Number", "hp_no": "HP No.", "email": "Email Address",
    "address": "Address", "marital_status": "Marital Status", "religion": "Religion",
    "emergency_contact_1_name": "Contact 1 - Name", "emergency_contact_1_phone": "Contact 1 - Phone",
    "emergency_contact_1_relationship": "Contact 1 - Relationship",
    "emergency_contact_2_name": "Contact 2 - Name", "emergency_contact_2_phone": "Contact 2 - Phone",
    "emergency_contact_2_relationship": "Contact 2 - Relationship",
    "portal_password_hash": "Password",
}


@app.route("/portal/profile", methods=["GET", "POST"])
@portal_login_required
def portal_profile():
    db = get_db()
    emp = current_portal_employee(db)
    saved = False
    if request.method == "POST":
        fields = {
            "phone_number": request.form.get("phone_number") or None,
            "hp_no": request.form.get("hp_no") or None,
            "email": request.form.get("email") or None,
            "address": request.form.get("address") or None,
            "marital_status": request.form.get("marital_status") or None,
            "religion": request.form.get("religion") or None,
            "emergency_contact_1_name": request.form.get("emergency_contact_1_name") or None,
            "emergency_contact_1_phone": request.form.get("emergency_contact_1_phone") or None,
            "emergency_contact_1_relationship": request.form.get("emergency_contact_1_relationship") or None,
            "emergency_contact_2_name": request.form.get("emergency_contact_2_name") or None,
            "emergency_contact_2_phone": request.form.get("emergency_contact_2_phone") or None,
            "emergency_contact_2_relationship": request.form.get("emergency_contact_2_relationship") or None,
        }
        new_password = request.form.get("new_password", "").strip()
        if new_password:
            fields["portal_password_hash"] = generate_password_hash(new_password)
        # Diff against the pre-save record so the Alerts page can show HR
        # exactly what changed, not just that something did. Password is
        # tracked as changed/not-changed only - never the actual value.
        changes = []
        for col, new_val in fields.items():
            old_val = emp[col]
            if col == "portal_password_hash":
                changes.append({"field": PROFILE_FIELD_LABELS[col], "old": "(previous password)", "new": "(new password set)"})
                continue
            if (old_val or None) != (new_val or None):
                changes.append({"field": PROFILE_FIELD_LABELS[col], "old": old_val or "-", "new": new_val or "-"})
        set_clause = ",".join(f"{col}=?" for col in fields)
        db.execute(
            f"UPDATE employees SET {set_clause} WHERE emp_id=?",
            list(fields.values()) + [emp["emp_id"]],
        )
        if changes:
            db.execute(
                "INSERT INTO profile_update_log (emp_id, updated_at, changes) VALUES (?,?,?)",
                (emp["emp_id"], datetime.datetime.now().isoformat(timespec="seconds"), json.dumps(changes)),
            )
        db.commit()
        emp = current_portal_employee(db)
        saved = True
    ic_documents = db.execute(
        """SELECT * FROM employee_documents WHERE emp_id=? AND doc_type='IC / Passport Copy'
           ORDER BY uploaded_at DESC""",
        (emp["emp_id"],),
    ).fetchall()
    return render_template("portal_profile.html", emp=emp, saved=saved, ic_documents=ic_documents,
                            religion_options=RELIGION_OPTIONS)


# ---------------- HR: Leave Taken Report ----------------

def _prorate_by_days(e, year, full):
    """Malaysian practice (EA1955) is to prorate a calendar-year entitlement
    (Annual Leave, medical claim limit, etc.) by days of service in that
    year - both for someone who resigned partway through the year, and for
    someone who joined partway through the year (whether they're still
    active or have since resigned). Prorated by calendar days (not
    completed months) so someone employed the whole year - e.g. joined 1
    Jan, still active - always comes out to the full amount. `full` is the
    already-resolved full-year amount to prorate. Returns
    (prorated_amount, note), or (None, note) if there isn't enough data on
    file (Date Joined / Last Working Day) to prorate reliably - in that
    case we refuse to guess rather than show a made-up number. Returns
    (None, None) if the person was employed for the whole of `year`, so no
    proration is needed at all.
    """
    dj = e["date_joined"]
    lwd = e["last_working_day"]
    joined_this_year = bool(dj) and dj.startswith(str(year))
    resigned_this_year = bool(lwd) and lwd.startswith(str(year))

    if not joined_this_year and not resigned_this_year:
        resignation_date = e["resignation_date"]
        if not lwd and resignation_date and resignation_date.startswith(str(year)):
            return None, "resignation on file ({}) but no Last Working Day - can't prorate".format(resignation_date)
        return None, None  # employed for the whole year - no proration needed
    if resigned_this_year and not dj:
        return None, "resigned {} - missing Date Joined, can't prorate".format(lwd)

    start_of_year = datetime.date(year, 1, 1)
    end_of_year = datetime.date(year, 12, 31)
    start = max(datetime.date.fromisoformat(dj), start_of_year) if dj else start_of_year
    end = datetime.date.fromisoformat(lwd) if resigned_this_year else end_of_year
    days_employed = max((end - start).days + 1, 0)
    days_in_year = (end_of_year - start_of_year).days + 1  # 365 or 366
    prorated = round((full or 0) * days_employed / days_in_year, 2)
    if resigned_this_year:
        note = "resigned {} - prorated for {} of {} days in {}".format(lwd, days_employed, days_in_year, year)
    else:
        note = "joined {} - prorated for {} of {} days in {}".format(dj, days_employed, days_in_year, year)
    return prorated, note


def _prorated_al_note(e, year):
    return _prorate_by_days(e, year, e["annual_leave_entitlement"])


def _al_bf_for_year(e, year):
    """Extra AL for the year currently in progress, from two separate
    sources that both only apply to the current calendar year (never to
    past or future years' balances): al_bf_days, keyed in once/year as
    days carried over from last year, and al_adjustment_days, the running
    total behind the AL Adjustment Log (dated entries like a replacement
    day for working a rest day/public holiday - see add_al_adjustment).
    Kept as one combined helper (rather than splitting call sites) so
    every balance calculation in the app picks up both automatically."""
    if year != datetime.date.today().year:
        return 0
    try:
        bf = e["al_bf_days"] or 0
    except (IndexError, KeyError):
        bf = 0
    try:
        adj = e["al_adjustment_days"] or 0
    except (IndexError, KeyError):
        adj = 0
    return bf + adj


def _prorated_medical_claim_limit(e, year):
    """Same day-based proration as Annual Leave, applied to the RM/year
    medical claim limit."""
    prorated, note = _prorate_by_days(e, year, e["medical_claim_limit"])
    return prorated if prorated is not None else (e["medical_claim_limit"] or 0), note


def _al_entitlement_as_at(e, year, month):
    """Annual Leave entitlement earned from 1 Jan (or Date Joined, if later) up to the
    END of `month` (or Last Working Day, if earlier), by calendar days:
    full-year entitlement x days / days-in-year. month=12 gives exactly what the
    full-year proration gives. Returns (amount, note)."""
    full = e["annual_leave_entitlement"] or 0
    if month >= 12:
        p, note = _prorated_al_note(e, year)
        return (full if p is None else p), note
    start_of_year = datetime.date(year, 1, 1)
    days_in_year = (datetime.date(year, 12, 31) - start_of_year).days + 1
    cutoff = datetime.date(year, month, calendar.monthrange(year, month)[1])
    dj, lwd = e["date_joined"], e["last_working_day"]
    start = start_of_year
    if dj and dj.startswith(str(year)):
        start = max(datetime.date.fromisoformat(dj), start_of_year)
    end = cutoff
    if lwd and lwd.startswith(str(year)):
        end = min(end, datetime.date.fromisoformat(lwd))
    days = max((end - start).days + 1, 0)
    note = None
    if start != start_of_year or end != cutoff:
        note = "counted {} to {} ({} of {} days)".format(start.strftime("%d %b"), end.strftime("%d %b"), days, days_in_year)
    return round(full * days / days_in_year, 2), note


# code -> (label, key of the "used" figure in the report rows, attendance_monthly column)
LEAVE_REPORT_TYPES = {
    "AL": ("Annual Leave", "al_used", "al_days"),
    "MC": ("Medical Leave (MC)", "mc_used", "mc_days"),
    "HL": ("Hospitalisation Leave", "hl_used", "hl_days"),
    "UL": ("Unpaid Leave", "ul_used", "ul_days"),
    "OTHER": ("Other Paid Leave", "other_used", "other_paid_leave"),
}


def _leave_report_data(db, args):
    """Everything the Leave Taken Report page, its PDF and its Excel file show.
    Filters: emp_id, base, dept, leave (one or more type codes, e.g. leave=AL&leave=MC; none = all types),
    all=1 (also list staff who took none of the ticked types; by default only staff who have some are listed). month = entitlement / leave counted to end of this month."""
    year = args.get("year", type=int) or datetime.date.today().year
    as_at = args.get("month", type=int) or 12
    if as_at < 1 or as_at > 12:
        as_at = 12
    all_emps = db.execute(
        """SELECT emp_id, full_name, base, department, date_joined, last_working_day, resignation_date,
                  annual_leave_entitlement, al_bf_days, al_adjustment_days, mc_entitlement
           FROM employees
           WHERE status != 'Inactive'
           ORDER BY emp_id""",
    ).fetchall()  # Inactive (resigned/left) staff are not listed - HR's choice
    ticked = {(x or "").strip().upper() for x in args.getlist("leave")}
    types = [c for c in LEAVE_REPORT_TYPES if c in ticked]          # in the usual order
    flt = {"emp_id": (args.get("emp_id") or "").strip(), "base": (args.get("base") or "").strip(),
           "dept": (args.get("dept") or "").strip(), "types": types, "all_staff": args.get("all") == "1"}
    emps = [e for e in all_emps
            if (not flt["emp_id"] or e["emp_id"] == flt["emp_id"])
            and (not flt["base"] or (e["base"] or "") == flt["base"])
            and (not flt["dept"] or (e["department"] or "") == flt["dept"])]

    rows = []
    for e in emps:
        totals = db.execute(
            """SELECT COALESCE(SUM(al_days),0) AS al, COALESCE(SUM(mc_days),0) AS mc,
                      COALESCE(SUM(hl_days),0) AS hl, COALESCE(SUM(ul_days),0) AS ul,
                      COALESCE(SUM(other_paid_leave),0) AS other
               FROM attendance_monthly WHERE emp_id=? AND year=? AND month<=?""",
            (e["emp_id"], year, as_at),
        ).fetchone()
        mc_entitlement = e["mc_entitlement"] or 0
        al_entitlement, al_note = _al_entitlement_as_at(e, year, as_at)
        al_bf = _al_bf_for_year(e, year)  # B/F + Adj together - used for the totals
        # Shown separately: true carry-over from last year vs. dated adjustments
        # (replacement days etc.), only for the current year like _al_bf_for_year.
        if year == datetime.date.today().year:
            bf_only, adj_only = (e["al_bf_days"] or 0), (e["al_adjustment_days"] or 0)
        else:
            bf_only = adj_only = 0
        al_total_available = al_entitlement + al_bf
        rows.append({
            "emp_id": e["emp_id"], "full_name": e["full_name"], "department": e["department"], "base": e["base"],
            "al_entitlement": round(al_entitlement, 2), "al_bf": round(bf_only, 2), "al_adj": round(adj_only, 2),
            "al_total_available": round(al_total_available, 2),
            "al_used": round(totals["al"], 2),
            "al_balance": round(al_total_available - totals["al"], 2), "al_note": al_note,
            "mc_entitlement": round(mc_entitlement, 2), "mc_used": round(totals["mc"], 2),
            "mc_balance": round(mc_entitlement - totals["mc"], 2),
            "hl_used": round(totals["hl"], 2), "ul_used": round(totals["ul"], 2),
            "other_used": round(totals["other"], 2),
        })
    if types and not flt["all_staff"]:   # ticked leave type(s): list only the staff who have some of it
        rows = [r for r in rows if any(r[LEAVE_REPORT_TYPES[c][1]] > 0 for c in types)]

    # Leave taken month by month (Jan-Dec), one table per ticked type (Annual Leave if nothing is ticked).
    month_types = types or ["AL"]
    for code in month_types:
        by_month = {}
        for m in db.execute(
            "SELECT emp_id, month, COALESCE(SUM(%s),0) AS d FROM attendance_monthly WHERE year=? GROUP BY emp_id, month"
            % LEAVE_REPORT_TYPES[code][2], (year,)).fetchall():
            by_month.setdefault(m["emp_id"], {})[m["month"]] = m["d"]
        for r in rows:
            mm = by_month.get(r["emp_id"], {})
            r.setdefault("months", {})[code] = [round(mm.get(i, 0), 2) for i in range(1, 13)]
            r.setdefault("months_used", {})[code] = round(sum(r["months"][code][:as_at]), 2)
    month_totals = {code: [round(sum(r["months"][code][i] for r in rows), 2) for i in range(12)] for code in month_types}

    years = db.execute("SELECT DISTINCT year FROM attendance_monthly ORDER BY year DESC").fetchall() or [{"year": year}]
    return {"rows": rows, "year": year, "years": years, "as_at": as_at, "flt": flt, "month_types": month_types,
            "month_totals": month_totals, "month_labels": MONTH_NAMES[1:], "leave_types": LEAVE_REPORT_TYPES,
            "emp_choices": all_emps,
            "bases": sorted({e["base"] for e in all_emps if e["base"]}),
            "depts": sorted({e["department"] for e in all_emps if e["department"]})}


def _leave_main_columns(types):
    """(header, row key) for the main table - only the ticked leave types (all when none ticked)."""
    cols = [("Emp ID", "emp_id"), ("Name", "full_name"), ("Base", "base"), ("Department", "department")]
    if not types or "AL" in types:
        cols += [("AL Entitlement", "al_entitlement"), ("AL B/F", "al_bf"), ("AL Adj", "al_adj"),
                 ("AL Total Available", "al_total_available"), ("AL Used", "al_used"), ("AL Balance", "al_balance")]
    if not types or "MC" in types:
        cols += [("MC Entitlement", "mc_entitlement"), ("MC Used", "mc_used"), ("MC Balance", "mc_balance")]
    if not types or "HL" in types:
        cols += [("Hospitalisation Used", "hl_used")]
    if not types or "UL" in types:
        cols += [("Unpaid Leave", "ul_used")]
    if not types or "OTHER" in types:
        cols += [("Other Paid Leave", "other_used")]
    return cols


def _leave_report_title(d):
    f = d["flt"]
    bits = []
    if f["emp_id"]:
        bits.append("Employee " + f["emp_id"])
    if f["base"]:
        bits.append("Base " + f["base"])
    if f["dept"]:
        bits.append(f["dept"])
    if f["types"]:
        bits.append(", ".join(LEAVE_REPORT_TYPES[c][0] for c in f["types"]))
    title = f"Leave Taken Report - {d['year']}"
    if d["as_at"] < 12:
        title += f" (counted to end of {d['month_labels'][d['as_at'] - 1]})"
    return title, ", ".join(bits)


@app.route("/leave-report")
def leave_report():
    d = _leave_report_data(get_db(), request.args)
    return render_template("leave_report.html", **d)


def _leave_file_name(d, ext):
    name = f"Leave_Taken_{d['year']}"
    for part in (d["flt"]["emp_id"], d["flt"]["base"], d["flt"]["dept"], *d["flt"]["types"]):
        if part:
            name += "_" + "".join(ch for ch in part if ch.isalnum())
    return name + "." + ext


@app.route("/leave-report/pdf")
def leave_report_pdf():
    d = _leave_report_data(get_db(), request.args)
    title_text, filt_text = _leave_report_title(d)
    styles = getSampleStyleSheet()
    small = ParagraphStyle("lrsm", parent=styles["Normal"], fontSize=7.5, leading=9)
    title = ParagraphStyle("lrtt", parent=styles["Title"], fontSize=15, spaceAfter=2, alignment=0)
    sub = ParagraphStyle("lrsb", parent=styles["Normal"], fontSize=11, leading=14)
    h2 = ParagraphStyle("lrh2", parent=styles["Normal"], fontSize=11, leading=14, fontName="Helvetica-Bold", spaceBefore=10, spaceAfter=4)

    def style_table(t, ncols_text, last_total=False):
        st = [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
              ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 7.5),
              ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (ncols_text, 0), (-1, -1), "RIGHT"),
              ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#BFBFBF")),
              ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]
        if last_total:
            st += [("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"), ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F1F5F9"))]
        t.setStyle(TableStyle(st))
        return t

    def num(v):
        return f"{v:g}"

    cols = _leave_main_columns(d["flt"]["types"])
    data = [[h for h, _ in cols]]
    for r in d["rows"]:
        line = []
        for h, k in cols:
            v = r[k]
            if k == "full_name":
                line.append(Paragraph(xml_escape(v or ""), small))
            elif k in ("emp_id", "base", "department"):
                line.append(v or "-")
            else:
                line.append(num(v))
        data.append(line)
    if len(data) == 1:
        data.append(["No employees match."] + [""] * (len(cols) - 1))
    usable = 29.7 * cm - 3 * cm
    widths = [1.5 * cm, 5.2 * cm, 1.2 * cm, 2.6 * cm]
    rest = (usable - sum(widths)) / max(len(cols) - 4, 1)
    widths += [rest] * (len(cols) - 4)
    t1 = style_table(Table(data, colWidths=widths, repeatRows=1), 4)
    # a negative balance shows in red
    for ri, r in enumerate(d["rows"], start=1):
        for ci, (h, k) in enumerate(cols):
            if k in ("al_balance", "mc_balance") and r[k] < 0:
                t1.setStyle(TableStyle([("TEXTCOLOR", (ci, ri), (ci, ri), colors.HexColor("#B91C1C"))]))
    story = [Paragraph("TIANMA PRECISION SDN BHD", title), Paragraph(f"<b>{xml_escape(title_text)}</b>", sub)]
    if filt_text:
        story.append(Paragraph("Filter: " + xml_escape(filt_text), small))
    story += [Paragraph(f"Printed {datetime.date.today().strftime('%d %B %Y')} - {len(d['rows'])} employees", small), Spacer(1, 6), t1]

    for code in d["month_types"]:
        label = LEAVE_REPORT_TYPES[code][0]
        mh = [m[:3] for m in d["month_labels"][:d["as_at"]]]
        mdata = [["Emp ID", "Name"] + mh + [code + " Used"]]
        for r in d["rows"]:
            mdata.append([r["emp_id"], Paragraph(xml_escape(r["full_name"] or ""), small)]
                         + [num(v) if v else "-" for v in r["months"][code][:d["as_at"]]] + [num(r["months_used"][code])])
        mdata.append(["Total", ""] + [num(v) if v else "-" for v in d["month_totals"][code][:d["as_at"]]]
                     + [num(round(sum(r["months_used"][code] for r in d["rows"]), 2))])
        mw = [1.5 * cm, 5.2 * cm]
        mrest = (usable - sum(mw)) / (len(mdata[0]) - 2)
        story += [Paragraph(f"{xml_escape(label)} taken by month - {d['year']}", h2),
                  style_table(Table(mdata, colWidths=mw + [mrest] * (len(mdata[0]) - 2), repeatRows=1), 2, last_total=True)]

    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=1.2 * cm,
                      bottomMargin=1.2 * cm, title=title_text).build(story)
    buf.seek(0)
    return Response(buf.getvalue(), mimetype="application/pdf",
                    headers={"Content-Disposition": f"inline; filename={_leave_file_name(d, 'pdf')}"})


@app.route("/leave-report/export.xlsx")
def leave_report_xlsx():
    d = _leave_report_data(get_db(), request.args)
    title_text, filt_text = _leave_report_title(d)
    wb = openpyxl.Workbook()
    hfont, hfill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1D4ED8")

    def sheet(ws, headings, lines, total=None):
        ws.cell(row=1, column=1, value="TIANMA PRECISION SDN BHD").font = Font(bold=True, size=14)
        ws.cell(row=2, column=1, value=title_text + (" - " + filt_text if filt_text else "")).font = Font(bold=True)
        for ci, h in enumerate(headings, start=1):
            c = ws.cell(row=4, column=ci, value=h)
            c.font, c.fill = hfont, hfill
        for ri, line in enumerate(lines, start=5):
            for ci, v in enumerate(line, start=1):
                ws.cell(row=ri, column=ci, value=v)
        if total:
            ri = 5 + len(lines)
            for ci, v in enumerate(total, start=1):
                ws.cell(row=ri, column=ci, value=v).font = Font(bold=True)
        ws.freeze_panes = "C5"
        ws.column_dimensions["A"].width = 9
        ws.column_dimensions["B"].width = 38
        for ci in range(3, len(headings) + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = 13

    cols = _leave_main_columns(d["flt"]["types"])
    ws = wb.active
    ws.title = "Leave Taken"
    sheet(ws, [h for h, _ in cols], [[r[k] for _, k in cols] for r in d["rows"]])
    for code in d["month_types"]:
        w = wb.create_sheet(LEAVE_REPORT_TYPES[code][0][:28] + " by month")
        mh = [m[:3] for m in d["month_labels"][:d["as_at"]]]
        lines = [[r["emp_id"], r["full_name"]] + r["months"][code][:d["as_at"]] + [r["months_used"][code]] for r in d["rows"]]
        total = ["Total", ""] + d["month_totals"][code][:d["as_at"]] + [round(sum(r["months_used"][code] for r in d["rows"]), 2)]
        sheet(w, ["Emp ID", "Name"] + mh + [code + " Used"], lines, total)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return Response(buf.getvalue(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename={_leave_file_name(d, 'xlsx')}"})


# ---------------- EA Form (Borang EA) ----------------
# Annual statement of remuneration from employment that the employer gives each employee (and which the employee uses
# for the personal income-tax return). Built from the finalised payroll runs of the year. Default list: staff who left
# during the year (Inactive); "all staff" can be chosen too (for the normal year-end run in January / February).

def _ea_rows(db, year, scope):
    """One dict per employee with payroll in `year`. scope 'resigned' = Inactive staff only, 'all' = everyone."""
    emps = db.execute("SELECT * FROM employees ORDER BY emp_id").fetchall()
    out = []
    for e in emps:
        if scope != "all" and e["status"] != "Inactive":
            continue
        runs = db.execute(
            """SELECT * FROM payroll_runs WHERE emp_id=? AND year=? AND finalized_at IS NOT NULL
               AND (gross_pay > 0 OR epf_employee > 0 OR pcb > 0) ORDER BY month""",
            (e["emp_id"], year)).fetchall()
        if not runs:
            continue
        left = e["last_working_day"] or e["resignation_date"]
        left_guessed = False
        if not left and e["status"] == "Inactive":
            left, left_guessed = f"{year}-{runs[-1]['month']:02d}", True      # month of the last payroll only
        if scope != "all" and left and not left.startswith(str(year)):
            continue                                                           # left in another year
        tot = lambda k: round(sum((r[k] or 0) for r in runs), 2)
        row = {"emp": e, "emp_id": e["emp_id"], "name": e["full_name"], "runs": runs, "months": len(runs),
               "joined": e["date_joined"], "left": left, "left_guessed": left_guessed,
               "gross": tot("gross_pay"), "epf": tot("epf_employee"), "socso": tot("socso_employee"),
               "eis": tot("eis_employee"), "pcb": tot("pcb"),
               "allow_fixed": tot("fixed_allowance"), "allow_transport": tot("transport_allowance"),
               "allow_meal": tot("meal_allowance"), "allow_cewi": tot("cewi_allowance"),
               "tax": db.execute("SELECT * FROM tax_profile WHERE emp_id=?", (e["emp_id"],)).fetchone()}
        missing = []
        if not (e["ic_passport_no"] or "").strip():
            missing.append("IC / passport no.")
        if not (e["tax_no"] or "").strip():
            missing.append("income tax no.")
        if row["epf"] > 0 and not (e["epf_no"] or "").strip():
            missing.append("EPF no.")
        _sn = (e["socso_no"] or "").strip()
        if _sn not in ("", "0") and len("".join(ch for ch in _sn if ch.isdigit())) < 8:
            missing.append(f"SOCSO no. looks wrong ('{_sn}')")
        if not e["date_joined"]:
            missing.append("date joined")
        if e["status"] == "Inactive" and (not left or left_guessed):
            missing.append("date left")
        row["missing"] = missing
        out.append(row)
    return out


def _ea_socso_no(e):
    """SOCSO (PERKESO) member no. for the EA Form. PERKESO uses a Malaysian's IC number as the member number, so a blank,
    "0" or obviously too-short entry (e.g. "7") falls back to the IC; a foreign worker keeps what is recorded."""
    raw = (e["socso_no"] or "").strip()
    digits = "".join(ch for ch in raw if ch.isdigit())
    if raw and len(digits) >= 8:
        return raw
    ic = (e["ic_passport_no"] or "").strip()
    return ic if ic.replace("-", "").isdigit() and len(ic.replace("-", "")) == 12 else ""


def _ea_args(db):
    year = request.args.get("year", type=int) or datetime.date.today().year
    scope = "all" if request.args.get("scope") == "all" else "resigned"
    return year, scope


@app.route("/ea-form")
def ea_form_page():
    db = get_db()
    year, scope = _ea_args(db)
    rows = _ea_rows(db, year, scope)
    years = [r["year"] for r in db.execute("SELECT DISTINCT year FROM payroll_runs ORDER BY year DESC").fetchall()] or [year]
    return render_template("ea_form.html", rows=rows, year=year, scope=scope, years=years, released=_ea_released(db, year),
                           employer=get_employer_info(db), today=datetime.date.today())


def _ea_money(v):
    return f"{v:,.2f}"


def _ea_story(row, year, employer, styles):
    """One page laid out like LHDN's Form EA (C.P.8A - Pin. 2023: parts A-F), then an annexure page of monthly figures."""
    e = row["emp"]
    tp = row.get("tax")
    base = ParagraphStyle("eab0", parent=styles["Normal"], fontSize=7.9, leading=9.2)
    bold = ParagraphStyle("eab1", parent=base, fontName="Helvetica-Bold")
    tiny = ParagraphStyle("eat1", parent=base, fontSize=7.4, leading=9, textColor=colors.HexColor("#444444"))
    right = ParagraphStyle("ear", parent=base, alignment=2)
    ctr = ParagraphStyle("eac1", parent=base, alignment=1, leading=12)
    ctrb = ParagraphStyle("eac2", parent=bold, alignment=1)
    banner = ParagraphStyle("eaba", parent=bold, textColor=colors.white, alignment=1, fontSize=8.8)
    box = ParagraphStyle("eabx", parent=bold, textColor=colors.white, alignment=1, fontSize=9)
    W = 18 * cm
    money = lambda v: f"{v:,.2f}"
    esc = lambda x: xml_escape(str(x)) if x not in (None, "") else ""
    ic = (e["ic_passport_no"] or "").strip()
    is_ic = ic.replace("-", "").isdigit() and len(ic.replace("-", "")) == 12
    address = ", ".join(x.strip().rstrip(",") for x in (employer.get("company_address") or "").replace("\r", "").split("\n") if x.strip())
    children = 0
    if tp:
        children = sum(int(tp[k] or 0) for k in ("children_full_relief", "children_half_relief", "children_study_full", "children_study_half"))
    tp1 = bool(tp and (tp["tp1_submitted"] or "") == "Y")
    zakat_other = float(tp["zakat_paid_ytd"] or 0) if (tp and tp1) else 0.0
    allow_names = [(lbl, row[k]) for lbl, k in (("fixed allowance", "allow_fixed"), ("transport allowance", "allow_transport"),
                                                ("meal allowance", "allow_meal"), ("CEWI allowance", "allow_cewi")) if row[k]]
    allow_total = round(sum(v for _, v in allow_names), 2)
    part_a_income = round(row["gross"] - allow_total, 2)
    socso_total = round(row["socso"] + row["eis"], 2)
    joined, left = row["joined"] or "", row["left"] or ""
    if row["left_guessed"]:
        left = ""

    def box_head(letter, text, extra=""):
        lt = ParagraphStyle("eabl", parent=box, fontSize=9, leading=11, alignment=1)
        tt = ParagraphStyle("eabt", parent=bold, fontSize=8.6, leading=11)
        t = Table([[Paragraph(letter, lt), Paragraph(text, tt)]], colWidths=[0.5 * cm, W - 0.5 * cm], rowHeights=[0.5 * cm])
        t.setStyle(TableStyle([("BACKGROUND", (0, 0), (0, 0), colors.black), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                               ("LEFTPADDING", (0, 0), (0, 0), 0), ("RIGHTPADDING", (0, 0), (0, 0), 0),
                               ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                               ("LEFTPADDING", (1, 0), (1, 0), 7)]))
        if not extra:
            return t
        sub_style = ParagraphStyle("eabs", parent=tiny, fontName="Helvetica-Bold", fontSize=7.4, leftIndent=0.5 * cm + 7)
        return KeepTogether([t, Paragraph(extra, sub_style)])

    def fields(pairs, cols=2):
        """pairs: [(no, label, value)] arranged in `cols` columns like the official form."""
        data, cw = [], []
        per = W / cols
        for i in range(0, len(pairs), cols):
            line = []
            for no, label, val in pairs[i:i + cols]:
                line += [Paragraph(f"{no}", base), Paragraph(label, base), Paragraph(esc(val), bold)]
            while len(line) < cols * 3:
                line += ["", "", ""]
            data.append(line)
        cw = ([0.8 * cm, 4.3 * cm, per - 5.1 * cm]) * cols
        t = Table(data, colWidths=cw)
        t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "BOTTOM"), ("TOPPADDING", (0, 0), (-1, -1), 1.4), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.4),
                               ("LINEBELOW", (2, 0), (2, -1), 0.4, colors.HexColor("#888888")),
                               ("LINEBELOW", (5, 0), (5, -1), 0.4, colors.HexColor("#888888")) if cols == 2 else ("FONTSIZE", (0, 0), (0, 0), 8)]))
        return t

    def lines(items, with_total=None):
        """items: [(no, label, amount or None, indent)]; amounts shown right-aligned in the RM column."""
        data = []
        for no, label, amt, indent in items:
            data.append([Paragraph(no, base), Paragraph(label, base), Paragraph(money(amt) if amt is not None else "", right)])
        t = Table(data, colWidths=[0.9 * cm, W - 0.9 * cm - 3.2 * cm, 3.2 * cm])
        st = [("VALIGN", (0, 0), (-1, -1), "BOTTOM"), ("TOPPADDING", (0, 0), (-1, -1), 1.1), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.1),
              ("LINEBELOW", (2, 0), (2, -1), 0.4, colors.HexColor("#888888"))]
        t.setStyle(TableStyle(st))
        return t

    dots = lambda n=24: "." * n
    ptitle = ParagraphStyle("eapt", parent=bold, fontSize=7.6, leading=9.6)
    tbox = Table([[Paragraph("PRIVATE SECTOR Employee's<br/>Statement of Remuneration", ptitle),
                   Paragraph("<font size=22><b>EA</b></font>", ParagraphStyle("eaee", parent=base, alignment=2, leading=24))]],
                 colWidths=[4.5 * cm, 1.3 * cm])
    tbox.setStyle(TableStyle([("BOX", (0, 0), (0, 0), 0.8, colors.black), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                              ("LEFTPADDING", (0, 0), (0, 0), 4), ("RIGHTPADDING", (0, 0), (0, 0), 2), ("LEFTPADDING", (1, 0), (1, 0), 4), ("RIGHTPADDING", (1, 0), (1, 0), 0),
                              ("TOPPADDING", (0, 0), (0, 0), 3), ("BOTTOMPADDING", (0, 0), (0, 0), 3)]))
    big = ParagraphStyle("eabig", parent=ctrb, fontSize=13, leading=15)
    head = Table([
        [Paragraph("(C.P.8A - Pin. 2023)", base),
         Paragraph("MALAYSIA<br/><font size=13><b>INCOME TAX</b></font>", ParagraphStyle("eamy", parent=ctr, leading=15)), tbox],
        [Paragraph(f"Serial No. {dots(18)}", base),
         Paragraph("<font size=7.2>STATEMENT OF REMUNERATION FROM EMPLOYMENT<br/>FOR THE YEAR ENDED 31 DECEMBER <b>" + str(year) + "</b></font>", ctr),
         Paragraph(f"Employee's Tax Identification No. (TIN)<br/><b>{esc(e['tax_no'])}</b>", base)],
        [Paragraph(f"Employer's No. E &nbsp;<b>{esc(employer.get('income_tax_employer_no'))}</b>", base), "",
         Paragraph(f"LHDNM State {dots(20)}", base)]],
        colWidths=[5.0 * cm, 7.2 * cm, 5.8 * cm])
    head.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 1.5),
                              ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5), ("ALIGN", (2, 0), (2, 0), "RIGHT")]))
    sub = Spacer(1, 0)
    ban = Table([[Paragraph("THIS FORM EA MUST BE PREPARED AND PROVIDED TO THE EMPLOYEE FOR INCOME TAX PURPOSE", banner)]], colWidths=[W])
    ban.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.black), ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))

    a_rows = [("1", "Full Name of Employee / Pensioner (Mr./Miss/Madam)", row["name"])]
    a_top = Table([[Paragraph("1", base), Paragraph("Full Name of Employee / Pensioner (Mr./Miss/Madam)", base), Paragraph(esc(row["name"]), bold)]],
                  colWidths=[0.6 * cm, 7.9 * cm, W - 8.5 * cm])
    a_top.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "BOTTOM"), ("LINEBELOW", (2, 0), (2, 0), 0.4, colors.HexColor("#888888")),
                               ("TOPPADDING", (0, 0), (-1, -1), 1.4), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.4)]))
    a_grid = fields([("2", "Job Designation", e["position"]), ("3", "Staff No. / Payroll No.", e["emp_id"]),
                     ("4", "New I.C. No", ic if is_ic else ""), ("5", "Passport No.", "" if is_ic else ic),
                     ("6", "EPF No.", e["epf_no"]), ("7", "SOCSO No.", _ea_socso_no(e)),
                     ("8", "Children qualified for tax relief", str(children) if tp else ""), ("", "", "")])
    a_nine = Table([[Paragraph("9", base), Paragraph("If the period of employment is less than a year, please state:", base)]], colWidths=[0.6 * cm, W - 0.6 * cm])
    a_nine.setStyle(TableStyle([("TOPPADDING", (0, 0), (-1, -1), 1.4), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
    a_dates = fields([("(a)", "Date of commencement", joined), ("(b)", "Date of cessation", left)], cols=2)

    allow_detail = ", ".join(f"{lbl} RM{v:,.2f}" for lbl, v in allow_names) or "-"
    b_items = [
        ("1.", "(a) Gross salary, wages or leave pay (including overtime pay)", part_a_income, 0),
        ("", "(b) Fees (including director fees), commission or bonus", 0.0, 0),
        ("", f"(c) Gross tips, perquisites, awards / rewards or other allowances &nbsp;<font size=7>(Details of payment: {xml_escape(allow_detail)})</font>", allow_total, 0),
        ("", "(d) Income tax borne by the employer in respect of his employee", 0.0, 0),
        ("", "(e) Employee Share Option Scheme (ESOS) benefit", 0.0, 0),
        ("", "(f) Gratuity for the period from ................................ to ................................", 0.0, 0),
        ("2.", "Details of arrears and others for preceding years paid in the current year: Type of income (a) ......................  (b) ......................", 0.0, 0),
        ("3.", "Benefits in kind (Specify: ............................................................................)", 0.0, 0),
        ("4.", "Value of living accommodation provided (Address: ..................................................................)", 0.0, 0),
        ("5.", "Refund from unapproved Provident / Pension Fund", 0.0, 0),
        ("6.", "Compensation for loss of employment", 0.0, 0)]
    c_items = [("1.", "Pension", 0.0, 0), ("2.", "Annuities or other periodical payments", 0.0, 0)]
    total_row = Table([[Paragraph("<b>TOTAL</b>", base), Paragraph(money(row["gross"]), ParagraphStyle("eat9", parent=right, fontName="Helvetica-Bold"))]],
                      colWidths=[W - 3.2 * cm, 3.2 * cm])
    total_row.setStyle(TableStyle([("LINEABOVE", (1, 0), (1, 0), 0.8, colors.black), ("LINEBELOW", (1, 0), (1, 0), 0.8, colors.black),
                                   ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2), ("LEFTPADDING", (0, 0), (0, 0), 0.9 * cm)]))
    d_items = [
        ("1.", "Monthly tax deductions (MTD) remitted to LHDNM", row["pcb"], 0),
        ("2.", "CP38 deductions remitted to LHDNM", 0.0, 0),
        ("3.", "<i>Zakat</i> paid via salary deduction", 0.0, 0),
        ("4.", "Approved donations / gifts / contributions via salary deduction", 0.0, 0),
        ("5.", "Total claim for deduction by employee via Form TP1 in respect of: &nbsp; (a) Relief RM ................  "
               f"(b) <i>Zakat</i> other than that paid via monthly salary deduction RM {money(zakat_other) if zakat_other else '................'}", None, 0),
        ("6.", "Total qualifying child relief", None, 0)]
    e_items = [
        ("1.", "Name of Provident Fund: <b>Employees Provident Fund (KWSP)</b><br/>Amount of compulsory contribution paid (state the employee's share of contribution only) &nbsp;RM", row["epf"], 0),
        ("2.", f"SOCSO: Amount of compulsory contribution paid (state the employee's share of contribution only) &nbsp;RM<br/>"
               f"<font size=7>(PERKESO total: SOCSO RM{row['socso']:,.2f} + EIS RM{row['eis']:,.2f})</font>", socso_total, 0)]
    lt_f = ParagraphStyle("eabl2", parent=box, fontSize=9, leading=11, alignment=1)
    f_row = Table([[Paragraph("F", lt_f), Paragraph("<b>TOTAL TAX EXEMPT ALLOWANCES / PERQUISITES / GIFTS / BENEFITS</b>", base),
                    Paragraph("<b>RM</b>", right), Paragraph(money(row.get("exempt", 0.0)), right)]],
                  colWidths=[0.5 * cm, W - 0.5 * cm - 5 * cm, 1.2 * cm, 3.8 * cm], rowHeights=[0.5 * cm])
    f_row.setStyle(TableStyle([("BACKGROUND", (0, 0), (0, 0), colors.black), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                               ("LEFTPADDING", (0, 0), (0, 0), 0), ("RIGHTPADDING", (0, 0), (0, 0), 0), ("LEFTPADDING", (1, 0), (1, 0), 7),
                               ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                               ("LINEBELOW", (3, 0), (3, 0), 0.4, colors.HexColor("#888888"))]))

    # employer address on two lines (as the two lines on the official form): everything but the last line, then the last line
    _al = [x.strip() for x in (employer.get("company_address") or "").replace(chr(13), "").split(chr(10)) if x.strip()]
    if len(_al) >= 2:
        addr_l1, addr_l2 = " ".join(_al[:-1]), _al[-1].rstrip(",")
    else:
        addr_l1, addr_l2 = (_al[0] if _al else ""), ""
    small_addr = ParagraphStyle("eaad", parent=base, fontSize=7.2, leading=9)
    sign = Table([[Paragraph("Date: ..................", base),
                   Table([[Paragraph("Name of Officer", base), Paragraph(esc(employer.get("director_name")), bold)],
                          [Paragraph("Designation", base), Paragraph("Director", bold)],
                          [Paragraph("Name and Address of Employer", base), Paragraph(esc(employer.get("company_name")), bold)],
                          ["", Paragraph(esc(addr_l1), small_addr)],
                          ["", Paragraph(esc(addr_l2), small_addr)],
                          [Paragraph("Employer's Telephone No.", base), Paragraph(esc(employer.get("company_tel")), bold)]],
                         colWidths=[3.7 * cm, 10.4 * cm], style=TableStyle([("LINEBELOW", (1, 0), (1, -1), 0.4, colors.HexColor("#888888")),
                                                                           ("VALIGN", (0, 0), (-1, -1), "BOTTOM")]))]],
                 colWidths=[3.3 * cm, 14.7 * cm])
    sign.setStyle(TableStyle([("VALIGN", (0, 0), (0, 0), "BOTTOM"), ("BOX", (1, 0), (1, 0), 0.8, colors.black),
                              ("LEFTPADDING", (1, 0), (1, 0), 6), ("TOPPADDING", (1, 0), (1, 0), 6), ("BOTTOMPADDING", (1, 0), (1, 0), 6)]))

    gap = lambda n=4: Spacer(1, n)
    story = [head, sub, gap(3), ban, gap(6),
             box_head("A", "PARTICULARS OF EMPLOYEE"), a_top, a_grid, a_nine, a_dates, gap(4),
             box_head("B", "EMPLOYMENT INCOME, BENEFITS AND LIVING ACCOMMODATION",
                      "(Excluding Tax Exempt Allowances / Perquisites / Gifts / Benefits)"),
             lines(b_items), gap(3),
             box_head("C", "PENSION AND OTHERS"), lines(c_items), total_row, gap(3),
             box_head("D", "TOTAL DEDUCTION"), lines(d_items), gap(3),
             box_head("E", "CONTRIBUTIONS PAID BY EMPLOYEE TO APPROVED PROVIDENT / PENSION FUND AND SOCSO"), lines(e_items), gap(3),
             f_row, gap(4), sign, gap(3),
             PageBreak(),
             Paragraph(f"<b>Annexure - monthly payroll figures {year}: {xml_escape(row['name'])} ({xml_escape(e['emp_id'])})</b>", base), Spacer(1, 6)]
    data = [["Month", "Gross pay", "EPF (emp.)", "SOCSO (emp.)", "EIS (emp.)", "PCB"]]
    for r in row["runs"]:
        data.append([f"{MONTH_NAMES[r['month']]} {year}", money(r["gross_pay"] or 0), money(r["epf_employee"] or 0),
                     money(r["socso_employee"] or 0), money(r["eis_employee"] or 0), money(r["pcb"] or 0)])
    data.append(["Total", money(row["gross"]), money(row["epf"]), money(row["socso"]), money(row["eis"]), money(row["pcb"])])
    t = Table(data, colWidths=[4 * cm, 3.2 * cm, 2.8 * cm, 2.8 * cm, 2.6 * cm, 2.6 * cm], repeatRows=1)
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                           ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 8.5),
                           ("ALIGN", (1, 0), (-1, -1), "RIGHT"), ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#BFBFBF")),
                           ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"), ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F1F5F9"))]))
    story += [t, Spacer(1, 8), Paragraph(f"Prepared from {row['months']} finalised payroll month(s) of {year}. Amounts for items not recorded in the payroll system "
                       "(bonus, benefits-in-kind, tax-exempt allowances, TP1 reliefs) are shown as zero / blank - please check before issuing.", tiny)]
    return story


@app.route("/ea-form/pdf")
def ea_form_pdf():
    db = get_db()
    year, scope = _ea_args(db)
    rows = _ea_rows(db, year, scope)
    only = (request.args.get("emp_id") or "").strip()
    if only:
        rows = [r for r in rows if r["emp_id"] == only]
    if not rows:
        return "No EA Form data for this selection.", 404
    employer = get_employer_info(db)
    styles = getSampleStyleSheet()
    story = []
    for i, row in enumerate(rows):
        if i:
            story.append(PageBreak())
        story += _ea_story(row, year, employer, styles)
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=A4, leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=0.9 * cm, bottomMargin=0.9 * cm,
                      title=f"EA Form {year}").build(story)
    buf.seek(0)
    name = f"EA_Form_{year}_" + (only if only else ("All_Staff" if scope == "all" else "Resigned"))
    return Response(buf.getvalue(), mimetype="application/pdf", headers={"Content-Disposition": f"inline; filename={name}.pdf"})


@app.route("/ea-form/export.xlsx")
def ea_form_xlsx():
    db = get_db()
    year, scope = _ea_args(db)
    rows = _ea_rows(db, year, scope)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"EA {year}"
    ws.cell(row=1, column=1, value=f"EA Form {year} - summary ({'all staff' if scope == 'all' else 'staff who left in ' + str(year)})").font = Font(bold=True, size=13)
    heads = ["Emp ID", "Name", "NRIC / Passport", "Income tax no.", "EPF no.", "SOCSO no.", "Designation", "Date joined", "Date left",
             "Months paid", "Gross pay (1a / total income)", "PCB (MTD)", "EPF (employee)", "SOCSO (employee)", "EIS (employee)", "Missing details"]
    for ci, h in enumerate(heads, start=1):
        c = ws.cell(row=3, column=ci, value=h)
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1D4ED8")
    for ri, r in enumerate(rows, start=4):
        e = r["emp"]
        vals = [e["emp_id"], r["name"], e["ic_passport_no"], e["tax_no"], e["epf_no"], _ea_socso_no(e), e["position"], r["joined"], r["left"],
                r["months"], r["gross"], r["pcb"], r["epf"], r["socso"], r["eis"], ", ".join(r["missing"])]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=ri, column=ci, value=v)
            if 11 <= ci <= 15:
                c.number_format = "#,##0.00"
    for ci in range(1, len(heads) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = 16
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["P"].width = 34
    ws.freeze_panes = "C4"
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return Response(buf.getvalue(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename=EA_Form_{year}_summary.xlsx"})


def _ea_released(db, year):
    r = db.execute("SELECT value FROM payroll_settings WHERE key=?", (f"ea_released_{year}",)).fetchone()
    return bool(r and r["value"] == "Y")


@app.route("/ea-form/release", methods=["POST"])
def ea_form_release():
    """HR switches the EA Form of a year on / off in the Staff Portal (staff can only see it once released)."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    year = request.form.get("year", type=int)
    if not year:
        abort(400)
    on = "Y" if request.form.get("release") == "1" else "N"
    db.execute("INSERT INTO payroll_settings (key, value) VALUES (?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
               (f"ea_released_{year}", on))
    db.commit()
    return redirect(url_for("ea_form_page", year=year, scope=request.form.get("scope") or "resigned"))


def _is_hr_preview():
    """HR looking at the Staff Portal as an employee (Employees > View) - not the employee's own login."""
    return bool(session.get("hr_username") and session.get("portal_emp_id") and not session.get("portal_self_login"))


@app.route("/portal/ea-form")
@portal_login_required
def portal_ea_form():
    db = get_db()
    emp = current_portal_employee(db)
    this_year = datetime.date.today().year
    items = []
    for y in range(this_year, this_year - 6, -1):
        has = db.execute("SELECT COUNT(*) AS c FROM payroll_runs WHERE emp_id=? AND year=? AND finalized_at IS NOT NULL AND gross_pay > 0",
                         (emp["emp_id"], y)).fetchone()["c"]
        if has:
            items.append({"year": y, "released": _ea_released(db, y)})
    return render_template("portal_ea_form.html", emp=emp, items=items, hr_preview=_is_hr_preview())


@app.route("/portal/ea-form/<int:year>/pdf")
@portal_login_required
def portal_ea_form_pdf(year):
    db = get_db()
    emp = current_portal_employee(db)
    if not _ea_released(db, year) and not _is_hr_preview():     # HR can preview before releasing
        abort(404)
    rows = [r for r in _ea_rows(db, year, "all") if r["emp_id"] == emp["emp_id"]]
    if not rows:
        abort(404)
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=A4, leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=0.9 * cm, bottomMargin=0.9 * cm,
                      title=f"EA Form {year}").build(_ea_story(rows[0], year, get_employer_info(db), getSampleStyleSheet()))
    buf.seek(0)
    disp = "attachment" if request.args.get("download") == "1" else "inline"
    return Response(buf.getvalue(), mimetype="application/pdf",
                    headers={"Content-Disposition": f"{disp}; filename=EA_Form_{year}_{emp['emp_id']}.pdf"})


# ---------------- Training Records ----------------
# One row per staff member per course. Staff add their own (Staff Portal > My Training, or automatically
# from an approved Training notice); HR can add for several staff at once, adjust anything, add cost / HRD claim
# details, and "verify" a record (after which the staff member can no longer change it). Hours are keyed in by hand.

TRAINING_TYPES = ["Internal", "External", "Overseas"]
TRAINING_RESULTS = ["Attended", "Passed", "Not passed", "Not completed"]


def _ensure_training_tables(db):
    db.execute("""CREATE TABLE IF NOT EXISTS training_records (
        id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL, course_title TEXT NOT NULL,
        training_type TEXT, provider TEXT, venue TEXT, start_date TEXT NOT NULL, end_date TEXT, hours REAL,
        result TEXT, hrd_claim TEXT DEFAULT 'N', hrd_claim_ref TEXT, cost REAL,
        cert_original TEXT, cert_stored TEXT, cert_expiry TEXT, notes TEXT, notice_id INTEGER,
        entered_by TEXT, entered_by_role TEXT, verified TEXT DEFAULT 'N',
        created_at TEXT, updated_at TEXT, updated_by TEXT)""")
    _ensure_trip_half_day(db)
    db.commit()


def _parse_hours(value):
    """(hours or None, error). Blank is allowed (None)."""
    v = (value or "").strip()
    if not v:
        return None, None
    m = re.fullmatch(r"([0-9]+(?:\.[0-9]+)?)\s*(?:h|hr|hrs|hour|hours)?", v, flags=re.I)   # "2", "2 hours", "1.5hrs"
    if m is None:
        return None, "Hours must be a number, e.g. 8 or 4.5 (you can also write 2 hours)."
    h = float(m.group(1))
    if h < 0 or h > 2000:
        return None, "Hours must be between 0 and 2000."
    return round(h, 2), None


def _parse_money(value):
    v = (value or "").strip().replace(",", "")
    if not v:
        return None, None
    try:
        m = float(v)
    except ValueError:
        return None, "Cost must be a number."
    return (round(m, 2), None) if m >= 0 else (None, "Cost can't be negative.")


def _valid_iso(d):
    try:
        datetime.date.fromisoformat(d)
        return True
    except (TypeError, ValueError):
        return False


def _training_save_cert(emp_id, file):
    """(original, stored, error) for an uploaded certificate."""
    if file is None or not file.filename:
        return None, None, None
    original = secure_filename(file.filename)
    ext = original.rsplit(".", 1)[-1].lower() if "." in original else ""
    if ext not in ALLOWED_DOC_EXTENSIONS:
        return None, None, "Certificate must be a PDF, Word file or image (JPG/PNG)."
    emp_dir = os.path.join(UPLOAD_DIR, emp_id)
    os.makedirs(emp_dir, exist_ok=True)
    stored = f"{uuid.uuid4().hex}_{original}"
    file.save(os.path.join(emp_dir, stored))
    return original, stored, None


def _training_remove_cert_file(emp_id, stored):
    if stored:
        try:
            os.remove(os.path.join(UPLOAD_DIR, emp_id, stored))
        except OSError:
            pass


def _training_fields_from_form(form, hr):
    """Cleaned values common to the staff and HR forms -> (dict, error)."""
    title = (form.get("course_title") or "").strip()
    ttype = form.get("training_type") if form.get("training_type") in TRAINING_TYPES else "External"
    start = (form.get("start_date") or "").strip()
    end = (form.get("end_date") or "").strip() or start
    hours, err = _parse_hours(form.get("hours"))
    if not title:
        err = "Please enter the title of the course."
    elif not _valid_iso(start):
        err = "Please enter the course start date."
    elif not _valid_iso(end) or end < start:
        err = "The end date can't be before the start date."
    elif hours is None and not err:
        err = "Please enter the hours of training (e.g. 8)."
    expiry = (form.get("cert_expiry") or "").strip() or None
    if expiry and not _valid_iso(expiry):
        err = err or "Certificate expiry date is not a valid date."
    data = {
        "course_title": title[:200], "training_type": ttype, "provider": (form.get("provider") or "").strip()[:200] or None,
        "venue": (form.get("venue") or "").strip()[:200] or None, "start_date": start, "end_date": end, "hours": hours,
        "cert_expiry": expiry, "notes": (form.get("notes") or "").strip()[:1000] or None,
    }
    if hr:
        data["result"] = form.get("result") if form.get("result") in TRAINING_RESULTS else "Attended"
        data["hrd_claim"] = "Y" if form.get("hrd_claim") == "Y" else "N"
        data["hrd_claim_ref"] = (form.get("hrd_claim_ref") or "").strip()[:100] or None
        cost, cerr = _parse_money(form.get("cost"))
        data["cost"] = cost
        err = err or cerr
    return data, err


def _training_from_notice(db, trip_id):
    """An approved Training notice becomes a Training Record (once), so nothing is keyed twice. Staff / HR
    can then add the hours and other details."""
    _ensure_training_tables(db)
    trip = db.execute("SELECT * FROM business_trips WHERE id=?", (trip_id,)).fetchone()
    if trip is None or trip["notice_type"] != "Training" or trip["status"] != "Approved":
        return
    if db.execute("SELECT 1 FROM training_records WHERE notice_id=?", (trip_id,)).fetchone():
        return
    keys = trip.keys()
    title = (trip["course_title"] if "course_title" in keys else None) or ""
    if not title and (trip["purpose"] or "").startswith("Course: "):
        title = trip["purpose"][len("Course: "):].split(" - ")[0]
    title = title or "Training"
    hours = trip["training_hours"] if "training_hours" in keys else None
    half = trip["half_day"] if "half_day" in keys else None
    now = datetime.datetime.now(MYT).isoformat(timespec="seconds")
    db.execute(
        """INSERT INTO training_records (emp_id, course_title, training_type, venue, start_date, end_date, hours, result,
               hrd_claim, notice_id, entered_by, entered_by_role, verified, created_at, updated_at, notes)
           VALUES (?,?,?,?,?,?,?,?,'N',?,?,?,'N',?,?,?)""",
        (trip["emp_id"], title, "External", trip["destination"], trip["start_date"], trip["end_date"], hours,
         "Attended", trip_id, trip["emp_id"], "notice", now, now,
         "From Training notice" + (" (half day - " + ("morning" if half == "AM" else "afternoon") + ")" if half in ("AM", "PM") else "")),
    )
    db.commit()


def _backfill_training_from_notices(db):
    """Approved Training notices that have no record yet (e.g. approved before this feature existed)."""
    _ensure_training_tables(db)
    for r in db.execute("""SELECT id FROM business_trips WHERE notice_type='Training' AND status='Approved'
                           AND id NOT IN (SELECT notice_id FROM training_records WHERE notice_id IS NOT NULL)""").fetchall():
        _training_from_notice(db, r["id"])


# ---- Staff Portal ----

@app.route("/portal/training", methods=["GET", "POST"])
@portal_login_required
def portal_training():
    db = get_db()
    _backfill_training_from_notices(db)
    emp = current_portal_employee(db)
    error, form = None, {}
    if request.method == "POST":
        form = request.form
        data, error = _training_fields_from_form(form, hr=False)
        cert_orig = cert_stored = None
        if error is None:
            cert_orig, cert_stored, error = _training_save_cert(emp["emp_id"], request.files.get("certificate"))
        if error is None:
            now = datetime.datetime.now(MYT).isoformat(timespec="seconds")
            db.execute(
                """INSERT INTO training_records (emp_id, course_title, training_type, provider, venue, start_date, end_date,
                       hours, result, hrd_claim, cert_original, cert_stored, cert_expiry, notes, entered_by, entered_by_role,
                       verified, created_at, updated_at)
                   VALUES (?,?,?,?,?,?,?,?,'Attended','N',?,?,?,?,?,'staff','N',?,?)""",
                (emp["emp_id"], data["course_title"], data["training_type"], data["provider"], data["venue"], data["start_date"],
                 data["end_date"], data["hours"], cert_orig, cert_stored, data["cert_expiry"], data["notes"], emp["emp_id"], now, now))
            db.commit()
            return redirect(url_for("portal_training"))
    year = request.args.get("year", type=int) or datetime.date.today().year
    records = db.execute(
        "SELECT * FROM training_records WHERE emp_id=? AND start_date LIKE ? ORDER BY start_date DESC, id DESC",
        (emp["emp_id"], f"{year:04d}-%")).fetchall()
    years = sorted({int(r[0]) for r in db.execute(
        "SELECT DISTINCT substr(start_date,1,4) FROM training_records WHERE emp_id=?", (emp["emp_id"],)).fetchall() if r[0]} | {year},
        reverse=True)
    total_hours = round(sum(r["hours"] or 0 for r in records), 2)
    notices = db.execute(
        """SELECT * FROM business_trips WHERE emp_id=? AND notice_type='Training' AND status IN ('Pending','Rejected')
           AND start_date LIKE ? ORDER BY start_date DESC, id DESC""", (emp["emp_id"], f"{year:04d}-%")).fetchall()
    return render_template("portal_training.html", emp=emp, records=records, error=error, form=form, year=year, years=years,
                           total_hours=total_hours, types=TRAINING_TYPES, notices=notices)


def _own_training(db, emp, record_id):
    r = db.execute("SELECT * FROM training_records WHERE id=? AND emp_id=?", (record_id, emp["emp_id"])).fetchone()
    if r is None:
        abort(404)
    return r


@app.route("/portal/training/<int:record_id>/edit", methods=["GET", "POST"])
@portal_login_required
def portal_training_edit(record_id):
    db = get_db()
    _ensure_training_tables(db)
    emp = current_portal_employee(db)
    rec = _own_training(db, emp, record_id)
    if rec["verified"] == "Y":
        return redirect(url_for("portal_training"))      # HR has verified it - only HR can change it now
    error = None
    if request.method == "POST":
        data, error = _training_fields_from_form(request.form, hr=False)
        cert_orig, cert_stored = rec["cert_original"], rec["cert_stored"]
        if error is None:
            new_orig, new_stored, error = _training_save_cert(emp["emp_id"], request.files.get("certificate"))
            if error is None and new_stored:
                _training_remove_cert_file(emp["emp_id"], cert_stored)
                cert_orig, cert_stored = new_orig, new_stored
        if error is None:
            db.execute(
                """UPDATE training_records SET course_title=?, training_type=?, provider=?, venue=?, start_date=?, end_date=?,
                       hours=?, cert_original=?, cert_stored=?, cert_expiry=?, notes=?, updated_at=?, updated_by=? WHERE id=?""",
                (data["course_title"], data["training_type"], data["provider"], data["venue"], data["start_date"], data["end_date"],
                 data["hours"], cert_orig, cert_stored, data["cert_expiry"], data["notes"],
                 datetime.datetime.now(MYT).isoformat(timespec="seconds"), emp["emp_id"], record_id))
            db.commit()
            return redirect(url_for("portal_training"))
        rec = dict(rec, **{k: request.form.get(k) for k in request.form})
    return render_template("portal_training_edit.html", emp=emp, rec=rec, error=error, types=TRAINING_TYPES)


@app.route("/portal/training/<int:record_id>/delete", methods=["POST"])
@portal_login_required
def portal_training_delete(record_id):
    db = get_db()
    _ensure_training_tables(db)
    emp = current_portal_employee(db)
    rec = _own_training(db, emp, record_id)
    if rec["verified"] != "Y":
        _training_remove_cert_file(emp["emp_id"], rec["cert_stored"])
        db.execute("DELETE FROM training_records WHERE id=?", (record_id,))
        db.commit()
    return redirect(url_for("portal_training"))


@app.route("/portal/training/<int:record_id>/certificate")
@portal_login_required
def portal_training_certificate(record_id):
    db = get_db()
    _ensure_training_tables(db)
    emp = current_portal_employee(db)
    rec = _own_training(db, emp, record_id)
    if not rec["cert_stored"]:
        abort(404)
    return send_from_directory(os.path.join(UPLOAD_DIR, emp["emp_id"]), rec["cert_stored"],
                               as_attachment=False, download_name=rec["cert_original"])


# ---- HR ----

def _training_filters(db, args):
    """(rows, filter dict) for the HR Training page / export."""
    year_arg = args.get("year")
    year = datetime.date.today().year if year_arg in (None, "") else int(year_arg) if str(year_arg).isdigit() else 0
    flt = {"year": year, "emp_id": (args.get("emp_id") or "").strip(), "base": (args.get("base") or "").strip(),
           "dept": (args.get("dept") or "").strip(), "type": (args.get("type") or "").strip(),
           "hrd": (args.get("hrd") or "").strip(), "verified": (args.get("verified") or "").strip(),
           "q": (args.get("q") or "").strip()}
    sql = ("SELECT tr.*, e.full_name, e.department, e.base, e.position FROM training_records tr "
           "JOIN employees e ON e.emp_id = tr.emp_id WHERE 1=1")
    p = []
    if year:
        sql += " AND tr.start_date LIKE ?"; p.append(f"{year:04d}-%")
    for key, col in (("emp_id", "tr.emp_id"), ("base", "e.base"), ("dept", "e.department"), ("type", "tr.training_type")):
        if flt[key]:
            sql += f" AND {col}=?"; p.append(flt[key])
    if flt["hrd"] in ("Y", "N"):
        sql += " AND COALESCE(tr.hrd_claim,'N')=?"; p.append(flt["hrd"])
    if flt["verified"] in ("Y", "N"):
        sql += " AND COALESCE(tr.verified,'N')=?"; p.append(flt["verified"])
    if flt["q"]:
        sql += " AND (tr.course_title LIKE ? OR tr.provider LIKE ?)"; p += [f"%{flt['q']}%", f"%{flt['q']}%"]
    sql += " ORDER BY tr.start_date DESC, e.full_name"
    return db.execute(sql, p).fetchall(), flt


def _training_summaries(rows):
    by_emp, by_course = {}, {}
    for r in rows:
        h = r["hours"] or 0
        e = by_emp.setdefault(r["emp_id"], {"emp_id": r["emp_id"], "full_name": r["full_name"], "department": r["department"],
                                            "courses": 0, "hours": 0.0, "cost": 0.0})
        e["courses"] += 1; e["hours"] += h; e["cost"] += r["cost"] or 0
        c = by_course.setdefault((r["course_title"] or "").strip().lower(), {"course": r["course_title"], "people": set(), "hours": 0.0,
                                                                             "cost": 0.0})
        c["people"].add(r["emp_id"]); c["hours"] += h; c["cost"] += r["cost"] or 0
    emp_rows = sorted(by_emp.values(), key=lambda x: (-x["hours"], x["full_name"] or ""))
    course_rows = sorted(({**c, "people": len(c["people"])} for c in by_course.values()), key=lambda x: (-x["hours"], x["course"] or ""))
    return emp_rows, course_rows


def _training_admin_context(db, args):
    _backfill_training_from_notices(db)
    rows, flt = _training_filters(db, args)
    emp_rows, course_rows = _training_summaries(rows)
    emps = db.execute("SELECT emp_id, full_name, department, base FROM employees WHERE status='Active' ORDER BY emp_id").fetchall()
    depts = [r[0] for r in db.execute("SELECT DISTINCT department FROM employees WHERE department IS NOT NULL AND department!='' ORDER BY 1")]
    years = sorted({int(r[0]) for r in db.execute("SELECT DISTINCT substr(start_date,1,4) FROM training_records").fetchall() if r[0]}
                   | {datetime.date.today().year}, reverse=True)
    return dict(rows=rows, flt=flt, emp_rows=emp_rows, course_rows=course_rows, emps=emps, depts=depts, years=years,
                total_hours=round(sum(r["hours"] or 0 for r in rows), 2), total_cost=round(sum(r["cost"] or 0 for r in rows), 2),
                base_options=BASE_OPTIONS, types=TRAINING_TYPES,
                missing_hours=sum(1 for r in rows if r["hours"] is None), unverified=sum(1 for r in rows if (r["verified"] or "N") != "Y"))


@app.route("/training")
def training_admin():
    db = get_db()
    ctx = _training_admin_context(db, request.args)
    ctx["qs"] = {k: v for k, v in request.args.items() if v}
    return render_template("training_admin.html", **ctx)


@app.route("/training/export.xlsx")
def training_export():
    db = get_db()
    _ensure_training_tables(db)
    rows, flt = _training_filters(db, request.args)
    emp_rows, course_rows = _training_summaries(rows)
    wb = openpyxl.Workbook()
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1D4ED8")

    def sheet(ws, title, headers, data, widths):
        ws.title = title
        ws.cell(row=1, column=1, value="TIANMA PRECISION SDN BHD - Training Report " + (str(flt["year"]) if flt["year"] else "(all years)")).font = Font(bold=True, size=13)
        for i, h in enumerate(headers, 1):
            c = ws.cell(row=3, column=i, value=h); c.font = head_font; c.fill = head_fill
        for r_i, row in enumerate(data, 4):
            for c_i, v in enumerate(row, 1):
                ws.cell(row=r_i, column=c_i, value=v)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        ws.freeze_panes = "A4"

    sheet(wb.active, "Records",
          ["Emp ID", "Name", "Department", "Base", "Course", "Type", "Provider", "Venue", "Start", "End", "Hours", "Result",
           "HRD claim", "HRD ref", "Cost (RM)", "Cert expiry", "Verified", "Entered by"],
          [[r["emp_id"], r["full_name"], r["department"], r["base"], r["course_title"], r["training_type"], r["provider"], r["venue"],
            r["start_date"], r["end_date"], r["hours"], r["result"], "Yes" if r["hrd_claim"] == "Y" else "No", r["hrd_claim_ref"], r["cost"],
            r["cert_expiry"], "Yes" if r["verified"] == "Y" else "No", r["entered_by_role"]] for r in rows],
          [9, 28, 14, 7, 34, 11, 24, 20, 11, 11, 8, 13, 10, 14, 10, 12, 9, 10])
    sheet(wb.create_sheet(), "Hours by staff", ["Emp ID", "Name", "Department", "Courses", "Total hours", "Cost (RM)"],
          [[e["emp_id"], e["full_name"], e["department"], e["courses"], round(e["hours"], 2), round(e["cost"], 2)] for e in emp_rows],
          [9, 30, 14, 9, 12, 11])
    sheet(wb.create_sheet(), "Hours by course", ["Course", "Staff attended", "Total hours (all staff)", "Cost (RM)"],
          [[c["course"], c["people"], round(c["hours"], 2), round(c["cost"], 2)] for c in course_rows], [40, 14, 20, 11])
    buf = io.BytesIO()
    wb.save(buf)
    name = f"Training_Report_{flt['year'] or 'All'}.xlsx"
    return Response(buf.getvalue(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename={name}"})


@app.route("/training/add", methods=["GET", "POST"])
def training_add():
    """HR adds one course for one or several staff (a record each)."""
    db = get_db()
    _ensure_training_tables(db)
    emps = db.execute("SELECT emp_id, full_name, department, base FROM employees WHERE status='Active' ORDER BY emp_id").fetchall()
    error, form, picked = None, {}, []
    if request.method == "POST":
        form, picked = request.form, request.form.getlist("emp_ids")
        data, error = _training_fields_from_form(form, hr=True)
        valid = {e["emp_id"] for e in emps}
        picked = [p for p in picked if p in valid]
        if error is None and not picked:
            error = "Tick at least one staff member."
        cert_file = request.files.get("certificate")
        if error is None:
            hr_name = session.get("hr_username")
            now = datetime.datetime.now(MYT).isoformat(timespec="seconds")
            for eid in picked:
                co = cs = None
                if cert_file is not None and cert_file.filename:
                    cert_file.stream.seek(0)
                    co, cs, cerr = _training_save_cert(eid, cert_file)
                    if cerr:
                        error = cerr
                        break
                db.execute(
                    """INSERT INTO training_records (emp_id, course_title, training_type, provider, venue, start_date, end_date,
                           hours, result, hrd_claim, hrd_claim_ref, cost, cert_original, cert_stored, cert_expiry, notes,
                           entered_by, entered_by_role, verified, created_at, updated_at)
                       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,'hr','Y',?,?)""",
                    (eid, data["course_title"], data["training_type"], data["provider"], data["venue"], data["start_date"],
                     data["end_date"], data["hours"], data["result"], data["hrd_claim"], data["hrd_claim_ref"], data["cost"],
                     co, cs, data["cert_expiry"], data["notes"], hr_name, now, now))
            if error is None:
                db.commit()
                return redirect(url_for("training_admin"))
            db.rollback()
    return render_template("training_form.html", rec=None, form=form, error=error, emps=emps, picked=picked, types=TRAINING_TYPES,
                           results=TRAINING_RESULTS, base_options=BASE_OPTIONS,
                           depts=sorted({e["department"] for e in emps if e["department"]}))


@app.route("/training/<int:record_id>", methods=["GET", "POST"])
def training_edit(record_id):
    db = get_db()
    _ensure_training_tables(db)
    rec = db.execute(
        "SELECT tr.*, e.full_name FROM training_records tr JOIN employees e ON e.emp_id = tr.emp_id WHERE tr.id=?", (record_id,)).fetchone()
    if rec is None:
        abort(404)
    error = None
    if request.method == "POST":
        data, error = _training_fields_from_form(request.form, hr=True)
        cert_orig, cert_stored = rec["cert_original"], rec["cert_stored"]
        if error is None and request.form.get("remove_cert") == "1":
            _training_remove_cert_file(rec["emp_id"], cert_stored)
            cert_orig = cert_stored = None
        if error is None:
            new_orig, new_stored, error = _training_save_cert(rec["emp_id"], request.files.get("certificate"))
            if error is None and new_stored:
                _training_remove_cert_file(rec["emp_id"], cert_stored)
                cert_orig, cert_stored = new_orig, new_stored
        if error is None:
            db.execute(
                """UPDATE training_records SET course_title=?, training_type=?, provider=?, venue=?, start_date=?, end_date=?, hours=?,
                       result=?, hrd_claim=?, hrd_claim_ref=?, cost=?, cert_original=?, cert_stored=?, cert_expiry=?, notes=?,
                       verified=?, updated_at=?, updated_by=? WHERE id=?""",
                (data["course_title"], data["training_type"], data["provider"], data["venue"], data["start_date"], data["end_date"],
                 data["hours"], data["result"], data["hrd_claim"], data["hrd_claim_ref"], data["cost"], cert_orig, cert_stored,
                 data["cert_expiry"], data["notes"], "Y" if request.form.get("verified") == "Y" else "N",
                 datetime.datetime.now(MYT).isoformat(timespec="seconds"), session.get("hr_username"), record_id))
            db.commit()
            return redirect(url_for("training_admin"))
        rec = dict(rec, **{k: request.form.get(k) for k in request.form})
    return render_template("training_form.html", rec=rec, form={}, error=error, emps=[], picked=[], types=TRAINING_TYPES,
                           results=TRAINING_RESULTS, base_options=BASE_OPTIONS, depts=[])


@app.route("/training/<int:record_id>/delete", methods=["POST"])
def training_delete(record_id):
    db = get_db()
    _ensure_training_tables(db)
    rec = db.execute("SELECT * FROM training_records WHERE id=?", (record_id,)).fetchone()
    if rec is not None:
        _training_remove_cert_file(rec["emp_id"], rec["cert_stored"])
        db.execute("DELETE FROM training_records WHERE id=?", (record_id,))
        db.commit()
    return redirect(url_for("training_admin"))


@app.route("/training/verify", methods=["POST"])
def training_verify():
    """Verify one record (record_id) or every record in `ids`."""
    db = get_db()
    _ensure_training_tables(db)
    ids = [int(i) for i in request.form.getlist("ids") if i.isdigit()]
    if ids:
        db.execute(f"UPDATE training_records SET verified='Y' WHERE id IN ({','.join('?' * len(ids))})", ids)
        db.commit()
    back = request.form.get("back") or ""
    return redirect(back if back.startswith("/training") else url_for("training_admin"))


@app.route("/training/<int:record_id>/certificate")
def training_certificate(record_id):
    db = get_db()
    _ensure_training_tables(db)
    rec = db.execute("SELECT * FROM training_records WHERE id=?", (record_id,)).fetchone()
    if rec is None or not rec["cert_stored"]:
        abort(404)
    return send_from_directory(os.path.join(UPLOAD_DIR, rec["emp_id"]), rec["cert_stored"],
                               as_attachment=False, download_name=rec["cert_original"])


@app.route("/ot-report/<int:year>/<int:month>")
def ot_report(year, month):
    """Per-employee OT totals for one payroll month, printable - same
    figures payroll itself reads (attendance_monthly: direct entry, or
    an approved OT Claim's hours once applied), so a still-Pending
    claim isn't counted until it's approved."""
    db = get_db()

    emps = employed_this_month(
        db, year, month,
        select_cols="emp_id, full_name, department, position, ot_approval_required",
    )

    rows = []
    for e in emps:
        totals = db.execute(
            """SELECT COALESCE(ot_hours_1_5,0) AS ot_1_5, COALESCE(ot_hours_2_0,0) AS ot_2_0,
                      COALESCE(ot_hours_3_0,0) AS ot_3_0
               FROM attendance_monthly WHERE emp_id=? AND year=? AND month=?""",
            (e["emp_id"], year, month),
        ).fetchone()
        ot_1_5 = totals["ot_1_5"] if totals else 0
        ot_2_0 = totals["ot_2_0"] if totals else 0
        ot_3_0 = totals["ot_3_0"] if totals else 0
        if ot_1_5 == 0 and ot_2_0 == 0 and ot_3_0 == 0:
            continue
        pending = db.execute(
            "SELECT COUNT(*) AS c FROM ot_claims WHERE emp_id=? AND status='Pending' AND claim_date LIKE ?",
            (e["emp_id"], f"{year:04d}-{month:02d}-%"),
        ).fetchone()["c"]
        rows.append({
            "emp_id": e["emp_id"], "full_name": e["full_name"], "department": e["department"],
            "position": e["position"], "ot_approval_required": e["ot_approval_required"],
            "ot_1_5": ot_1_5, "ot_2_0": ot_2_0, "ot_3_0": ot_3_0,
            "ot_total": ot_1_5 + ot_2_0 + ot_3_0,
            "pending": pending,
        })
    rows.sort(key=lambda r: r["ot_total"], reverse=True)

    pending_rows = []
    pending_totals = db.execute(
        """SELECT oc.emp_id, e.full_name, e.department, e.position,
                  COUNT(*) AS claim_count,
                  COALESCE(SUM(oc.ot_hours_1_5),0) AS ot_1_5,
                  COALESCE(SUM(oc.ot_hours_2_0),0) AS ot_2_0,
                  COALESCE(SUM(oc.ot_hours_3_0),0) AS ot_3_0
           FROM ot_claims oc JOIN employees e ON e.emp_id = oc.emp_id
           WHERE oc.status='Pending' AND oc.claim_date LIKE ?
           GROUP BY oc.emp_id""",
        (f"{year:04d}-{month:02d}-%",),
    ).fetchall()
    for r in pending_totals:
        pending_rows.append({
            "emp_id": r["emp_id"], "full_name": r["full_name"], "department": r["department"],
            "position": r["position"], "claim_count": r["claim_count"],
            "ot_1_5": r["ot_1_5"], "ot_2_0": r["ot_2_0"], "ot_3_0": r["ot_3_0"],
            "ot_total": r["ot_1_5"] + r["ot_2_0"] + r["ot_3_0"],
        })
    pending_rows.sort(key=lambda r: r["ot_total"], reverse=True)

    return render_template("ot_report.html", rows=rows, pending_rows=pending_rows, year=year, month=month)


@app.route("/ot-report/<int:year>/<int:month>/<emp_id>")
def ot_report_individual(year, month, emp_id):
    """One employee's OT, day by day, for a payroll month (emp_id = 'all' gives one page per employee who has
    OT, for printing). Same source as payroll: Daily Attendance rows (an approved OT Claim is written into them)."""
    db = get_db()
    prefix = f"{year:04d}-{month:02d}-%"
    ot_sum = "COALESCE(ot_hours_1_5,0)+COALESCE(ot_hours_2_0,0)+COALESCE(ot_hours_3_0,0)"
    if emp_id == "all":
        ids = [r["emp_id"] for r in db.execute(
            f"SELECT emp_id FROM attendance_daily WHERE date LIKE ? GROUP BY emp_id HAVING SUM({ot_sum}) > 0 ORDER BY emp_id",
            (prefix,)).fetchall()]
    else:
        ids = [emp_id]
    type_labels = {"PH": "Public Holiday", "REST": "Rest Day", "OFF": "Off Day", "WORKED": "Working Day"}
    people = []
    for eid in ids:
        e = db.execute("SELECT emp_id, full_name, department, position FROM employees WHERE emp_id=?", (eid,)).fetchone()
        if e is None:
            abort(404)
        days = db.execute(
            f"""SELECT date, day_type, time_in, time_out, ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_reason
                FROM attendance_daily WHERE emp_id=? AND date LIKE ? AND {ot_sum} > 0 ORDER BY date""",
            (eid, prefix)).fetchall()
        claims = {}
        for c in db.execute(
                """SELECT claim_date, ot_before_start, ot_before_end, ot_start, ot_end, reason
                   FROM ot_claims WHERE emp_id=? AND status='Approved' AND claim_date LIKE ?""", (eid, prefix)).fetchall():
            claims[c["claim_date"]] = c
        rows = []
        for d in days:
            c = claims.get(d["date"])
            windows = []
            if c:
                if c["ot_before_start"] and c["ot_before_end"]:
                    windows.append(f"{c['ot_before_start']}-{c['ot_before_end']}")
                if c["ot_start"] and c["ot_end"]:
                    windows.append(f"{c['ot_start']}-{c['ot_end']}")
            dt = datetime.date.fromisoformat(d["date"])
            label = type_labels.get(d["day_type"], d["day_type"])
            if d["day_type"] == "WORKED" and dt.weekday() == 6:
                label = "Sunday"
            rows.append({
                "date": d["date"], "weekday": dt.strftime("%A"), "day_label": label,
                "time_in": d["time_in"], "time_out": d["time_out"], "ot_window": ", ".join(windows),
                "h15": d["ot_hours_1_5"] or 0, "h20": d["ot_hours_2_0"] or 0, "h30": d["ot_hours_3_0"] or 0,
                "reason": d["ot_reason"] or (c["reason"] if c else "") or "",
            })
        t15, t20, t30 = (round(sum(r[k] for r in rows), 2) for k in ("h15", "h20", "h30"))
        monthly = db.execute(
            f"SELECT {ot_sum} AS t FROM attendance_monthly WHERE emp_id=? AND year=? AND month=?", (eid, year, month)).fetchone()
        people.append({"emp": e, "rows": rows, "t15": t15, "t20": t20, "t30": t30, "total": round(t15 + t20 + t30, 2),
                       "monthly_total": round(monthly["t"], 2) if monthly else 0})
    choices = db.execute(
        f"""SELECT DISTINCT e.emp_id, e.full_name FROM employees e JOIN attendance_daily d ON d.emp_id=e.emp_id
            WHERE d.date LIKE ? AND COALESCE(d.ot_hours_1_5,0)+COALESCE(d.ot_hours_2_0,0)+COALESCE(d.ot_hours_3_0,0) > 0
            ORDER BY e.emp_id""", (prefix,)).fetchall()
    return render_template("ot_report_individual.html", people=people, year=year, month=month,
                           emp_id=emp_id, choices=choices)


# ---------------- HR: Leave Requests Admin ----------------

@app.route("/leave-requests")
def leave_requests_admin():
    db = get_db()
    _ensure_trip_half_day(db)
    _normalise_pending_leave_days(db)
    # An approver (e.g. Mr Kee) only sees requests for employees assigned to
    # them; HR (role='admin') sees everyone - matches "all leave except
    # W001/W002/K002/K003 is under Mr Kee or HR".
    scope_clause = ""
    params = []
    if session.get("hr_role") == "approver":
        scope_clause = "AND e.leave_approver_username=?"
        params.append(session["hr_username"])

    # Movement Notices (business_trips) are unioned in alongside Leave
    # Requests so HR sees everything needing/having had a decision in one
    # place, rather than needing a separate visit to Business Trips. The
    # two tables have different shapes (leave_requests: leave_type/reason/
    # multiple documents; business_trips: notice_type/destination/purpose/
    # a single document) so they're normalized to a common set of columns
    # here; "source" tells the template which document-lookup and
    # approve/reject route to use for that row.
    # A staff "Request Change" flag on their own Approved leave (see
    # portal_leave_request_change) is unioned in as a third source, so HR
    # sees it in the same queue instead of needing a separate page for it.
    # half_day is selected as a plain NULL until the column is migrated in.
    half_col = "lr.half_day" if "half_day" in [
        r[1] for r in db.execute("PRAGMA table_info(leave_requests)").fetchall()
    ] else "NULL"
    change_union = f"""
           UNION ALL
           SELECT 'change' AS source, cr.id, cr.emp_id, e.full_name,
                   'Cancel/Change: ' || lr.leave_type AS type_label,
                   NULL AS destination, lr.start_date, lr.end_date, lr.days, cr.message AS reason,
                   NULL AS supporting_doc_original, NULL AS supporting_doc_stored,
                   cr.submitted_at, {half_col} AS half_day
           FROM leave_change_requests cr
           JOIN leave_requests lr ON lr.id = cr.leave_request_id
           JOIN employees e ON e.emp_id = cr.emp_id
           WHERE cr.status='Pending' {scope_clause}"""
    pending_sql = f"""SELECT 'leave' AS source, lr.id, lr.emp_id, e.full_name, lr.leave_type AS type_label,
                   NULL AS destination, lr.start_date, lr.end_date, lr.days, lr.reason,
                   NULL AS supporting_doc_original, NULL AS supporting_doc_stored,
                   lr.submitted_at, {half_col} AS half_day
           FROM leave_requests lr JOIN employees e ON e.emp_id = lr.emp_id
           WHERE lr.status='Pending' {scope_clause}
           UNION ALL
           SELECT 'trip' AS source, bt.id, bt.emp_id, e.full_name, bt.notice_type AS type_label,
                   bt.destination, bt.start_date, bt.end_date,
                   CASE WHEN bt.half_day IN ('AM','PM') THEN 0.5 ELSE CAST(julianday(bt.end_date) - julianday(bt.start_date) + 1 AS INTEGER) END AS days,
                   bt.purpose AS reason,
                   bt.supporting_doc_original, bt.supporting_doc_stored,
                   bt.submitted_at, CASE bt.half_day WHEN 'AM' THEN 'tAM' WHEN 'PM' THEN 'tPM' END AS half_day
           FROM business_trips bt JOIN employees e ON e.emp_id = bt.emp_id
           WHERE bt.status='Pending' {scope_clause}"""
    try:
        pending = db.execute(
            pending_sql + change_union + " ORDER BY full_name, start_date, submitted_at", params + params + params
        ).fetchall()
    except sqlite3.OperationalError:
        # leave_change_requests not migrated in yet on this deploy.
        pending = db.execute(pending_sql + " ORDER BY full_name, start_date, submitted_at", params + params).fetchall()

    # Reviewed (historical) list is filtered to one month at a time - by the
    # leave's own start_date - defaulting to the current month, rather than
    # showing a whole year (or an arbitrary "last 50" cap) at once.
    today = datetime.date.today()
    year = request.args.get("year", type=int) or today.year
    month = request.args.get("month", type=int)  # 0 = whole year
    if month is None:
        month = today.month
    month_prefix = f"{year:04d}-{month:02d}%" if month else f"{year:04d}-%"
    reviewed = db.execute(
        f"""SELECT 'leave' AS source, lr.id, lr.emp_id, e.full_name, lr.leave_type AS type_label,
                   NULL AS destination, lr.start_date, lr.end_date, lr.days, lr.reason,
                   NULL AS supporting_doc_original, NULL AS supporting_doc_stored,
                   lr.status, lr.reviewed_by, lr.reviewed_at, {half_col} AS half_day
           FROM leave_requests lr JOIN employees e ON e.emp_id = lr.emp_id
           WHERE lr.status!='Pending' AND lr.start_date LIKE ? {scope_clause}
           UNION ALL
           SELECT 'trip' AS source, bt.id, bt.emp_id, e.full_name, bt.notice_type AS type_label,
                   bt.destination, bt.start_date, bt.end_date,
                   CASE WHEN bt.half_day IN ('AM','PM') THEN 0.5 ELSE CAST(julianday(bt.end_date) - julianday(bt.start_date) + 1 AS INTEGER) END AS days,
                   bt.purpose AS reason,
                   bt.supporting_doc_original, bt.supporting_doc_stored,
                   bt.status, bt.reviewed_by, bt.reviewed_at, CASE bt.half_day WHEN 'AM' THEN 'tAM' WHEN 'PM' THEN 'tPM' END AS half_day
           FROM business_trips bt JOIN employees e ON e.emp_id = bt.emp_id
           WHERE bt.status!='Pending' AND bt.start_date LIKE ? {scope_clause}
           ORDER BY 4, 7""",
        # 4, 7 above = full_name, start_date - SQLite needs ordinal position, not name, to ORDER BY a UNION
        [month_prefix] + params + [month_prefix] + params,
    ).fetchall()

    documents_by_request = {}
    for doc in db.execute(
        "SELECT * FROM leave_request_documents ORDER BY uploaded_at"
    ).fetchall():
        documents_by_request.setdefault(doc["leave_request_id"], []).append(doc)

    allowed_ids, flt = _leave_filter_emp_ids(db, request.args)
    if allowed_ids is not None:
        pending = [r for r in pending if r["emp_id"] in allowed_ids]
        reviewed = [r for r in reviewed if r["emp_id"] in allowed_ids]
    if session.get("hr_role") == "approver":
        flt_emps = db.execute("SELECT emp_id, full_name FROM employees WHERE status='Active' AND leave_approver_username=? ORDER BY emp_id",
                              (session["hr_username"],)).fetchall()
    else:
        flt_emps = db.execute("SELECT emp_id, full_name FROM employees WHERE status='Active' ORDER BY emp_id").fetchall()
    flt_depts = [r[0] for r in db.execute("SELECT DISTINCT department FROM employees WHERE status='Active' AND department IS NOT NULL AND department!='' ORDER BY 1").fetchall()]
    flt_qs = {k: v for k, v in flt.items() if v}  # carried through Prev/Next/PDF links
    pending = _with_trip_days(db, pending)
    reviewed = _with_trip_days(db, reviewed)
    return render_template("leave_requests_admin.html", pending=pending, reviewed=reviewed,
                            year=year, month=month, documents_by_request=documents_by_request,
                            flt=flt, flt_qs=flt_qs, flt_emps=flt_emps, flt_depts=flt_depts, base_options=BASE_OPTIONS,
                            trip_docs=_business_trip_extra_docs(db), error=request.args.get("error"))


@app.route("/leave-requests/add", methods=["GET", "POST"])
def hr_add_leave_request():
    """Lets HR key in a leave request on an employee's behalf - e.g. a
    backdated application the employee never submitted themselves.
    Created straight to status='Approved' (HR entering it is treated as
    already agreed), so it's synced onto Attendance immediately, the
    same way approving a normal pending request does."""
    db = get_db()
    error = None
    is_approver = session.get("hr_role") == "approver"
    if is_approver:
        employees = db.execute(
            "SELECT emp_id, full_name FROM employees WHERE status != 'Inactive' AND leave_approver_username=? ORDER BY emp_id",
            (session["hr_username"],),
        ).fetchall()
    else:
        employees = db.execute(
            "SELECT emp_id, full_name FROM employees WHERE status != 'Inactive' ORDER BY emp_id"
        ).fetchall()

    if request.method == "POST":
        emp_id = request.form.get("emp_id", "").strip()
        leave_type = request.form.get("leave_type", "").strip()
        start_date = request.form.get("start_date", "")
        end_date = request.form.get("end_date", "")
        reason = request.form.get("reason", "").strip() or None
        files = [f for f in request.files.getlist("supporting_doc") if f.filename]

        emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
        if emp is None:
            error = "Select a valid employee."
        elif is_approver and emp["leave_approver_username"] != session["hr_username"]:
            error = "You can only enter leave for staff assigned to you."
        else:
            hr_user = db.execute("SELECT full_name FROM hr_users WHERE username=?", (session["hr_username"],)).fetchone()
            reviewer = hr_user["full_name"] if hr_user else session["hr_username"]
            half_day = request.form.get("half_day", "").strip() or None
            if half_day in LEAVE_HALF_DAY_SESSIONS and start_date:
                end_date = start_date
            leave_request_id, error = _validate_and_create_leave_request(
                db, emp_id, leave_type, start_date, end_date, reason, files, "Approved", reviewed_by=reviewer,
                half_day=half_day,
            )
            if error is None:
                leave_request = db.execute("SELECT * FROM leave_requests WHERE id=?", (leave_request_id,)).fetchone()
                _sync_leave_to_attendance(db, leave_request)
                _sync_leave_to_attendance_daily(db, leave_request)
                db.commit()
                sd = datetime.date.fromisoformat(start_date)
                return redirect(url_for("leave_requests_admin", year=sd.year, month=sd.month))

    return render_template("leave_request_add.html", employees=employees, error=error,
                            leave_types=LEAVE_TYPES)


@app.route("/leave-requests/<int:request_id>/reason", methods=["POST"])
def leave_request_set_reason(request_id):
    """HR: add or change the reason text on a leave request (pending or already reviewed), e.g. 'Personal matter'.
    Only the reason text changes - dates, days and status are untouched."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    lr = db.execute("SELECT id FROM leave_requests WHERE id=?", (request_id,)).fetchone()
    if lr is None:
        abort(404)
    reason = (request.form.get("reason") or "").strip()[:300] or None
    db.execute("UPDATE leave_requests SET reason=? WHERE id=?", (reason, request_id))
    db.commit()
    return redirect(request.referrer or url_for("leave_requests_admin"))


@app.route("/leave-requests/<int:request_id>/half-day", methods=["POST"])
def leave_request_set_half_day(request_id):
    """HR: switch a Pending half-day leave between morning off (AM) and afternoon off (PM), so the employee
    doesn't have to apply again. Pending only - an Approved one is already on attendance."""
    if session.get("hr_role") == "approver":
        abort(403)
    half_day = request.form.get("half_day")
    if half_day not in LEAVE_HALF_DAY_SESSIONS:
        abort(400)
    db = get_db()
    lr = db.execute("SELECT * FROM leave_requests WHERE id=?", (request_id,)).fetchone()
    if lr is None:
        abort(404)
    if lr["status"] != "Pending" or not _leave_half_day(lr):
        return redirect(url_for("leave_requests_admin",
                                error="Only a pending half-day request can be changed between morning and afternoon."))
    db.execute("UPDATE leave_requests SET half_day=? WHERE id=? AND status='Pending'", (half_day, request_id))
    db.commit()
    return redirect(url_for("leave_requests_admin"))


@app.route("/business-trips/<int:trip_id>/reason", methods=["POST"])
def business_trip_set_reason(trip_id):
    """HR: add or change the reason (Purpose) on a Movement Notice, e.g. 'Renew Visa'. Only that text changes.
    Training notices are left out - their Purpose carries the course title."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    trip = db.execute("SELECT notice_type FROM business_trips WHERE id=?", (trip_id,)).fetchone()
    if trip is None or trip["notice_type"] == "Training":
        abort(404)
    reason = (request.form.get("reason") or "").strip()[:300] or None
    db.execute("UPDATE business_trips SET purpose=? WHERE id=?", (reason, trip_id))
    db.commit()
    return redirect(request.referrer or url_for("leave_requests_admin"))


@app.route("/business-trips/reason-all", methods=["POST"])
def business_trips_set_reason_all():
    """HR: put the same reason on the pending Unrecorded Leave notices listed on screen (only the ids sent)."""
    if session.get("hr_role") == "approver":
        abort(403)
    db = get_db()
    reason = (request.form.get("reason") or "").strip()[:300]
    ids = [int(x) for x in request.form.getlist("trip_id") if x.isdigit()]
    if reason and ids:
        marks = ",".join("?" * len(ids))
        db.execute(
            f"""UPDATE business_trips SET purpose=? WHERE id IN ({marks}) AND status='Pending'
                AND notice_type='Unrecorded Leave'""", (reason, *ids))
        db.commit()
    return redirect(request.referrer or url_for("leave_requests_admin"))


@app.route("/leave-requests/<int:request_id>/delete", methods=["POST"])
def delete_leave_request(request_id):
    """HR-only: removes a leave request record entirely (e.g. test/bad
    data), rather than just changing its status. If it was Approved,
    _unsync_deleted_leave_request undoes what approving it had already
    added to attendance_daily/attendance_monthly - previously this route
    left those days stranded on the monthly total forever (see that
    function's docstring)."""
    if session.get("hr_role") != "admin":
        abort(403)
    db = get_db()
    leave_request = db.execute("SELECT * FROM leave_requests WHERE id=?", (request_id,)).fetchone()
    db.execute("DELETE FROM leave_request_documents WHERE leave_request_id=?", (request_id,))
    db.execute("DELETE FROM leave_requests WHERE id=?", (request_id,))
    if leave_request is not None and leave_request["status"] == "Approved":
        _unsync_deleted_leave_request(db, leave_request)
    db.commit()
    return redirect(url_for("leave_requests_admin"))


@app.route("/hr/delete-leave-request", methods=["POST"])
def hr_delete_leave_request():
    """Reusable one-off tool: deletes one leave_requests row by id, same
    as the session-gated delete_leave_request route above (including the
    Approved-request reversal), for use when there's no HR login session
    to act through - e.g. deleting a confirmed duplicate submission found
    while investigating data directly. POST fields: token, request_id,
    dry_run (optional, "1" = report the row found and change nothing)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    try:
        request_id = int(request.form.get("request_id", ""))
    except ValueError:
        return "ERROR - request_id must be a number", 400
    dry_run = request.form.get("dry_run") == "1"
    db = get_db()
    leave_request = db.execute(
        """SELECT lr.*, e.full_name FROM leave_requests lr JOIN employees e ON e.emp_id = lr.emp_id
           WHERE lr.id=?""",
        (request_id,),
    ).fetchone()
    if leave_request is None:
        return f"ERROR - no leave_requests row with id {request_id}", 404
    summary = (
        f"#{request_id}: {leave_request['emp_id']} ({leave_request['full_name']}) "
        f"{leave_request['leave_type']} {leave_request['start_date']} to {leave_request['end_date']} "
        f"({leave_request['days']} day(s)), status={leave_request['status']}"
    )
    if dry_run:
        return f"DRY RUN - nothing changed. Would delete {summary}.", 200
    db.execute("DELETE FROM leave_request_documents WHERE leave_request_id=?", (request_id,))
    db.execute("DELETE FROM leave_requests WHERE id=?", (request_id,))
    if leave_request["status"] == "Approved":
        _unsync_deleted_leave_request(db, leave_request)
    db.commit()
    return f"OK - deleted {summary}.", 200


@app.route("/leave-requests/document/<int:doc_id>")
def leave_request_document(doc_id):
    db = get_db()
    doc = db.execute(
        """SELECT lrd.*, lr.emp_id, e.leave_approver_username FROM leave_request_documents lrd
           JOIN leave_requests lr ON lr.id = lrd.leave_request_id
           JOIN employees e ON e.emp_id = lr.emp_id WHERE lrd.id=?""",
        (doc_id,),
    ).fetchone()
    if doc is None:
        abort(404)
    if session.get("hr_role") == "approver" and doc["leave_approver_username"] != session["hr_username"]:
        abort(403)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, doc["emp_id"]), doc["stored_name"],
        as_attachment=False, download_name=doc["original_name"],
    )


@app.route("/leave-requests/<int:request_id>/documents.pdf")
def leave_request_documents_pdf(request_id):
    """All the supporting documents of one leave request in a single PDF (each photo / scan on its own page, PDFs
    appended as they are) - to save, print or file with the employee's records."""
    db = get_db()
    lr = db.execute(
        """SELECT lr.*, e.leave_approver_username, e.full_name FROM leave_requests lr
           JOIN employees e ON e.emp_id = lr.emp_id WHERE lr.id=?""", (request_id,)).fetchone()
    if lr is None:
        abort(404)
    if session.get("hr_role") == "approver" and lr["leave_approver_username"] != session["hr_username"]:
        abort(403)
    docs = db.execute("SELECT * FROM leave_request_documents WHERE leave_request_id=? ORDER BY id", (request_id,)).fetchall()
    writer = PdfWriter()
    for d in docs:
        path = os.path.join(UPLOAD_DIR, lr["emp_id"], d["stored_name"])
        if not os.path.exists(path):
            continue
        ext = d["stored_name"].rsplit(".", 1)[-1].lower()
        try:
            if ext == "pdf":
                for page in PdfReader(path).pages:
                    writer.add_page(page)
            elif ext in ("jpg", "jpeg", "png"):
                for page in PdfReader(io.BytesIO(_image_to_pdf_page_bytes(path))).pages:
                    writer.add_page(page)
        except Exception:
            continue
    if len(writer.pages) == 0:
        return "There is no PDF-able document (PDF, JPG or PNG) on this leave request.", 404
    out = io.BytesIO()
    writer.write(out)
    out.seek(0)
    name = "{}_{}_{}_{}".format(lr["emp_id"], lr["leave_type"].replace(" ", ""), lr["start_date"], lr["end_date"])
    return send_file(out, mimetype="application/pdf", as_attachment=True, download_name=f"{name}_documents.pdf")


@app.route("/leave-requests/<int:request_id>/document/add", methods=["POST"])
def leave_request_document_add(request_id):
    """HR-side equivalent of portal_leave_document_add - lets HR/the
    approver attach further supporting document(s) on an employee's
    behalf (e.g. a physical MC handed in and scanned), without the
    employee needing to log into the Staff Portal themselves. Same
    still-Pending restriction and approver scope check as reviewing."""
    db = get_db()
    lr = db.execute(
        """SELECT lr.*, e.leave_approver_username FROM leave_requests lr
           JOIN employees e ON e.emp_id = lr.emp_id WHERE lr.id=? AND lr.status='Pending'""",
        (request_id,),
    ).fetchone()
    if lr is None:
        abort(404)
    if session.get("hr_role") == "approver" and lr["leave_approver_username"] != session["hr_username"]:
        abort(403)
    files = [f for f in request.files.getlist("supporting_doc") if f.filename]
    if not files:
        return redirect(url_for("leave_requests_admin"))
    for f in files:
        original_name = secure_filename(f.filename)
        ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
        if ext not in ALLOWED_DOC_EXTENSIONS:
            continue
        emp_dir = os.path.join(UPLOAD_DIR, lr["emp_id"])
        os.makedirs(emp_dir, exist_ok=True)
        stored_name = f"{uuid.uuid4().hex}_{original_name}"
        f.save(os.path.join(emp_dir, stored_name))
        db.execute(
            """INSERT INTO leave_request_documents (leave_request_id, original_name, stored_name, uploaded_at)
               VALUES (?,?,?,?)""",
            (request_id, original_name, stored_name, datetime.datetime.now().isoformat(timespec="seconds")),
        )
    db.commit()
    return redirect(url_for("leave_requests_admin"))


LEAVE_TYPE_TO_ATTENDANCE_COLUMN = {
    "Annual Leave": "al_days",
    "Medical Leave": "mc_days",
    "Hospitalisation Leave": "hl_days",
    "Unpaid Leave": "ul_days",
    # No dedicated columns for these - attendance_monthly.other_paid_leave
    # is documented as "PL + EL" (Paid Leave + Emergency Leave), which
    # covers all of these: paid, but doesn't touch the AL balance.
    "Maternity/Paternity Leave": "other_paid_leave",
    "Emergency Leave": "other_paid_leave",
    "School Personal Leave": "other_paid_leave",
}
LEAVE_TYPE_TO_DAY_TYPE = {
    "Annual Leave": "AL",
    "Medical Leave": "MC",
    "Hospitalisation Leave": "HL",
    "Unpaid Leave": "UL",
    "Maternity/Paternity Leave": "OTHER_PAID",
    "Emergency Leave": "OTHER_PAID",
    "School Personal Leave": "OTHER_PAID",
}


def _leave_half_day(leave_request):
    """'AM'/'PM' if this leave_requests row is a half-day request, else None
    (also None on a database without the half_day column yet)."""
    if "half_day" not in leave_request.keys():
        return None
    return leave_request["half_day"] if leave_request["half_day"] in LEAVE_HALF_DAY_SESSIONS else None


def _half_day_other_type_conflict(db, leave_request_id, emp_id, leave_type, date_str):
    """True if a DIFFERENT approved leave request (another leave type)
    already covers this date - a half-day marker on attendance_daily can
    only name one leave type, so e.g. AL in the morning + MC in the
    afternoon of the same day has to be sorted out by HR, not synced."""
    try:
        return db.execute(
            """SELECT 1 FROM leave_requests WHERE emp_id=? AND status='Approved' AND leave_type!=?
               AND start_date<=? AND end_date>=? AND id!=?""",
            (emp_id, leave_type, date_str, date_str, leave_request_id or 0),
        ).fetchone() is not None
    except sqlite3.OperationalError:
        return False


def _sync_half_day_to_attendance_daily(db, emp_id, date_str, day_type, session_half):
    """Marks one date as half leave (day_type = AL/MC/HL/UL/OTHER_PAID,
    session_half = AM/PM) while keeping it a WORKED day, so Time In/Out,
    meal/CEWI and OT already on it survive. A date with no row yet gets a
    bare WORKED row (times left for HR/clock-in to fill). If the other
    half of the same date is already approved leave of the same type, the
    two halves become one full leave day. A date that's already something
    other than WORKED (holiday, rest day, full leave) is left alone."""
    row = db.execute("SELECT * FROM attendance_daily WHERE emp_id=? AND date=?", (emp_id, date_str)).fetchone()
    if row is None:
        db.execute(
            """INSERT INTO attendance_daily (emp_id, date, day_type, meal_allowance_flag, cewi_flag,
                   ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, half_leave_type, half_leave_session)
               VALUES (?,?,'WORKED','N','N',0,0,0,?,?)""",
            (emp_id, date_str, day_type, session_half),
        )
        return
    if row["day_type"] != "WORKED":
        return
    existing_half = _half_leave_type(row)
    if existing_half == day_type and row["half_leave_session"] != session_half:
        _sync_days_to_attendance_daily(db, emp_id, date_str, date_str, day_type)  # both halves = full day
        return
    db.execute(
        "UPDATE attendance_daily SET half_leave_type=?, half_leave_session=? WHERE emp_id=? AND date=?",
        (day_type, session_half, emp_id, date_str),
    )


# Leave that is counted in WORKING days: the employee's Rest / Off days (from the Work Pattern, Sundays) and the base's
# public holidays inside the range are not leave days. Unpaid Leave stays on calendar days (payroll deducts it that way).
WORKING_DAY_LEAVE_TYPES = {"Annual Leave", "Medical Leave", "Hospitalisation Leave", "Maternity/Paternity Leave",
                           "Emergency Leave", "School Personal Leave"}


def _leave_working_dates(db, emp_id, start_date, end_date):
    """ISO dates in [start_date, end_date] that are working days for this employee: not a Sunday / Rest / Off day of
    their Work Pattern, not a public holiday of their base, and not already saved as REST / OFF / PH."""
    emp = db.execute("SELECT work_pattern, base FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    pattern = emp["work_pattern"] if emp else None
    base = (emp["base"] if emp else None) or "MY"
    holidays = {r["date"] for r in db.execute(
        "SELECT date FROM public_holidays WHERE state=? AND date BETWEEN ? AND ?", (base, start_date, end_date)).fetchall()}
    saved = {r["date"]: r["day_type"] for r in db.execute(
        "SELECT date, day_type FROM attendance_daily WHERE emp_id=? AND date BETWEEN ? AND ?", (emp_id, start_date, end_date)).fetchall()}
    out = []
    day, end = datetime.date.fromisoformat(start_date), datetime.date.fromisoformat(end_date)
    while day <= end:
        iso = day.isoformat()
        kind = saved.get(iso)
        if kind in ("REST", "OFF", "PH"):
            pass
        elif kind is None and _default_day_type_for_pattern(pattern, day.weekday(), is_holiday=(iso in holidays)) != "WORKED":
            pass
        else:
            out.append(iso)
        day += datetime.timedelta(days=1)
    return out


def _trip_dates(db, emp_id, notice_type, start_date, end_date):
    """The dates a whole-day Movement Notice counts and records: the paid types (Unrecorded Leave, Home Leave) take
    working days only, like paid leave; Business Trip / Out-Duty / Training keep every calendar day."""
    if notice_type in PAID_TRIP_NOTICE_TYPES:
        return _leave_working_dates(db, emp_id, start_date, end_date)
    start, end = datetime.date.fromisoformat(start_date), datetime.date.fromisoformat(end_date)
    return [(start + datetime.timedelta(days=i)).isoformat() for i in range((end - start).days + 1)]


def _with_trip_days(db, rows, type_key="type_label"):
    """Rows for a list or report, with 'days' of each whole-day paid Movement Notice changed to its working days.
    Leave requests and half days pass through untouched."""
    out = []
    for r in rows:
        r = dict(r)
        if r[type_key] in PAID_TRIP_NOTICE_TYPES and r["days"] != 0.5:
            r["days"] = len(_leave_working_dates(db, r["emp_id"], r["start_date"], r["end_date"]))
        out.append(r)
    return out


def _leave_day_count(db, emp_id, args):
    """What the application screen shows while dates are being picked - counted exactly as saving the request will."""
    leave_type, start, end = args.get("type", ""), args.get("start", ""), args.get("end", "")
    try:
        d0, d1 = datetime.date.fromisoformat(start), datetime.date.fromisoformat(end)
    except ValueError:
        return {"error": "dates"}
    if d1 < d0 or (d1 - d0).days > 366:
        return {"error": "range"}
    total = (d1 - d0).days + 1
    working_only = leave_type in WORKING_DAY_LEAVE_TYPES
    days = len(_leave_working_dates(db, emp_id, start, end)) if working_only else total
    out = {"days": days, "calendar": total, "working_only": working_only}
    if leave_type == "Annual Leave":
        left = _al_days_available(db, emp_id, d0.year)
        if left is not None:
            out.update(al_left=max(left, 0), year=d0.year)
    return out


@app.route("/portal/leave/day-count")
@portal_login_required
def portal_leave_day_count():
    db = get_db()
    return jsonify(_leave_day_count(db, current_portal_employee(db)["emp_id"], request.args))


@app.route("/leave-requests/day-count")
def hr_leave_day_count():
    db = get_db()
    emp = db.execute("SELECT emp_id, leave_approver_username FROM employees WHERE emp_id=?",
                     (request.args.get("emp_id", ""),)).fetchone()
    if emp is None:
        return jsonify({"error": "employee"})
    if session.get("hr_role") == "approver" and emp["leave_approver_username"] != session["hr_username"]:
        abort(403)
    return jsonify(_leave_day_count(db, emp["emp_id"], request.args))


def _leave_request_dates(db, lr):
    """The dates a (whole-day) leave request really takes: working days only for the paid leave types - except a request
    approved before this rule existed (its days equal the calendar days), which keeps what was recorded."""
    start, end = datetime.date.fromisoformat(lr["start_date"]), datetime.date.fromisoformat(lr["end_date"])
    all_dates = [(start + datetime.timedelta(days=i)).isoformat() for i in range((end - start).days + 1)]
    if lr["leave_type"] not in WORKING_DAY_LEAVE_TYPES:
        return all_dates
    working = _leave_working_dates(db, lr["emp_id"], lr["start_date"], lr["end_date"])
    if (lr["days"] or 0) == len(all_dates) and len(working) != len(all_dates) and lr["status"] == "Approved":
        return all_dates
    return working


def _normalise_pending_leave_days(db):
    """Pending requests keep their days in step with the working-days rule (a request typed before the rule existed
    still says the calendar count). Safe to repeat."""
    changed = 0
    for lr in db.execute("SELECT * FROM leave_requests WHERE status='Pending'").fetchall():
        if lr["leave_type"] not in WORKING_DAY_LEAVE_TYPES or _leave_half_day(lr):
            continue
        wd = _leave_working_dates(db, lr["emp_id"], lr["start_date"], lr["end_date"])
        if wd and len(wd) != (lr["days"] or 0):
            db.execute("UPDATE leave_requests SET days=? WHERE id=?", (float(len(wd)), lr["id"]))
            changed += 1
    if changed:
        db.commit()
    return changed


def _sync_days_to_attendance_daily(db, emp_id, start_date, end_date, day_type, dates=None):
    """Writes day_type onto Attendance Daily (day-by-day view) for every day
    in [start_date, end_date] so an approved absence doesn't look
    unrecorded there. Must never touch attendance_monthly itself - many
    days legitimately have no daily row at all, so recomputing monthly
    from daily rows here would undercount days that aren't leave and
    aren't yet entered."""
    if dates is None:
        start = datetime.date.fromisoformat(start_date)
        end = datetime.date.fromisoformat(end_date)
        dates = [(start + datetime.timedelta(days=i)).isoformat() for i in range((end - start).days + 1)]
    for iso in dates:
        db.execute(
            """INSERT INTO attendance_daily (emp_id, date, day_type, time_in, time_out,
                   meal_allowance_flag, cewi_flag, ot_hours_1_5, ot_hours_2_0, ot_hours_3_0)
               VALUES (?,?,?,NULL,NULL,'N','N',0,0,0)
               ON CONFLICT(emp_id, date) DO UPDATE SET
                   day_type=excluded.day_type, time_in=NULL, time_out=NULL,
                   meal_allowance_flag='N', cewi_flag='N', ot_hours_1_5=0, ot_hours_2_0=0, ot_hours_3_0=0""",
            (emp_id, iso, day_type),
        )
        try:  # a whole-day status replaces any half-day marker on that date
            db.execute(
                "UPDATE attendance_daily SET half_leave_type=NULL, half_leave_session=NULL WHERE emp_id=? AND date=?",
                (emp_id, iso),
            )
        except sqlite3.OperationalError:
            pass  # half-day columns not migrated in yet


def _sync_days_to_attendance_monthly(db, emp_id, start_date, end_date, column, weight=1.0, dates=None):
    """Adds days in [start_date, end_date] onto attendance_monthly's
    `column`, split across whichever month(s) the range actually falls
    in, so HR doesn't have to re-enter the same days by hand on the
    Attendance page. Adds to whatever's already there for that month
    rather than overwriting it, since other days may already be
    recorded."""
    start = datetime.date.fromisoformat(start_date)
    end = datetime.date.fromisoformat(end_date)
    if dates is None:
        dates = [(start + datetime.timedelta(days=i)).isoformat() for i in range((end - start).days + 1)]

    days_per_month = {}
    for iso in dates:
        key = (int(iso[:4]), int(iso[5:7]))
        days_per_month[key] = days_per_month.get(key, 0) + 1

    for (year, month), count in days_per_month.items():
        _assert_payroll_open(db, emp_id, year, month)
        db.execute(
            f"""INSERT INTO attendance_monthly (emp_id, year, month, {column})
                VALUES (?,?,?,?)
                ON CONFLICT(emp_id, year, month) DO UPDATE SET
                    {column} = {column} + excluded.{column}""",
            (emp_id, year, month, count * weight),
        )
        # Days Worked, Meal Eligible Days, and CEWI Eligible Days all need
        # to drop when leave is added, or the employee ends up credited for
        # days off as if they were fully worked (and allowance-eligible).
        # Recompute all three from Working Days in Month minus every
        # leave/absence type on file, rather than just decrementing, so
        # they stay correct even if this runs more than once or attendance
        # was edited independently.
        row = db.execute(
            """SELECT working_days_in_month, al_days, mc_days, hl_days,
                      ul_days, other_paid_leave, absent_days
               FROM attendance_monthly WHERE emp_id=? AND year=? AND month=?""",
            (emp_id, year, month),
        ).fetchone()
        total_leave = sum(
            row[k] or 0 for k in
            ("al_days", "mc_days", "hl_days", "ul_days", "other_paid_leave", "absent_days")
        )
        recomputed_days = max((row["working_days_in_month"] or 0) - total_leave, 0)
        # CEWI is for full working days only: each approved half-day leave
        # takes its whole day (not just half) out of the CEWI days.
        try:
            half_n = db.execute(
                """SELECT COUNT(*) FROM leave_requests WHERE emp_id=? AND status='Approved'
                   AND half_day IS NOT NULL AND start_date LIKE ?""",
                (emp_id, f"{year:04d}-{month:02d}-%"),
            ).fetchone()[0]
        except sqlite3.OperationalError:
            half_n = 0
        # Meal allowance is full days only too, same as CEWI.
        cewi_days = max(recomputed_days - 0.5 * half_n, 0)
        db.execute(
            """UPDATE attendance_monthly SET days_worked=?, meal_eligible_days=?, cewi_eligible_days=?
               WHERE emp_id=? AND year=? AND month=?""",
            (recomputed_days, cewi_days, cewi_days, emp_id, year, month),
        )


def _sync_leave_to_attendance_daily(db, leave_request):
    day_type = LEAVE_TYPE_TO_DAY_TYPE.get(leave_request["leave_type"])
    if day_type is None:
        return
    half = _leave_half_day(leave_request)
    if half:
        _sync_half_day_to_attendance_daily(db, leave_request["emp_id"], leave_request["start_date"], day_type, half)
        return
    _sync_days_to_attendance_daily(
        db, leave_request["emp_id"], leave_request["start_date"], leave_request["end_date"], day_type,
        dates=_leave_request_dates(db, leave_request),
    )


def _sync_leave_to_attendance(db, leave_request):
    column = LEAVE_TYPE_TO_ATTENDANCE_COLUMN.get(leave_request["leave_type"])
    if column is None:
        return  # unrecognized leave type - nothing to sync
    _sync_days_to_attendance_monthly(
        db, leave_request["emp_id"], leave_request["start_date"], leave_request["end_date"], column,
        weight=0.5 if _leave_half_day(leave_request) else 1.0,
        dates=None if _leave_half_day(leave_request) else _leave_request_dates(db, leave_request),
    )


@app.route("/leave-requests/<int:request_id>/review", methods=["POST"])
def review_leave_request(request_id):
    db = get_db()
    decision = request.form.get("decision")
    if decision not in ("Approved", "Rejected"):
        return "Invalid decision", 400
    notes = request.form.get("review_notes") or None
    leave_request = db.execute(
        """SELECT lr.*, e.leave_approver_username FROM leave_requests lr
           JOIN employees e ON e.emp_id = lr.emp_id WHERE lr.id=?""",
        (request_id,),
    ).fetchone()
    if leave_request is None:
        return "Leave request not found", 404
    if session.get("hr_role") == "approver" and leave_request["leave_approver_username"] != session["hr_username"]:
        abort(403)
    if decision == "Approved" and leave_request["leave_type"] in WORKING_DAY_LEAVE_TYPES and not _leave_half_day(leave_request):
        _wd = _leave_working_dates(db, leave_request["emp_id"], leave_request["start_date"], leave_request["end_date"])
        if not _wd:
            return redirect(url_for("leave_requests_admin",
                                    error=f"{leave_request['emp_id']}: every day in this range is a Rest / Off day or public holiday - nothing to approve."))
        if len(_wd) != (leave_request["days"] or 0):
            db.execute("UPDATE leave_requests SET days=? WHERE id=?", (float(len(_wd)), request_id))
            leave_request = db.execute(
                """SELECT lr.*, e.leave_approver_username FROM leave_requests lr
                   JOIN employees e ON e.emp_id = lr.emp_id WHERE lr.id=?""", (request_id,)).fetchone()
    if decision == "Approved" and _approved_leave_overlaps(
        db, leave_request["emp_id"], leave_request["leave_type"], leave_request["start_date"], leave_request["end_date"],
        _leave_half_day(leave_request),
    ):
        return redirect(url_for(
            "leave_requests_admin",
            error=f"{leave_request['emp_id']} already has an Approved {leave_request['leave_type']} request "
                  "overlapping these dates - check the existing one before approving this as well.",
        ))
    if decision == "Approved" and _leave_half_day(leave_request) and _half_day_other_type_conflict(
        db, request_id, leave_request["emp_id"], leave_request["leave_type"], leave_request["start_date"]
    ):
        return redirect(url_for(
            "leave_requests_admin",
            error=f"{leave_request['emp_id']} already has another type of leave approved on "
                  f"{leave_request['start_date']} - a half-day can't be combined with it automatically.",
        ))
    if decision == "Approved" and leave_request["leave_type"] == "Annual Leave":
        over = _al_over_balance_message(db, leave_request["emp_id"], leave_request["start_date"],
                                        leave_request["days"] or 0, exclude_request_id=request_id)
        if over:
            return redirect(url_for("leave_requests_admin",
                                    error=f"{leave_request['emp_id']}: " + over.replace("ask HR if you think your balance is wrong",
                                                                                         "credit days on the AL Adjustment Log first")))
    # Reviewer is derived from who's actually logged in, not typed by hand -
    # ties every decision to a real account now that HR/approver logins exist.
    hr_user = db.execute("SELECT full_name FROM hr_users WHERE username=?", (session["hr_username"],)).fetchone()
    reviewer = hr_user["full_name"] if hr_user else session["hr_username"]
    db.execute(
        """UPDATE leave_requests SET status=?, reviewed_by=?, reviewed_at=?, review_notes=?
           WHERE id=?""",
        (decision, reviewer, datetime.datetime.now().isoformat(timespec="seconds"), notes, request_id),
    )
    if decision == "Approved":
        _sync_leave_to_attendance(db, leave_request)
        _sync_leave_to_attendance_daily(db, leave_request)
    db.commit()
    return redirect(url_for("leave_requests_admin"))


# ---------------- HR: Business Trips Admin ----------------

@app.route("/business-trips")
def business_trips_admin():
    db = get_db()
    _ensure_trip_half_day(db)
    # An approver (e.g. Mr Kee) only sees notices for employees assigned to
    # them as Leave Approver - reuses that same assignment rather than a
    # separate one, since it's the same "who's this person's supervisor"
    # relationship. HR (role='admin') sees everyone.
    scope_clause = ""
    params = []
    if session.get("hr_role") == "approver":
        scope_clause = "AND e.leave_approver_username=?"
        params.append(session["hr_username"])
    pending = db.execute(
        f"""SELECT bt.*, e.full_name,
                   CASE WHEN bt.half_day IN ('AM','PM') THEN 0.5 ELSE CAST(julianday(bt.end_date) - julianday(bt.start_date) + 1 AS INTEGER) END AS days
           FROM business_trips bt
           JOIN employees e ON e.emp_id = bt.emp_id
           WHERE bt.status='Pending' {scope_clause} ORDER BY bt.submitted_at""",
        params,
    ).fetchall()
    reviewed = db.execute(
        f"""SELECT bt.*, e.full_name,
                   CASE WHEN bt.half_day IN ('AM','PM') THEN 0.5 ELSE CAST(julianday(bt.end_date) - julianday(bt.start_date) + 1 AS INTEGER) END AS days
           FROM business_trips bt
           JOIN employees e ON e.emp_id = bt.emp_id
           WHERE bt.status!='Pending' {scope_clause} ORDER BY bt.reviewed_at DESC LIMIT 50""",
        params,
    ).fetchall()
    pending = _with_trip_days(db, pending, "notice_type")
    reviewed = _with_trip_days(db, reviewed, "notice_type")
    return render_template("business_trips_admin.html", pending=pending, reviewed=reviewed,
                            trip_docs=_business_trip_extra_docs(db))


@app.route("/business-trips/<int:trip_id>/document")
def business_trip_document(trip_id):
    db = get_db()
    trip = db.execute("SELECT * FROM business_trips WHERE id=?", (trip_id,)).fetchone()
    if trip is None or not trip["supporting_doc_stored"]:
        abort(404)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, trip["emp_id"]), trip["supporting_doc_stored"],
        as_attachment=False, download_name=trip["supporting_doc_original"],
    )


def _ensure_business_trip_documents_table(db):
    """Further supporting documents for a Movement Notice, on top of the
    single one the employee attaches when submitting (which stays in
    business_trips.supporting_doc_stored). Created on demand rather than
    only via hr_migrate_schema so the live deploy picks it up without a
    separate migrate call - CREATE TABLE IF NOT EXISTS is a no-op after."""
    db.execute("""CREATE TABLE IF NOT EXISTS business_trip_documents (
        id INTEGER PRIMARY KEY AUTOINCREMENT, business_trip_id INTEGER NOT NULL REFERENCES business_trips(id),
        original_name TEXT NOT NULL, stored_name TEXT NOT NULL, uploaded_at TEXT NOT NULL)""")


def _business_trip_extra_docs(db):
    """{business_trip_id: [doc rows]} for every Movement Notice's extra documents."""
    _ensure_business_trip_documents_table(db)
    docs = {}
    for doc in db.execute("SELECT * FROM business_trip_documents ORDER BY uploaded_at").fetchall():
        docs.setdefault(doc["business_trip_id"], []).append(doc)
    return docs


@app.route("/business-trips/document/<int:doc_id>")
def business_trip_extra_document(doc_id):
    db = get_db()
    _ensure_business_trip_documents_table(db)
    doc = db.execute(
        """SELECT btd.*, bt.emp_id, e.leave_approver_username FROM business_trip_documents btd
           JOIN business_trips bt ON bt.id = btd.business_trip_id
           JOIN employees e ON e.emp_id = bt.emp_id WHERE btd.id=?""",
        (doc_id,),
    ).fetchone()
    if doc is None:
        abort(404)
    if session.get("hr_role") == "approver" and doc["leave_approver_username"] != session["hr_username"]:
        abort(403)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, doc["emp_id"]), doc["stored_name"],
        as_attachment=False, download_name=doc["original_name"],
    )


@app.route("/business-trips/<int:trip_id>/document/add", methods=["POST"])
def business_trip_document_add(trip_id):
    """Movement Notice equivalent of leave_request_document_add - lets
    HR/the approver attach more supporting documents (e.g. flight tickets,
    a second page) to a still-Pending notice. Returns to whichever page
    the upload came from (Leave Requests or Business Trips)."""
    db = get_db()
    trip = db.execute(
        """SELECT bt.*, e.leave_approver_username FROM business_trips bt
           JOIN employees e ON e.emp_id = bt.emp_id WHERE bt.id=? AND bt.status='Pending'""",
        (trip_id,),
    ).fetchone()
    if trip is None:
        abort(404)
    if session.get("hr_role") == "approver" and trip["leave_approver_username"] != session["hr_username"]:
        abort(403)
    back = url_for("business_trips_admin") if request.form.get("back") == "business_trips" else url_for("leave_requests_admin")
    files = [f for f in request.files.getlist("supporting_doc") if f.filename]
    if not files:
        return redirect(back)
    _ensure_business_trip_documents_table(db)
    for f in files:
        original_name = secure_filename(f.filename)
        ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
        if ext not in ALLOWED_DOC_EXTENSIONS:
            continue
        emp_dir = os.path.join(UPLOAD_DIR, trip["emp_id"])
        os.makedirs(emp_dir, exist_ok=True)
        stored_name = f"{uuid.uuid4().hex}_{original_name}"
        f.save(os.path.join(emp_dir, stored_name))
        db.execute(
            """INSERT INTO business_trip_documents (business_trip_id, original_name, stored_name, uploaded_at)
               VALUES (?,?,?,?)""",
            (trip_id, original_name, stored_name, datetime.datetime.now().isoformat(timespec="seconds")),
        )
    db.commit()
    return redirect(back)


@app.route("/business-trips/<int:trip_id>/review", methods=["POST"])
def review_business_trip(trip_id):
    db = get_db()
    decision = request.form.get("decision")
    if decision not in ("Approved", "Rejected"):
        return "Invalid decision", 400
    notes = request.form.get("review_notes") or None
    trip = db.execute(
        """SELECT bt.*, e.leave_approver_username FROM business_trips bt
           JOIN employees e ON e.emp_id = bt.emp_id WHERE bt.id=?""",
        (trip_id,),
    ).fetchone()
    if trip is None:
        return "Business trip not found", 404
    if session.get("hr_role") == "approver" and trip["leave_approver_username"] != session["hr_username"]:
        abort(403)
    hr_user = db.execute("SELECT full_name FROM hr_users WHERE username=?", (session["hr_username"],)).fetchone()
    reviewer = hr_user["full_name"] if hr_user else session["hr_username"]
    db.execute(
        """UPDATE business_trips SET status=?, reviewed_by=?, reviewed_at=?, review_notes=?
           WHERE id=?""",
        (decision, reviewer, datetime.datetime.now().isoformat(timespec="seconds"), notes, trip_id),
    )
    if decision == "Approved" and trip["notice_type"] in PAID_TRIP_NOTICE_TYPES:
        # Unrecorded Leave explains an attendance gap after the fact; Home
        # Leave (Malaysia) is a planned trip home for an overseas-assignment
        # staff member. Both are recorded as Other Paid Leave (paid, not
        # deducted from AL/UL), same bucket as Maternity/Paternity and
        # Emergency Leave.
        # Working days only - Rest / Off days and public holidays are not leave days.
        dates = _trip_dates(db, trip["emp_id"], trip["notice_type"], trip["start_date"], trip["end_date"])
        _sync_days_to_attendance_monthly(db, trip["emp_id"], trip["start_date"], trip["end_date"], "other_paid_leave",
                                         dates=dates)
        _sync_days_to_attendance_daily(db, trip["emp_id"], trip["start_date"], trip["end_date"], "OTHER_PAID",
                                       dates=dates)
    db.commit()
    if decision == "Approved" and trip["notice_type"] == "Training":
        _training_from_notice(db, trip_id)
    return redirect(url_for("business_trips_admin"))


def _paid_notice_overlaps(db, emp_id, start_date, end_date, exclude_id=None):
    """True if another Approved paid Movement Notice (Unrecorded Leave / Home
    Leave) for this employee overlaps the dates - the same double-counting
    guard _approved_leave_overlaps gives leave, since each approval adds its
    days onto the monthly Other Paid Leave total."""
    marks = ",".join("?" * len(PAID_TRIP_NOTICE_TYPES))
    return db.execute(
        f"""SELECT 1 FROM business_trips WHERE emp_id=? AND status='Approved'
            AND notice_type IN ({marks}) AND start_date<=? AND end_date>=? AND id!=?""",
        (emp_id, *PAID_TRIP_NOTICE_TYPES, end_date, start_date, exclude_id or 0),
    ).fetchone() is not None


@app.route("/business-trips/add", methods=["GET", "POST"])
def hr_add_business_trip():
    """Lets HR key in a Movement Notice (Business Trip, Out-Duty, Training,
    Unrecorded Leave, Home Leave) on an employee's behalf. Saved straight to
    'Approved' (HR entering it is treated as already agreed); the paid types
    (Unrecorded Leave, Home Leave) are recorded onto Attendance immediately,
    exactly as approving a submitted one does. Unrecorded Leave still needs a
    supporting document, same as the portal."""
    db = get_db()
    _ensure_trip_half_day(db)
    error = None
    is_approver = session.get("hr_role") == "approver"
    if is_approver:
        employees = db.execute(
            "SELECT emp_id, full_name FROM employees WHERE status != 'Inactive' AND leave_approver_username=? ORDER BY emp_id",
            (session["hr_username"],),
        ).fetchall()
    else:
        employees = db.execute(
            "SELECT emp_id, full_name FROM employees WHERE status != 'Inactive' ORDER BY emp_id"
        ).fetchall()

    if request.method == "POST":
        emp_id = request.form.get("emp_id", "").strip()
        notice_type = request.form.get("notice_type") or "Business Trip"
        if notice_type not in SELECTABLE_TRIP_TYPES:
            notice_type = "Business Trip"
        destination = request.form.get("destination", "").strip()
        start_date = request.form.get("start_date", "")
        end_date = request.form.get("end_date", "")
        half_day = _trip_half_day(notice_type, request.form.get("half_day"))
        if half_day and start_date:
            end_date = start_date
        purpose = request.form.get("purpose", "").strip() or None
        purpose, course_error = _training_purpose(notice_type, request.form.get("course_title"), purpose)
        course_title = ((request.form.get("course_title") or "").strip()[:200] or None) if notice_type == "Training" else None
        training_hours, hours_error = _parse_hours(request.form.get("training_hours")) if notice_type == "Training" else (None, None)
        course_error = course_error or hours_error
        file = request.files.get("supporting_doc")
        has_file = file is not None and file.filename != ""
        original_name = stored_name = None
        emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
        if course_error:
            error = course_error
        elif emp is None:
            error = "Select a valid employee."
        elif is_approver and emp["leave_approver_username"] != session["hr_username"]:
            error = "You can only enter notices for staff assigned to you."
        elif not destination or not start_date or not end_date:
            error = "Destination, start date, and end date are required."
        elif end_date < start_date:
            error = "End date cannot be before start date."
        elif notice_type in DOC_REQUIRED_NOTICE_TYPES and not has_file:
            error = f"Please attach a supporting document for {notice_type}."
        elif notice_type in PAID_TRIP_NOTICE_TYPES and _paid_notice_overlaps(db, emp_id, start_date, end_date):
            error = (f"{emp_id} already has an Approved Unrecorded Leave / Home Leave notice overlapping these dates - "
                     "check the existing one before adding another for the same days.")
        elif has_file:
            original_name = secure_filename(file.filename)
            ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
            if ext not in ALLOWED_DOC_EXTENSIONS:
                error = "Supporting document must be a PDF, Word file, or an image (JPG/PNG)."
        if error is None:
            if has_file:
                emp_dir = os.path.join(UPLOAD_DIR, emp_id)
                os.makedirs(emp_dir, exist_ok=True)
                stored_name = f"{uuid.uuid4().hex}_{original_name}"
                file.save(os.path.join(emp_dir, stored_name))
            hr_user = db.execute("SELECT full_name FROM hr_users WHERE username=?", (session["hr_username"],)).fetchone()
            reviewer = hr_user["full_name"] if hr_user else session["hr_username"]
            now = datetime.datetime.now().isoformat(timespec="seconds")
            new_trip = db.execute(
                """INSERT INTO business_trips (
                       emp_id, notice_type, destination, start_date, end_date, purpose,
                       supporting_doc_original, supporting_doc_stored, status, submitted_at,
                       reviewed_by, reviewed_at, half_day, course_title, training_hours
                   ) VALUES (?,?,?,?,?,?,?,?,'Approved',?,?,?,?,?,?)""",
                (emp_id, notice_type, destination, start_date, end_date, purpose,
                 original_name, stored_name, now, reviewer, now, half_day, course_title, training_hours),
            )
            if notice_type in PAID_TRIP_NOTICE_TYPES:
                dates = _trip_dates(db, emp_id, notice_type, start_date, end_date)
                _sync_days_to_attendance_monthly(db, emp_id, start_date, end_date, "other_paid_leave", dates=dates)
                _sync_days_to_attendance_daily(db, emp_id, start_date, end_date, "OTHER_PAID", dates=dates)
            db.commit()
            if notice_type == "Training":
                _training_from_notice(db, new_trip.lastrowid)
            return redirect(url_for("business_trips_admin"))

    return render_template("business_trip_add.html", employees=employees, error=error,
                            notice_types=SELECTABLE_TRIP_TYPES)


@app.route("/business-trips/<int:trip_id>/delete", methods=["POST"])
def delete_business_trip(trip_id):
    """HR-only: removes a Movement Notice record entirely (e.g. one keyed in
    by mistake). If it was an Approved paid type (Unrecorded Leave / Home
    Leave), also takes its days back off Attendance: each date's OTHER_PAID
    daily row is cleared unless another approved notice or Other Paid
    leave request still covers it, then the monthly leave columns are
    re-synced from the daily rows."""
    if session.get("hr_role") != "admin":
        abort(403)
    db = get_db()
    trip = db.execute("SELECT * FROM business_trips WHERE id=?", (trip_id,)).fetchone()
    if trip is None:
        return "Notice not found", 404
    _ensure_business_trip_documents_table(db)
    db.execute("DELETE FROM business_trip_documents WHERE business_trip_id=?", (trip_id,))
    db.execute("DELETE FROM business_trips WHERE id=?", (trip_id,))
    if trip["status"] == "Approved" and trip["notice_type"] in PAID_TRIP_NOTICE_TYPES:
        months = set()
        day = datetime.date.fromisoformat(trip["start_date"])
        end = datetime.date.fromisoformat(trip["end_date"])
        while day <= end:
            ds = day.isoformat()
            still_covered = _paid_notice_overlaps(db, trip["emp_id"], ds, ds) or db.execute(
                """SELECT 1 FROM leave_requests WHERE emp_id=? AND status='Approved' AND start_date<=? AND end_date>=?
                   AND leave_type IN ('Maternity/Paternity Leave','Emergency Leave','School Personal Leave')""",
                (trip["emp_id"], ds, ds),
            ).fetchone()
            if not still_covered:
                db.execute("DELETE FROM attendance_daily WHERE emp_id=? AND date=? AND day_type='OTHER_PAID'",
                           (trip["emp_id"], ds))
            months.add((day.year, day.month))
            day += datetime.timedelta(days=1)
        for y, m in months:
            _resync_leave_days_from_daily(db, trip["emp_id"], y, m)
            # Approving took these days off Days Worked / Meal / CEWI eligible
            # days (see _sync_days_to_attendance_monthly) - recompute them the
            # same way now that the leave columns are back down.
            row = db.execute(
                """SELECT working_days_in_month, al_days, mc_days, hl_days, ul_days, other_paid_leave, absent_days
                   FROM attendance_monthly WHERE emp_id=? AND year=? AND month=?""",
                (trip["emp_id"], y, m),
            ).fetchone()
            if row is not None:
                away = sum(row[k] or 0 for k in ("al_days", "mc_days", "hl_days", "ul_days", "other_paid_leave", "absent_days"))
                days = max((row["working_days_in_month"] or 0) - away, 0)
                db.execute(
                    """UPDATE attendance_monthly SET days_worked=?, meal_eligible_days=?, cewi_eligible_days=?
                       WHERE emp_id=? AND year=? AND month=?""",
                    (days, days, days, trip["emp_id"], y, m),
                )
    db.commit()
    return redirect(url_for("business_trips_admin"))


# ---------------- HR: OT Claims Admin ----------------
# For employees.ot_approval_required='Y' (e.g. executives who normally
# aren't OT-eligible but can claim OT with Director approval) - unlike
# Leave Approver/Business Trips, this has a single company-wide approver
# (Mr Yang Hui, hr_users.can_approve_ot='Y'), not a per-employee assignment.

def _time_range_hours(start_str, end_str):
    """Elapsed hours between two HH:MM strings, or 0 if either is
    missing, unparseable, or the span isn't positive."""
    try:
        t1 = datetime.datetime.strptime(start_str, "%H:%M")
        t2 = datetime.datetime.strptime(end_str, "%H:%M")
    except (TypeError, ValueError):
        return 0
    span_hours = (t2 - t1).total_seconds() / 3600
    return span_hours if span_hours > 0 else 0


def _is_rest_day(db, claim_date, base="MY"):
    """Sunday or a public holiday - the two day types that pay OT at
    2.0x/3.0x instead of the normal working day's 1.5x. The holiday
    check is scoped to this employee's own Base (MY/ZJ/CD), same as
    _calc_working_days_from_pattern."""
    try:
        d = datetime.date.fromisoformat(claim_date)
    except (TypeError, ValueError):
        return False
    if d.weekday() == 6:
        return True
    return db.execute(
        "SELECT 1 FROM public_holidays WHERE date=? AND state=?", (claim_date, base or "MY")
    ).fetchone() is not None


OT_SALARY_CEILING = 4000.0


def _ot_entitled(emp):
    """OT pay applies to employees on a basic salary of RM4,000 or less. Someone above that is not entitled to claim
    OT unless they are marked 'OT Needs Approval' (the executives who may claim with Director approval)."""
    try:
        flagged = emp["ot_approval_required"] == "Y"
        basic = emp["basic_salary"] or 0
    except (KeyError, IndexError):
        return True
    return flagged or basic <= OT_SALARY_CEILING


def _floor_quarter_hour(hours):
    """Rounds a number of hours DOWN to a whole number of 15-minute blocks."""
    return math.floor(hours * 4 + 1e-9) / 4


def _ot_claim_hours_from_form(db, f, claim_date, base="MY"):
    """Builds (ot_hours_1_5, ot_hours_2_0, ot_hours_3_0) from a claim
    submission form. If either OT window (OT Before Start/End, for OT
    worked before the normal shift starts, e.g. 6:00am-8:30am; and/or OT
    Start/End, for OT after the normal shift or the whole span on a rest
    day) is filled in, the two windows' hours are added together, a rest
    break of 0.5 hour is deducted for every 5 hours worked or part
    thereof, and the result is auto-assigned to a rate tier by day type -
    all 1.5x on a normal working day (Mon-Sat), or split across 2.0x
    (first 8 net hours) then 3.0x (the rest) on a Sunday or public
    holiday - ignoring whatever was typed into the OT Hours boxes.
    Otherwise (no time windows given at all), all three tiers are taken
    exactly as typed, same as manual entry always worked."""
    # Each OT window is rounded DOWN to whole 15-minute blocks (e.g. 2h18m -> 2h15m), the way OT has
    # always been claimed on the paper form.
    before_hours = _floor_quarter_hour(_time_range_hours(f.get("ot_before_start"), f.get("ot_before_end")))
    after_hours = _floor_quarter_hour(_time_range_hours(f.get("ot_start"), f.get("ot_end")))
    gross_hours = before_hours + after_hours
    if gross_hours <= 0:
        return (f.get("ot_hours_1_5", type=float) or 0,
                f.get("ot_hours_2_0", type=float) or 0,
                f.get("ot_hours_3_0", type=float) or 0)
    # Handbook rest-time rule: only when the OT is MORE than 4h30m - 30 minutes off on a working day,
    # 1 hour off on a rest day / weekend / public holiday. Shorter OT has no deduction.
    forced_ph = f.get("ph_day") == "1"  # a day marked PH on attendance even if not in the holiday calendar
    rest_day = forced_ph or _is_rest_day(db, claim_date, base)
    rest_hours = (1.0 if rest_day else 0.5) if gross_hours > 4.5 else 0.0
    net_hours = max(gross_hours - rest_hours, 0)
    if rest_day:
        # Company policy (5.5.7/5.5.8): a rest day (Sunday) is 2.0x for ALL
        # hours worked, within or beyond normal hours; a public holiday is
        # 2.0x within normal hours and 3.0x beyond them.
        if not forced_ph and db.execute("SELECT 1 FROM public_holidays WHERE date=? AND state=?",
                                        (claim_date, base or "MY")).fetchone() is None:
            return 0, round(net_hours, 2), 0
        ot_2_0 = round(min(net_hours, 8), 2)
        ot_3_0 = round(max(net_hours - 8, 0), 2)
        return 0, ot_2_0, ot_3_0
    return round(net_hours, 2), 0, 0


def _apply_ot_claim_to_attendance(db, emp_id, claim_date, time_in, time_out, ot_1_5, ot_2_0, ot_3_0, reason=None):
    """Adds an approved OT claim's hours into that date's attendance_daily
    row (creating one as WORKED if it doesn't exist yet, and filling in
    Time In/Out if the claim had them and the row doesn't already), then
    recomputes that month's attendance_monthly aggregate - the same path
    Daily Attendance itself feeds payroll through, so an approved claim
    counts exactly like HR having typed those hours in directly. The claim's
    reason fills the day's OT Reason (an existing reason is never overwritten),
    so Daily Attendance shows why the OT was worked."""
    db.execute(
        """INSERT INTO attendance_daily (emp_id, date, time_in, time_out, ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_reason)
           VALUES (?,?,?,?,?,?,?,?)
           ON CONFLICT(emp_id, date) DO UPDATE SET
             time_in = COALESCE(time_in, excluded.time_in),
             time_out = COALESCE(time_out, excluded.time_out),
             ot_hours_1_5 = COALESCE(ot_hours_1_5,0) + excluded.ot_hours_1_5,
             ot_hours_2_0 = COALESCE(ot_hours_2_0,0) + excluded.ot_hours_2_0,
             ot_hours_3_0 = COALESCE(ot_hours_3_0,0) + excluded.ot_hours_3_0,
             ot_reason = COALESCE(NULLIF(ot_reason, ''), excluded.ot_reason)""",
        (emp_id, claim_date, time_in, time_out, ot_1_5, ot_2_0, ot_3_0, reason or None),
    )
    year, month, _day = (int(p) for p in claim_date.split("-"))
    _sync_daily_to_monthly(db, emp_id, year, month)


@app.route("/ot-claims")
def ot_claims_admin():
    db = get_db()
    # Optional filters: tick staff (?emp=A001&emp=M001) and/or a claim-date range (?date_from=&date_to=).
    filter_emps = [e for e in request.args.getlist("emp") if e]
    date_from = request.args.get("date_from", "")
    date_to = request.args.get("date_to", "")
    # Unless a custom date range or "All months" is chosen, show one month at a time: ?month=YYYY-MM, else the
    # month whose payroll is being run, so the page isn't full of other months' claims.
    show_all = request.args.get("all") == "1"
    view_month = ""
    if not date_from and not date_to and not show_all:
        ym = request.args.get("month", "")
        try:
            vy, vm = (int(x) for x in ym.split("-")) if ym else _payroll_default_month(db)
            datetime.date(vy, vm, 1)
        except (ValueError, TypeError):
            vy, vm = _payroll_default_month(db)
        view_month = f"{vy:04d}-{vm:02d}"
        date_from = f"{vy:04d}-{vm:02d}-01"
        date_to = f"{vy:04d}-{vm:02d}-{calendar.monthrange(vy, vm)[1]:02d}"
    where, params = "", []
    if filter_emps:
        where += " AND oc.emp_id IN (%s)" % ",".join("?" * len(filter_emps))
        params += filter_emps
    if date_from:
        where += " AND oc.claim_date >= ?"
        params.append(date_from)
    if date_to:
        where += " AND oc.claim_date <= ?"
        params.append(date_to)
    filtered = bool(where)
    pending_all_count = db.execute("SELECT COUNT(*) FROM ot_claims WHERE status='Pending'").fetchone()[0]
    pending = db.execute(
        f"""SELECT oc.*, e.full_name FROM ot_claims oc
           JOIN employees e ON e.emp_id = oc.emp_id
           WHERE oc.status='Pending' {where} ORDER BY oc.emp_id, oc.claim_date, oc.submitted_at""", params
    ).fetchall()
    # Pending claims grouped by employee, with each person's totals.
    pending_groups = []
    for c in pending:
        if not pending_groups or pending_groups[-1]["emp_id"] != c["emp_id"]:
            pending_groups.append({"emp_id": c["emp_id"], "full_name": c["full_name"], "claims": [],
                                   "h15": 0.0, "h20": 0.0, "h30": 0.0})
        g = pending_groups[-1]
        g["claims"].append(c)
        g["h15"] += c["ot_hours_1_5"] or 0
        g["h20"] += c["ot_hours_2_0"] or 0
        g["h30"] += c["ot_hours_3_0"] or 0
    claim_employees = db.execute(
        """SELECT DISTINCT oc.emp_id, e.full_name FROM ot_claims oc JOIN employees e ON e.emp_id = oc.emp_id
           ORDER BY oc.emp_id"""
    ).fetchall()
    reviewed = db.execute(
        f"""SELECT oc.*, e.full_name FROM ot_claims oc
           JOIN employees e ON e.emp_id = oc.emp_id
           WHERE oc.status!='Pending' {where}
           ORDER BY {"oc.emp_id, oc.claim_date" if filtered else "oc.reviewed_at DESC"} {"" if filtered else "LIMIT 50"}""", params
    ).fetchall()
    def _ot_sum(claims):
        return {"h15": round(sum(c["ot_hours_1_5"] or 0 for c in claims), 2),
                "h20": round(sum(c["ot_hours_2_0"] or 0 for c in claims), 2),
                "h30": round(sum(c["ot_hours_3_0"] or 0 for c in claims), 2)}
    pending_totals = _ot_sum(pending)
    # Rejected claims never count, so the reviewed total is the Approved ones only.
    reviewed_totals = _ot_sum([c for c in reviewed if c["status"] == "Approved"])
    flagged_employees = db.execute(
        """SELECT emp_id, full_name, standard_start, standard_end FROM employees
           WHERE ot_approval_required='Y' AND (status IS NULL OR status != 'Inactive')
           ORDER BY full_name"""
    ).fetchall()
    approvers = db.execute(
        "SELECT full_name FROM hr_users WHERE can_approve_ot='Y' ORDER BY full_name"
    ).fetchall()
    approver_names = ", ".join(r["full_name"] for r in approvers) or "no one yet - see Settings"
    holiday_dates = {}
    for r in db.execute("SELECT date, state FROM public_holidays").fetchall():
        holiday_dates.setdefault(r["state"], []).append(r["date"])
    emp_base = {e["emp_id"]: (db.execute("SELECT base FROM employees WHERE emp_id=?", (e["emp_id"],)).fetchone()["base"] or "MY")
                for e in flagged_employees}
    schedule_history = _load_schedule_history(db)
    standard_hours_by_emp = {
        e["emp_id"]: {"standard_start": e["standard_start"], "standard_end": e["standard_end"],
                      "schedule": [list(s) for s in schedule_history.get(e["emp_id"], [])]}
        for e in flagged_employees
    }
    generator_employees = [
        dict(r, entitled=_ot_entitled(r)) for r in db.execute(
            "SELECT emp_id, full_name, basic_salary, ot_approval_required FROM employees WHERE status='Active' ORDER BY emp_id"
        ).fetchall()]
    return render_template("ot_claims_admin.html", pending=pending, reviewed=reviewed, generator_employees=generator_employees,
                            pending_groups=pending_groups, claim_employees=claim_employees, filter_emps=filter_emps,
                            pending_totals=pending_totals, reviewed_totals=reviewed_totals,
                            view_month=view_month, show_all=show_all, pending_elsewhere=pending_all_count - len(pending),
                            prev_month=_shift_month(view_month, -1), next_month=_shift_month(view_month, 1),
                            date_from=date_from, date_to=date_to, filtered=filtered,
                            flagged_employees=flagged_employees, approver_names=approver_names,
                            generated=request.args.get("generated", type=int), skipped=request.args.get("skipped", type=int),
                            gen_emp=request.args.get("gen_emp", ""), gen_error=request.args.get("gen_error"),
                            approved_count=request.args.get("approved", type=int),
                            not_approved_count=request.args.get("not_approved", 0, type=int),
                            start_changed=request.args.get("start_changed", type=int),
                            start_emp=request.args.get("start_emp", ""), start_to=request.args.get("start_to", ""),
                            old_hours=request.args.get("old_hours", ""), new_hours=request.args.get("new_hours", ""),
                            holiday_dates=holiday_dates, emp_base=emp_base, standard_hours_by_emp=standard_hours_by_emp)


@app.route("/ot-claims/new", methods=["POST"])
def ot_claim_new():
    """HR keying in an OT claim from a paper attendance sheet on an
    employee's behalf - same Pending status and approval flow as one the
    employee submits themselves via the Staff Portal."""
    db = get_db()
    emp_id = request.form.get("emp_id")
    claim_date = request.form.get("claim_date", "")
    reason = request.form.get("reason", "").strip() or None
    emp = db.execute("SELECT base, basic_salary, ot_approval_required FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None or not claim_date:
        return "Employee and claim date are required", 400
    if not _ot_entitled(emp):
        return f"{emp_id} is on a basic salary above RM{OT_SALARY_CEILING:,.0f} and is not entitled to OT claims.", 400
    if not reason:
        return "Reason is required", 400
    time_in = request.form.get("time_in") or None
    time_out = request.form.get("time_out") or None
    ot_before_start = request.form.get("ot_before_start") or None
    ot_before_end = request.form.get("ot_before_end") or None
    ot_start = request.form.get("ot_start") or None
    ot_end = request.form.get("ot_end") or None
    ot_1_5, ot_2_0, ot_3_0 = _ot_claim_hours_from_form(db, request.form, claim_date, emp["base"])
    db.execute(
        """INSERT INTO ot_claims (emp_id, claim_date, time_in, time_out,
               ot_before_start, ot_before_end, ot_start, ot_end,
               ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, reason, status, submitted_by, submitted_at)
           VALUES (?,?,?,?,?,?,?,?,?,?,?,?,'Pending',?,?)""",
        (emp_id, claim_date, time_in, time_out, ot_before_start, ot_before_end, ot_start, ot_end,
         ot_1_5, ot_2_0, ot_3_0, reason,
         session["hr_username"], datetime.datetime.now().isoformat(timespec="seconds")),
    )
    db.commit()
    return redirect(url_for("ot_claims_admin"))


@app.route("/ot-claims/generate", methods=["POST"])
def ot_claims_generate():
    """Creates Pending OT claims for one employee from their clock-in/out times on Daily Attendance, for a
    date range: any time worked before their normal start (OT Before window) or after their normal end
    (OT window) of at least `min_minutes`, and on a Sunday/public holiday the whole span - the same windows,
    rest-break rule and rate tiers as keying the claim by hand. Days that already have a claim (any status),
    aren't WORKED, or have no Time In/Out are skipped. Nothing counts in payroll until the claim is approved."""
    db = get_db()
    emp_id = request.form.get("emp_id", "")
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    try:
        d0 = datetime.date.fromisoformat(request.form.get("date_from", ""))
        d1 = datetime.date.fromisoformat(request.form.get("date_to", ""))
    except ValueError:
        d0 = d1 = None
    if emp is None or d0 is None or d1 < d0:
        return redirect(url_for("ot_claims_admin", gen_error=1))
    if not _ot_entitled(emp):
        return redirect(url_for("ot_claims_admin", gen_error=2, gen_emp=emp_id))
    min_minutes = request.form.get("min_minutes", type=int)
    min_minutes = 15 if min_minutes is None else max(min_minutes, 0)
    # Optional: OT before the normal start only counts from this time (e.g. 06:30) even if they clocked in earlier.
    earliest_raw = (request.form.get("ot_earliest") or "").strip()
    earliest_min = _hhmm_to_minutes(earliest_raw) if earliest_raw else None
    if request.form.get("replace") == "1":
        db.execute(
            "DELETE FROM ot_claims WHERE emp_id=? AND status='Pending' AND claim_date BETWEEN ? AND ?",
            (emp_id, d0.isoformat(), d1.isoformat()),
        )
    schedule_history = _load_schedule_history(db)
    created, skipped = [], 0
    d = d0
    while d <= d1:
        date_iso = d.isoformat()
        d += datetime.timedelta(days=1)
        row = db.execute("SELECT * FROM attendance_daily WHERE emp_id=? AND date=?", (emp_id, date_iso)).fetchone()
        if (row is None or row["day_type"] not in ("WORKED", "PH") or not row["time_in"] or not row["time_out"]
                or db.execute("SELECT 1 FROM ot_claims WHERE emp_id=? AND claim_date=?", (emp_id, date_iso)).fetchone()):
            skipped += 1
            continue
        t_in, t_out = _hhmm_to_minutes(row["time_in"]), _hhmm_to_minutes(row["time_out"])
        start, end = _hours_on(schedule_history, emp, date_iso)
        s_min, e_min = _hhmm_to_minutes(start), _hhmm_to_minutes(end)
        if t_in is None or t_out is None or t_out <= t_in or s_min is None or e_min is None:
            skipped += 1
            continue
        fields = {}
        ph_marked = row["day_type"] == "PH"
        if ph_marked or _is_rest_day(db, date_iso, emp["base"]):
            # Worked on a Sunday / public holiday (or a day marked PH on attendance): the whole span is OT.
            span_in, span_out = t_in, t_out
            if request.form.get("clip_hours") == "1":
                # Count only the normal working hours (e.g. 08:00-17:00), not time before/after them.
                span_in, span_out = max(t_in, s_min), min(t_out, e_min)
            if span_out - span_in >= min_minutes:
                fields = {"ot_start": f"{span_in // 60:02d}:{span_in % 60:02d}", "ot_end": f"{span_out // 60:02d}:{span_out % 60:02d}"}
                if ph_marked:
                    fields["ph_day"] = "1"
        else:
            before_in = max(t_in, earliest_min) if earliest_min is not None else t_in
            if s_min - before_in >= min_minutes:
                fields["ot_before_start"] = f"{before_in // 60:02d}:{before_in % 60:02d}"
                fields["ot_before_end"] = start
            if request.form.get("skip_after") != "1" and t_out - e_min >= min_minutes:
                fields["ot_start"], fields["ot_end"] = end, row["time_out"]
        if not fields:
            skipped += 1
            continue
        ot_1_5, ot_2_0, ot_3_0 = _ot_claim_hours_from_form(db, MultiDict(fields), date_iso, emp["base"])
        fields.pop("ph_day", None)
        db.execute(
            """INSERT INTO ot_claims (emp_id, claim_date, time_in, time_out, ot_before_start, ot_before_end,
                   ot_start, ot_end, ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, reason, status, submitted_by, submitted_at)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,'Pending',?,?)""",
            (emp_id, date_iso, row["time_in"], row["time_out"], fields.get("ot_before_start"), fields.get("ot_before_end"),
             fields.get("ot_start"), fields.get("ot_end"), ot_1_5, ot_2_0, ot_3_0,
             (request.form.get("reason") or "").strip() or "OT from attendance",
             session.get("hr_username"), datetime.datetime.now().isoformat(timespec="seconds")),
        )
        created.append(date_iso)
    db.commit()
    return redirect(url_for("ot_claims_admin", generated=len(created), skipped=skipped, gen_emp=emp_id))


@app.route("/ot-claims/<int:claim_id>/review", methods=["POST"])
def review_ot_claim(claim_id):
    db = get_db()
    decision = request.form.get("decision")
    if decision not in ("Approved", "Rejected"):
        return "Invalid decision", 400
    notes = request.form.get("review_notes") or None
    claim = db.execute("SELECT * FROM ot_claims WHERE id=?", (claim_id,)).fetchone()
    if claim is None:
        return "OT claim not found", 404
    if decision == "Approved":
        claimant = db.execute("SELECT basic_salary, ot_approval_required FROM employees WHERE emp_id=?", (claim["emp_id"],)).fetchone()
        if claimant is not None and not _ot_entitled(claimant):
            return (f"{claim['emp_id']} is on a basic salary above RM{OT_SALARY_CEILING:,.0f} and is not entitled to OT, "
                    "so this claim can't be approved - Reject it instead."), 400
    hr_user = db.execute("SELECT full_name FROM hr_users WHERE username=?", (session["hr_username"],)).fetchone()
    reviewer = hr_user["full_name"] if hr_user else session["hr_username"]
    db.execute(
        """UPDATE ot_claims SET status=?, reviewed_by=?, reviewed_at=?, review_notes=? WHERE id=?""",
        (decision, reviewer, datetime.datetime.now().isoformat(timespec="seconds"), notes, claim_id),
    )
    if decision == "Approved":
        _apply_ot_claim_to_attendance(
            db, claim["emp_id"], claim["claim_date"], claim["time_in"], claim["time_out"],
            claim["ot_hours_1_5"], claim["ot_hours_2_0"], claim["ot_hours_3_0"], claim["reason"],
        )
    db.commit()
    return redirect(url_for("ot_claims_admin"))


@app.route("/ot-claims/approve-all", methods=["POST"])
def ot_claims_approve_all():
    """Approves several Pending OT claims in one click - only the claim ids the page listed, so nothing that
    wasn't on screen gets approved. Each one goes through the same steps as a single Approve; a claim that is
    no longer Pending, or whose employee isn't entitled to OT, is left as it is."""
    db = get_db()
    hr_user = db.execute("SELECT full_name FROM hr_users WHERE username=?", (session["hr_username"],)).fetchone()
    reviewer = hr_user["full_name"] if hr_user else session["hr_username"]
    approved, left = 0, 0
    for claim_id in request.form.getlist("claim_id", type=int):
        claim = db.execute("SELECT * FROM ot_claims WHERE id=? AND status='Pending'", (claim_id,)).fetchone()
        if claim is None:
            left += 1
            continue
        claimant = db.execute("SELECT basic_salary, ot_approval_required FROM employees WHERE emp_id=?", (claim["emp_id"],)).fetchone()
        if claimant is not None and not _ot_entitled(claimant):
            left += 1
            continue
        # The status test in the UPDATE stops a double click from adding the same hours twice.
        cur = db.execute(
            """UPDATE ot_claims SET status='Approved', reviewed_by=?, reviewed_at=? WHERE id=? AND status='Pending'""",
            (reviewer, datetime.datetime.now().isoformat(timespec="seconds"), claim_id),
        )
        if cur.rowcount != 1:
            left += 1
            continue
        _apply_ot_claim_to_attendance(
            db, claim["emp_id"], claim["claim_date"], claim["time_in"], claim["time_out"],
            claim["ot_hours_1_5"], claim["ot_hours_2_0"], claim["ot_hours_3_0"], claim["reason"],
        )
        approved += 1
    db.commit()
    return redirect(url_for("ot_claims_admin", approved=approved, not_approved=left))


@app.route("/ot-claims/change-start", methods=["POST"])
def ot_claims_change_start():
    """Admin only: for one employee and a date range, moves OT that starts before the chosen time (e.g. 06:30) up to
    that time, on claims already created - Pending or Approved. Hours are re-worked with the normal claim rules; for
    an Approved claim only the difference is applied to that day's attendance and the month is re-totalled. A start
    is only ever moved later, never earlier. Refused if an affected month's payroll is locked (Reopen it first)."""
    if session.get("hr_role") != "admin":
        abort(403)
    db = get_db()
    emp_id = request.form.get("emp_id", "")
    start = (request.form.get("start") or "").strip()
    start_min = _hhmm_to_minutes(start) if start else None
    date_from, date_to = request.form.get("date_from", ""), request.form.get("date_to", "")
    emp = db.execute("SELECT base FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    try:
        valid_range = datetime.date.fromisoformat(date_from) <= datetime.date.fromisoformat(date_to)
    except ValueError:
        valid_range = False
    if emp is None or start_min is None or not valid_range:
        return redirect(url_for("ot_claims_admin", gen_error=1))
    start = f"{start_min // 60:02d}:{start_min % 60:02d}"
    claims = db.execute(
        """SELECT * FROM ot_claims WHERE emp_id=? AND status IN ('Pending','Approved') AND claim_date BETWEEN ? AND ?
           ORDER BY claim_date""", (emp_id, date_from, date_to)
    ).fetchall()
    changed, old_total, new_total, months = 0, 0.0, 0.0, set()
    for c in claims:
        before_start = _hhmm_to_minutes(c["ot_before_start"]) if c["ot_before_start"] else None
        before_end = _hhmm_to_minutes(c["ot_before_end"]) if c["ot_before_end"] else None
        if before_start is None or before_end is None or not before_start < start_min < before_end:
            continue
        fields = {k: c[k] for k in ("ot_before_end", "ot_start", "ot_end") if c[k]}
        fields["ot_before_start"] = start
        att = db.execute("SELECT day_type FROM attendance_daily WHERE emp_id=? AND date=?", (emp_id, c["claim_date"])).fetchone()
        if att is not None and att["day_type"] == "PH":
            fields["ph_day"] = "1"
        old = (c["ot_hours_1_5"] or 0, c["ot_hours_2_0"] or 0, c["ot_hours_3_0"] or 0)
        new = _ot_claim_hours_from_form(db, MultiDict(fields), c["claim_date"], emp["base"])
        if c["status"] == "Approved":
            year, month = int(c["claim_date"][:4]), int(c["claim_date"][5:7])
            _assert_payroll_open(db, emp_id, year, month)
            db.execute(
                """UPDATE attendance_daily SET
                       ot_hours_1_5 = MAX(COALESCE(ot_hours_1_5,0) + ?, 0),
                       ot_hours_2_0 = MAX(COALESCE(ot_hours_2_0,0) + ?, 0),
                       ot_hours_3_0 = MAX(COALESCE(ot_hours_3_0,0) + ?, 0)
                   WHERE emp_id=? AND date=?""",
                (new[0] - old[0], new[1] - old[1], new[2] - old[2], emp_id, c["claim_date"]),
            )
            months.add((year, month))
        db.execute(
            "UPDATE ot_claims SET ot_before_start=?, ot_hours_1_5=?, ot_hours_2_0=?, ot_hours_3_0=? WHERE id=?",
            (start, new[0], new[1], new[2], c["id"]),
        )
        changed += 1
        old_total += sum(old)
        new_total += sum(new)
    for year, month in sorted(months):
        _sync_daily_to_monthly(db, emp_id, year, month)
    db.commit()
    return redirect(url_for("ot_claims_admin", month=date_from[:7], start_changed=changed, start_emp=emp_id, start_to=start,
                            old_hours="%g" % round(old_total, 2), new_hours="%g" % round(new_total, 2)))


@app.route("/ot-claims/<int:claim_id>/reverse", methods=["POST"])
def ot_claim_reverse(claim_id):
    """Admin only: takes back an Approved OT claim - its hours come off that day's attendance, the month is re-totalled,
    and the claim is marked Rejected with the reason. Refused if the month's payroll is locked (Reopen it first)."""
    if session.get("hr_role") != "admin":
        abort(403)
    db = get_db()
    claim = db.execute("SELECT * FROM ot_claims WHERE id=?", (claim_id,)).fetchone()
    if claim is None:
        abort(404)
    if claim["status"] != "Approved":
        return redirect(request.referrer or url_for("ot_claims_admin"))
    note = (request.form.get("note") or "Approval reversed: not entitled to OT").strip()
    year, month = int(claim["claim_date"][:4]), int(claim["claim_date"][5:7])
    _assert_payroll_open(db, claim["emp_id"], year, month)
    db.execute(
        """UPDATE attendance_daily SET
               ot_hours_1_5 = MAX(COALESCE(ot_hours_1_5,0) - ?, 0),
               ot_hours_2_0 = MAX(COALESCE(ot_hours_2_0,0) - ?, 0),
               ot_hours_3_0 = MAX(COALESCE(ot_hours_3_0,0) - ?, 0),
               ot_reason = CASE WHEN ot_reason = ? THEN NULL ELSE ot_reason END
           WHERE emp_id=? AND date=?""",
        (claim["ot_hours_1_5"] or 0, claim["ot_hours_2_0"] or 0, claim["ot_hours_3_0"] or 0,
         claim["reason"] or "", claim["emp_id"], claim["claim_date"]),
    )
    db.execute("UPDATE ot_claims SET status='Rejected', review_notes=? WHERE id=?", (note, claim_id))
    _sync_daily_to_monthly(db, claim["emp_id"], year, month)
    db.commit()
    return redirect(request.referrer or url_for("ot_claims_admin"))


@app.route("/ot-claims/<int:claim_id>/reason", methods=["POST"])
def ot_claim_edit_reason(claim_id):
    """Corrects the Reason of an OT claim (Pending or already decided). If the claim was Approved, the same text is
    carried onto that day's OT Reason on Daily Attendance - but only where it still shows the old wording, so a
    reason someone typed there by hand is never overwritten."""
    db = get_db()
    claim = db.execute("SELECT * FROM ot_claims WHERE id=?", (claim_id,)).fetchone()
    if claim is None:
        abort(404)
    new_reason = (request.form.get("reason") or "").strip()
    if not new_reason:
        return redirect(request.referrer or url_for("ot_claims_admin"))
    db.execute("UPDATE ot_claims SET reason=? WHERE id=?", (new_reason, claim_id))
    if claim["status"] == "Approved":
        db.execute(
            """UPDATE attendance_daily SET ot_reason=? WHERE emp_id=? AND date=?
               AND (COALESCE(ot_reason,'')='' OR ot_reason=?)""",
            (new_reason, claim["emp_id"], claim["claim_date"], claim["reason"] or ""),
        )
    db.commit()
    return redirect(request.referrer or url_for("ot_claims_admin"))


@app.route("/ot-claims/<int:claim_id>/delete", methods=["POST"])
def delete_ot_claim(claim_id):
    """Permanently removes an OT claim record - refused for an Approved
    claim, since its hours are already reflected in attendance/payroll
    and deleting the record would leave that with no audit trail."""
    db = get_db()
    claim = db.execute("SELECT status FROM ot_claims WHERE id=?", (claim_id,)).fetchone()
    if claim is None:
        return "OT claim not found", 404
    if claim["status"] == "Approved":
        return "Refused: cannot delete an Approved claim - its hours are already reflected in attendance/payroll", 400
    db.execute("DELETE FROM ot_claims WHERE id=?", (claim_id,))
    db.commit()
    return redirect(url_for("ot_claims_admin"))


# ---------------- HR: Medical Claims Admin ----------------

@app.route("/medical-claims")
def medical_claims_admin():
    db = get_db()
    pending = db.execute(
        """SELECT mc.*, e.full_name FROM medical_claims mc
           JOIN employees e ON e.emp_id = mc.emp_id
           WHERE mc.status='Pending' ORDER BY mc.submitted_at"""
    ).fetchall()
    reviewed = db.execute(
        """SELECT mc.*, e.full_name FROM medical_claims mc
           JOIN employees e ON e.emp_id = mc.emp_id
           WHERE mc.status!='Pending' ORDER BY mc.reviewed_at DESC LIMIT 50"""
    ).fetchall()
    return render_template("medical_claims_admin.html", pending=pending, reviewed=reviewed)


@app.route("/medical-claims/<int:claim_id>/document")
def medical_claim_document(claim_id):
    db = get_db()
    mc = db.execute("SELECT * FROM medical_claims WHERE id=?", (claim_id,)).fetchone()
    if mc is None or not mc["supporting_doc_stored"]:
        abort(404)
    return send_from_directory(
        os.path.join(UPLOAD_DIR, mc["emp_id"]), mc["supporting_doc_stored"],
        as_attachment=False, download_name=mc["supporting_doc_original"],
    )


@app.route("/medical-claims/<int:claim_id>/review", methods=["POST"])
def review_medical_claim(claim_id):
    db = get_db()
    decision = request.form.get("decision")
    if decision not in ("Approved", "Rejected"):
        return "Invalid decision", 400
    notes = request.form.get("review_notes") or None
    claim = db.execute("SELECT * FROM medical_claims WHERE id=?", (claim_id,)).fetchone()
    if claim is None:
        return "Medical claim not found", 404
    hr_user = db.execute("SELECT full_name FROM hr_users WHERE username=?", (session["hr_username"],)).fetchone()
    reviewer = hr_user["full_name"] if hr_user else session["hr_username"]
    db.execute(
        """UPDATE medical_claims SET status=?, reviewed_by=?, reviewed_at=?, review_notes=?
           WHERE id=?""",
        (decision, reviewer, datetime.datetime.now().isoformat(timespec="seconds"), notes, claim_id),
    )
    db.commit()
    return redirect(url_for("medical_claims_admin"))


# ---------------- Appraisals ----------------
# Digitized version of the paper Performance Appraisal Form
# (confirmation_appraisal.html) - same rating factors, 1-5 scale, and
# overall evaluation bands. Scope for now: the supervisor's rating +
# recommendation only, not the paper form's later Manager/Director
# countersign, HR verification, or salary sections.

APPRAISAL_CATEGORIES = [
    ("Behavior", ["Attitude", "Attendance", "Punctuality", "Discipline", "Integrity/Honesty"]),
    ("Job Performance", ["Commitment", "Cooperation & Team Work", "Dependability & Adaptability",
                          "Initiative", "Potentiality", "Quality Of Work"]),
    ("Knowledge", ["House Keeping (5S)", "Safety, Health & Environment"]),
    ("Skills", ["Communication", "Decision Making", "Planning & Organizing Ability",
                "Problem Solving", "Supervision / Leadership", "Time Management"]),
]
APPRAISAL_FACTORS = [f for _, factors in APPRAISAL_CATEGORIES for f in factors]
APPRAISAL_PURPOSES = ["Confirmation", "Promotion", "Increment", "Bonus", "Assessment"]
# Chinese wording shown on the appraisal form pages (stored values stay in English)
APPRAISAL_CN = {
    "Behavior": "行为表现",
    "Job Performance": "工作表现",
    "Knowledge": "知识",
    "Skills": "技能",
    "Attitude": "工作态度",
    "Attendance": "出勤",
    "Punctuality": "守时",
    "Discipline": "纪律",
    "Integrity/Honesty": "诚信",
    "Commitment": "责任心",
    "Cooperation & Team Work": "合作与团队精神",
    "Dependability & Adaptability": "可靠性与适应能力",
    "Initiative": "主动性",
    "Potentiality": "发展潜力",
    "Quality Of Work": "工作质量",
    "House Keeping (5S)": "现场管理（5S）",
    "Safety, Health & Environment": "安全、健康与环境",
    "Communication": "沟通能力",
    "Decision Making": "决策能力",
    "Planning & Organizing Ability": "计划与组织能力",
    "Problem Solving": "解决问题能力",
    "Supervision / Leadership": "督导/领导能力",
    "Time Management": "时间管理",
    "Confirmation": "转正", "Promotion": "晋升", "Increment": "加薪", "Bonus": "奖金", "Assessment": "考评",
    "Excellent": "优秀", "Good": "良好", "Average": "一般", "Fair": "尚可", "Poor": "差",
}
app.jinja_env.globals["APPRAISAL_CN"] = APPRAISAL_CN
# Matches confirmation_appraisal.html's band table exactly (percentage of max score).
APPRAISAL_BANDS = [(86, "Excellent"), (66, "Good"), (51, "Average"), (36, "Fair"), (0, "Poor")]


def _appraisal_band(percentage):
    for threshold, label in APPRAISAL_BANDS:
        if percentage >= threshold:
            return label
    return "Poor"


def _require_appraisal_access():
    """role='admin' always has access; role='approver' needs can_approve_appraisal='Y'
    (already enforced by the before_request gate for the /appraisals prefix, but
    individual routes still need to know which supervisor's team to scope to)."""
    if session.get("hr_role") == "admin":
        return None  # unscoped - sees everyone
    return session.get("hr_username")  # scoped to this supervisor's assigned staff


@app.route("/appraisals/team")
def appraisal_team():
    """A supervisor's (Mr Kee's or Mr Yang's) list of assigned staff, each
    with their most recent appraisal status. Admin visiting this directly
    sees everyone (no supervisor assignment required)."""
    db = get_db()
    supervisor_username = _require_appraisal_access()
    # Already-confirmed staff have nothing left to do here (this list is
    # about who's still pending confirmation) so they're excluded entirely,
    # not just pushed down. Sorted by Confirm Due Date ascending (soonest
    # due at the top) so it reads like a to-do list; anyone with no
    # probation_end_date on file sorts last.
    confirmed_clause = "AND (confirmation_date IS NULL OR confirmation_date = '')"
    order_by = "ORDER BY (probation_end_date IS NULL OR probation_end_date = ''), probation_end_date, emp_id"
    if supervisor_username:
        staff = db.execute(
            f"""SELECT emp_id, full_name, position, date_joined, probation_end_date
               FROM employees WHERE appraisal_supervisor_username=? {confirmed_clause} {order_by}""",
            (supervisor_username,),
        ).fetchall()
    else:
        staff = db.execute(
            f"""SELECT emp_id, full_name, position, date_joined, probation_end_date
               FROM employees WHERE status != 'Inactive' {confirmed_clause} {order_by}"""
        ).fetchall()

    latest_by_emp = {}
    for row in db.execute(
        "SELECT emp_id, id, status, overall_band, appraisal_date FROM appraisals ORDER BY id DESC"
    ).fetchall():
        latest_by_emp.setdefault(row["emp_id"], row)

    return render_template("appraisal_team.html", staff=staff, latest_by_emp=latest_by_emp,
                            today=datetime.date.today().isoformat())


@app.route("/appraisals")
def appraisals_admin():
    """HR's outcomes view - every submitted appraisal, company-wide.
    Admin-only in practice (an approver's /appraisals requests never reach
    here - the before_request gate only allows them onto /appraisals/team,
    /appraisals/<id> for their own submissions, and /appraisals/<emp_id>/new)."""
    db = get_db()
    rows = db.execute(
        """SELECT a.*, e.full_name FROM appraisals a
           JOIN employees e ON e.emp_id = a.emp_id
           WHERE a.status='Submitted' ORDER BY a.submitted_at DESC"""
    ).fetchall()
    return render_template("appraisals_admin.html", rows=rows)


@app.route("/appraisals/<emp_id>/new", methods=["GET", "POST"])
def appraisal_new(emp_id):
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None:
        return "Employee not found", 404

    supervisor_username = _require_appraisal_access()
    if supervisor_username and emp["appraisal_supervisor_username"] != supervisor_username:
        abort(403)

    error = None
    if request.method == "POST":
        ratings = {}
        for factor in APPRAISAL_FACTORS:
            raw = request.form.get(f"rating__{factor}")
            try:
                score = int(raw)
            except (TypeError, ValueError):
                score = None
            if score is None or not 1 <= score <= 5:
                error = f"Please give a 1-5 rating for every factor (missing: {factor})."
                break
            ratings[factor] = score

        if error is None:
            total = sum(ratings.values())
            max_score = len(APPRAISAL_FACTORS) * 5
            percentage = round(total / max_score * 100, 1)
            current_salary = emp["basic_salary"] or 0
            try:
                increment_amount = float(request.form.get("increment_amount") or 0)
            except ValueError:
                increment_amount = 0
            new_salary = round(current_salary + increment_amount, 2)
            db.execute(
                """INSERT INTO appraisals (
                       emp_id, purpose, appraisal_date, ratings_json, total_score, max_score,
                       percentage, overall_band, rec_advancement, rec_not_yet_ready,
                       rec_better_suited, rec_training_required, comments,
                       current_salary, increment_amount, new_salary, status,
                       supervisor_username, submitted_at
                   ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,'Submitted',?,?)""",
                (
                    emp_id, request.form.get("purpose", "Assessment"),
                    request.form.get("appraisal_date") or datetime.date.today().isoformat(),
                    json.dumps(ratings), total, max_score, percentage, _appraisal_band(percentage),
                    "Y" if request.form.get("rec_advancement") else "N",
                    "Y" if request.form.get("rec_not_yet_ready") else "N",
                    "Y" if request.form.get("rec_better_suited") else "N",
                    "Y" if request.form.get("rec_training_required") else "N",
                    request.form.get("comments") or None,
                    current_salary, increment_amount, new_salary,
                    session["hr_username"],
                    datetime.datetime.now().isoformat(timespec="seconds"),
                ),
            )
            db.commit()
            return redirect(url_for("appraisal_team"))

    return render_template(
        "appraisal_form.html", emp=emp, error=error, categories=APPRAISAL_CATEGORIES,
        purposes=APPRAISAL_PURPOSES, today=datetime.date.today(),
    )


@app.route("/appraisals/<int:appraisal_id>")
def appraisal_view(appraisal_id):
    db = get_db()
    row = db.execute(
        """SELECT a.*, e.full_name, e.position, e.department FROM appraisals a
           JOIN employees e ON e.emp_id = a.emp_id WHERE a.id=?""",
        (appraisal_id,),
    ).fetchone()
    if row is None:
        abort(404)
    supervisor_username = _require_appraisal_access()
    if supervisor_username and row["supervisor_username"] != supervisor_username:
        abort(403)
    if not supervisor_username and row["status"] == "Submitted" and not row["hr_viewed_at"]:
        # An HR admin (not the submitting approver) just looked at this -
        # clears it from the "new appraisal" nav badge.
        db.execute("UPDATE appraisals SET hr_viewed_at=? WHERE id=?",
                   (datetime.datetime.now().isoformat(timespec="seconds"), appraisal_id))
        db.commit()
        row = db.execute(
            """SELECT a.*, e.full_name, e.position, e.department FROM appraisals a
               JOIN employees e ON e.emp_id = a.emp_id WHERE a.id=?""",
            (appraisal_id,),
        ).fetchone()
    ratings = json.loads(row["ratings_json"])
    return render_template(
        "appraisal_view.html", a=row, ratings=ratings, categories=APPRAISAL_CATEGORIES,
    )


# ---------------- One-time data migration (local -> production) ----------------
# Lets the real payroll.db / uploads folder be copied from a local machine
# onto a fresh production deployment (Railway/Render/etc.) where they
# deliberately don't exist yet (never committed to GitHub). Gated by
# RESTORE_TOKEN, an env var only the deployer sets/knows - both routes
# fail closed (404) if it isn't configured, so they're inert everywhere
# except a deployment that's deliberately been put into "accepting a
# restore" mode. Remove RESTORE_TOKEN from the environment (or delete
# these two routes) once the migration is done.

@app.route("/hr/restore-database", methods=["POST"])
def hr_restore_database():
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    file = request.files.get("file")
    if file is None or file.filename == "":
        return "No file uploaded", 400
    if os.path.exists(DB_PATH):
        os.replace(DB_PATH, DB_PATH + ".bak")
    file.save(DB_PATH)
    return f"OK - database restored to {DB_PATH} (previous copy saved as payroll.db.bak)", 200


@app.route("/hr/restore-uploads", methods=["POST"])
def hr_restore_uploads():
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    file = request.files.get("file")
    if file is None or file.filename == "":
        return "No file uploaded", 400
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    zip_path = os.path.join(DATA_DIR, "_uploads_restore.zip")
    file.save(zip_path)
    with zipfile.ZipFile(zip_path) as zf:
        zf.extractall(UPLOAD_DIR)
    os.remove(zip_path)
    return f"OK - uploads restored to {UPLOAD_DIR}", 200


@app.route("/hr/migrate-schema", methods=["POST"])
def hr_migrate_schema():
    """Additively applies schema changes that shipped after the database
    was created/restored - new columns (ALTER TABLE ... ADD COLUMN, skipped
    if already present) and new tables (CREATE TABLE IF NOT EXISTS) - never
    touches existing data. Same RESTORE_TOKEN gate as the restore routes
    above; safe to call more than once (every step checks first)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    applied = []

    hr_cols = [r[1] for r in db.execute("PRAGMA table_info(hr_users)").fetchall()]
    for col, decl in [("can_approve_leave", "TEXT NOT NULL DEFAULT 'N'"),
                       ("can_approve_appraisal", "TEXT NOT NULL DEFAULT 'N'"),
                       ("can_approve_ot", "TEXT NOT NULL DEFAULT 'N'"),
                       ("can_review_recruitment", "TEXT NOT NULL DEFAULT 'N'")]:
        if col not in hr_cols:
            db.execute(f"ALTER TABLE hr_users ADD COLUMN {col} {decl}")
            applied.append(f"hr_users.{col}")

    emp_cols = [r[1] for r in db.execute("PRAGMA table_info(employees)").fetchall()]
    if "appraisal_supervisor_username" not in emp_cols:
        db.execute("ALTER TABLE employees ADD COLUMN appraisal_supervisor_username TEXT")
        applied.append("employees.appraisal_supervisor_username")
    if "medical_claim_limit" not in emp_cols:
        db.execute("ALTER TABLE employees ADD COLUMN medical_claim_limit REAL DEFAULT 0")
        applied.append("employees.medical_claim_limit")
    if "ot_approval_required" not in emp_cols:
        db.execute("ALTER TABLE employees ADD COLUMN ot_approval_required TEXT NOT NULL DEFAULT 'N'")
        applied.append("employees.ot_approval_required")
    if "al_bf_days" not in emp_cols:
        db.execute("ALTER TABLE employees ADD COLUMN al_bf_days REAL DEFAULT 0")
        applied.append("employees.al_bf_days")
    if "al_adjustment_days" not in emp_cols:
        # Separate from al_bf_days (true year-end brought-forward, keyed
        # in once/year) - this is the running total behind the AL
        # Adjustment Log (add_al_adjustment/delete_al_adjustment), driven
        # only by that log's dated entries, never typed in directly.
        db.execute("ALTER TABLE employees ADD COLUMN al_adjustment_days REAL DEFAULT 0")
        applied.append("employees.al_adjustment_days")
    if "base" not in emp_cols:
        db.execute("ALTER TABLE employees ADD COLUMN base TEXT")
        applied.append("employees.base")
    for col in ["emergency_contact_1_name", "emergency_contact_1_phone", "emergency_contact_1_relationship",
                "emergency_contact_2_name", "emergency_contact_2_phone", "emergency_contact_2_relationship",
                "hr_username"]:
        if col not in emp_cols:
            db.execute(f"ALTER TABLE employees ADD COLUMN {col} TEXT")
            applied.append(f"employees.{col}")

    existing_tables = {r[0] for r in db.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
    if "appraisals" not in existing_tables:
        db.execute("""CREATE TABLE appraisals (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            purpose TEXT NOT NULL DEFAULT 'Assessment', appraisal_date TEXT NOT NULL,
            ratings_json TEXT NOT NULL, total_score REAL NOT NULL, max_score REAL NOT NULL,
            percentage REAL NOT NULL, overall_band TEXT NOT NULL,
            rec_advancement TEXT NOT NULL DEFAULT 'N', rec_not_yet_ready TEXT NOT NULL DEFAULT 'N',
            rec_better_suited TEXT NOT NULL DEFAULT 'N', rec_training_required TEXT NOT NULL DEFAULT 'N',
            comments TEXT, status TEXT NOT NULL DEFAULT 'Draft', supervisor_username TEXT NOT NULL,
            submitted_at TEXT, current_salary REAL, increment_amount REAL DEFAULT 0, new_salary REAL)""")
        applied.append("table: appraisals")
    if "appraisals" in existing_tables:
        appraisal_cols = [r[1] for r in db.execute("PRAGMA table_info(appraisals)").fetchall()]
        for col, decl in [("current_salary", "REAL"), ("increment_amount", "REAL DEFAULT 0"), ("new_salary", "REAL"),
                           ("hr_viewed_at", "TEXT")]:
            if col not in appraisal_cols:
                db.execute(f"ALTER TABLE appraisals ADD COLUMN {col} {decl}")
                applied.append(f"appraisals.{col}")
    if "payroll_runs" in existing_tables:
        payroll_runs_cols = [r[1] for r in db.execute("PRAGMA table_info(payroll_runs)").fetchall()]
        for col, decl in [("pcb_override", "REAL"), ("pcb_override_reason", "TEXT")]:
            if col not in payroll_runs_cols:
                db.execute(f"ALTER TABLE payroll_runs ADD COLUMN {col} {decl}")
                applied.append(f"payroll_runs.{col}")
    if "medical_claims" not in existing_tables:
        db.execute("""CREATE TABLE medical_claims (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            claim_date TEXT NOT NULL, amount REAL NOT NULL, clinic_name TEXT, description TEXT,
            supporting_doc_original TEXT, supporting_doc_stored TEXT, status TEXT NOT NULL DEFAULT 'Pending',
            submitted_at TEXT NOT NULL, reviewed_by TEXT, reviewed_at TEXT, review_notes TEXT)""")
        applied.append("table: medical_claims")
    if "profile_update_log" not in existing_tables:
        db.execute("""CREATE TABLE profile_update_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            updated_at TEXT NOT NULL, hr_viewed_at TEXT, changes TEXT)""")
        applied.append("table: profile_update_log")
    if "profile_update_log" in existing_tables:
        pul_cols = [r[1] for r in db.execute("PRAGMA table_info(profile_update_log)").fetchall()]
        if "changes" not in pul_cols:
            db.execute("ALTER TABLE profile_update_log ADD COLUMN changes TEXT")
            applied.append("profile_update_log.changes")
    if "leave_request_documents" not in existing_tables:
        db.execute("""CREATE TABLE leave_request_documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT, leave_request_id INTEGER NOT NULL REFERENCES leave_requests(id),
            original_name TEXT NOT NULL, stored_name TEXT NOT NULL, uploaded_at TEXT NOT NULL)""")
        applied.append("table: leave_request_documents")
        backfilled = db.execute(
            """INSERT INTO leave_request_documents (leave_request_id, original_name, stored_name, uploaded_at)
               SELECT id, supporting_doc_original, supporting_doc_stored, submitted_at
               FROM leave_requests WHERE supporting_doc_stored IS NOT NULL"""
        ).rowcount
        if backfilled:
            applied.append(f"leave_request_documents: backfilled {backfilled} existing file(s)")
    if "business_trips" in existing_tables:
        bt_cols = [r[1] for r in db.execute("PRAGMA table_info(business_trips)").fetchall()]
        if "notice_type" not in bt_cols:
            db.execute("ALTER TABLE business_trips ADD COLUMN notice_type TEXT NOT NULL DEFAULT 'Business Trip'")
            applied.append("business_trips.notice_type")
        for col in ("supporting_doc_original", "supporting_doc_stored"):
            if col not in bt_cols:
                db.execute(f"ALTER TABLE business_trips ADD COLUMN {col} TEXT")
                applied.append(f"business_trips.{col}")
    if "attendance_daily" not in existing_tables:
        db.execute("""CREATE TABLE attendance_daily (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            date TEXT NOT NULL, day_type TEXT NOT NULL DEFAULT 'WORKED',
            time_in TEXT, time_out TEXT, meal_allowance_flag TEXT NOT NULL DEFAULT 'N',
            cewi_flag TEXT NOT NULL DEFAULT 'N',
            ot_hours_1_5 REAL DEFAULT 0, ot_hours_2_0 REAL DEFAULT 0, ot_hours_3_0 REAL DEFAULT 0,
            ot_reason TEXT, UNIQUE (emp_id, date))""")
        applied.append("table: attendance_daily")
    lr_cols = [r[1] for r in db.execute("PRAGMA table_info(leave_requests)").fetchall()]
    if "half_day" not in lr_cols:
        # 'AM' = off in the morning (works the afternoon), 'PM' = off in the
        # afternoon; NULL = whole day(s). Only ever set with days = 0.5.
        db.execute("ALTER TABLE leave_requests ADD COLUMN half_day TEXT")
        applied.append("leave_requests.half_day")
    hd_cols = [r[1] for r in db.execute("PRAGMA table_info(attendance_daily)").fetchall()]
    for col in ("half_leave_type", "half_leave_session"):
        if col not in hd_cols:
            # Half-day leave: the day stays WORKED, these record which leave
            # day_type (AL/MC/HL/UL/OTHER_PAID) covers half of it and which
            # session (AM/PM) - counted as 0.5 leave + 0.5 worked.
            db.execute(f"ALTER TABLE attendance_daily ADD COLUMN {col} TEXT")
            applied.append(f"attendance_daily.{col}")

    ad_cols = [r[1] for r in db.execute("PRAGMA table_info(attendance_daily)").fetchall()]
    if "cewi_flag" not in ad_cols:
        db.execute("ALTER TABLE attendance_daily ADD COLUMN cewi_flag TEXT NOT NULL DEFAULT 'N'")
        applied.append("attendance_daily.cewi_flag")
        # CEWI used to ride on the Meal checkbox - backfill so already-entered
        # days keep computing CEWI the same way until HR ticks/unticks the
        # new separate checkbox going forward.
        n = db.execute("UPDATE attendance_daily SET cewi_flag = meal_allowance_flag").rowcount
        applied.append(f"attendance_daily: backfilled cewi_flag from meal_allowance_flag on {n} row(s)")

    am_cols = [r[1] for r in db.execute("PRAGMA table_info(attendance_monthly)").fetchall()]
    if "cewi_eligible_days" not in am_cols:
        db.execute("ALTER TABLE attendance_monthly ADD COLUMN cewi_eligible_days REAL DEFAULT 0")
        applied.append("attendance_monthly.cewi_eligible_days")
        n = db.execute("UPDATE attendance_monthly SET cewi_eligible_days = meal_eligible_days").rowcount
        applied.append(f"attendance_monthly: backfilled cewi_eligible_days from meal_eligible_days on {n} row(s)")
    if "ot_claims" not in existing_tables:
        db.execute("""CREATE TABLE ot_claims (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            claim_date TEXT NOT NULL, time_in TEXT, time_out TEXT,
            ot_before_start TEXT, ot_before_end TEXT, ot_start TEXT, ot_end TEXT,
            ot_hours_1_5 REAL NOT NULL DEFAULT 0,
            ot_hours_2_0 REAL NOT NULL DEFAULT 0, ot_hours_3_0 REAL NOT NULL DEFAULT 0,
            reason TEXT, status TEXT NOT NULL DEFAULT 'Pending', submitted_by TEXT NOT NULL,
            submitted_at TEXT NOT NULL, reviewed_by TEXT, reviewed_at TEXT, review_notes TEXT)""")
        applied.append("table: ot_claims")
    if "ot_claims" in existing_tables:
        ot_claim_cols = [r[1] for r in db.execute("PRAGMA table_info(ot_claims)").fetchall()]
        for col in ("time_in", "time_out", "ot_before_start", "ot_before_end", "ot_start", "ot_end"):
            if col not in ot_claim_cols:
                db.execute(f"ALTER TABLE ot_claims ADD COLUMN {col} TEXT")
                applied.append(f"ot_claims.{col}")

    if "mobile_clockin_enabled" not in emp_cols:
        db.execute("ALTER TABLE employees ADD COLUMN mobile_clockin_enabled TEXT NOT NULL DEFAULT 'N'")
        applied.append("employees.mobile_clockin_enabled")

    if "clockin_locations" not in existing_tables:
        db.execute("""CREATE TABLE clockin_locations (
            id INTEGER PRIMARY KEY AUTOINCREMENT, base TEXT NOT NULL, label TEXT,
            latitude REAL, longitude REAL, radius_meters REAL NOT NULL DEFAULT 300)""")
        applied.append("table: clockin_locations")
    else:
        # Originally one row per Base (base as PRIMARY KEY) - now multiple
        # locations are allowed per Base, so it needs an id and base is no
        # longer unique. SQLite can't drop a PRIMARY KEY via ALTER TABLE,
        # so rebuild the table and copy the existing rows across.
        cl_cols = [r[1] for r in db.execute("PRAGMA table_info(clockin_locations)").fetchall()]
        if "id" not in cl_cols:
            db.execute("""CREATE TABLE clockin_locations_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT, base TEXT NOT NULL, label TEXT,
                latitude REAL, longitude REAL, radius_meters REAL NOT NULL DEFAULT 300)""")
            db.execute("""INSERT INTO clockin_locations_new (base, label, latitude, longitude, radius_meters)
                          SELECT base, label, latitude, longitude, radius_meters FROM clockin_locations""")
            db.execute("DROP TABLE clockin_locations")
            db.execute("ALTER TABLE clockin_locations_new RENAME TO clockin_locations")
            applied.append("clockin_locations: rebuilt with id (multiple locations per Base)")

    if "clockin_location_id" not in emp_cols:
        # Which specific clockin_locations row this employee must clock in
        # at - NULL means "any location under their Base" (free to use
        # either MY1 or MY2, say), which is the default so existing pilot
        # staff aren't blocked until HR assigns them a specific site.
        db.execute("ALTER TABLE employees ADD COLUMN clockin_location_id INTEGER REFERENCES clockin_locations(id)")
        applied.append("employees.clockin_location_id")

    if "company_payments" not in existing_tables:
        # For-record-only log of ad-hoc payments handled outside this
        # system (e.g. approved via WeChat Work) - no payroll impact,
        # just a place to keep a record per employee. Status is typed in
        # by HR to match whatever it already is wherever the payment was
        # actually approved, not a live approval workflow in here.
        db.execute("""CREATE TABLE company_payments (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            payment_date TEXT NOT NULL, reason TEXT NOT NULL, amount REAL NOT NULL,
            status TEXT NOT NULL DEFAULT 'Approved', recorded_at TEXT NOT NULL)""")
        applied.append("table: company_payments")

    if "al_adjustments" not in existing_tables:
        # Per-date detail behind employees.al_bf_days, which used to be
        # just a single number with no record of which specific date(s)
        # it came from (e.g. a replacement day for working a rest day/
        # public holiday) - Linda asked to key in the actual date and
        # reason, not just bump the number. Adding/deleting a row here
        # also adds/subtracts al_bf_days by the same amount (see
        # add_al_adjustment/delete_al_adjustment), so the balance
        # calculation everywhere else in the app (which only reads
        # al_bf_days) doesn't need to change at all.
        db.execute("""CREATE TABLE al_adjustments (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            adj_date TEXT NOT NULL, days REAL NOT NULL, reason TEXT,
            created_at TEXT NOT NULL, created_by TEXT)""")
        applied.append("table: al_adjustments")

    if "al_adjustment_documents" not in existing_tables:
        db.execute("""CREATE TABLE al_adjustment_documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT, adjustment_id INTEGER NOT NULL REFERENCES al_adjustments(id),
            original_name TEXT NOT NULL, stored_name TEXT NOT NULL, uploaded_at TEXT NOT NULL)""")
        applied.append("table: al_adjustment_documents")

    daily_cols = [r[1] for r in db.execute("PRAGMA table_info(attendance_daily)").fetchall()]
    if "late_early_remark" not in daily_cols:
        # Why a Late in / Early out on that day isn't to be deducted (e.g.
        # "Out duty - customer visit"); any text here marks the day excused.
        db.execute("ALTER TABLE attendance_daily ADD COLUMN late_early_remark TEXT")
        applied.append("attendance_daily.late_early_remark")
    if "late_early_type" not in daily_cols:
        # HR's ruling on a Late in / Early out: 'Excused' (no deduction) or
        # 'Personal' (deducted per minute, suggested on the Attendance
        # page); NULL = not decided yet.
        db.execute("ALTER TABLE attendance_daily ADD COLUMN late_early_type TEXT")
        applied.append("attendance_daily.late_early_type")

    if "work_schedule_history" not in existing_tables:
        # Dated log of each employee's Normal Start/End Time, so a change
        # (e.g. Chengdu moving to 8am-5pm from 1 Oct 2026) takes effect from
        # its date only, and earlier dates keep the hours that applied then.
        # employees.standard_start/standard_end stays as "today's" hours,
        # kept in step by _sync_current_schedule.
        db.execute("""CREATE TABLE work_schedule_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            effective_date TEXT NOT NULL, standard_start TEXT, standard_end TEXT, reason TEXT,
            created_at TEXT NOT NULL, created_by TEXT, UNIQUE(emp_id, effective_date))""")
        applied.append("table: work_schedule_history")

    if "leave_change_requests" not in existing_tables:
        # A staff member can't delete/edit their own Approved leave from
        # the Staff Portal (it may already be reflected in attendance,
        # leave balance, or finalized payroll), so this is their way to
        # flag one for HR instead: a message describing what's wrong or
        # that they want it cancelled. HR approves (deletes the leave
        # request, reversing it the same safe way delete_leave_request
        # does) or rejects (leave stays, review_notes explains why) from
        # the same Leave Requests queue as everything else needing a
        # decision.
        db.execute("""CREATE TABLE leave_change_requests (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            leave_request_id INTEGER NOT NULL REFERENCES leave_requests(id),
            emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            message TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'Pending',
            submitted_at TEXT NOT NULL, reviewed_by TEXT, reviewed_at TEXT, review_notes TEXT)""")
        applied.append("table: leave_change_requests")

    if "overseas_assignments" not in existing_tables:
        # One row per posting to an overseas location (e.g. China), for the
        # Long-Service Appreciation policy's 6/9/12-month milestones. The
        # milestone clock runs from start_date - Date Joined isn't right
        # for someone posted overseas partway through their career. NULL
        # end_date = still on assignment. A Home Leave (Malaysia) trip
        # (business_trips) doesn't close this out or reset the clock -
        # only ending the assignment (setting end_date) does.
        db.execute("""CREATE TABLE overseas_assignments (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            base TEXT NOT NULL, start_date TEXT NOT NULL, end_date TEXT, notes TEXT,
            created_at TEXT NOT NULL, created_by TEXT)""")
        applied.append("table: overseas_assignments")

    if "performance_evaluations" not in existing_tables:
        # The China-side performance evaluation form(s) behind a Long-
        # Service Appreciation Payment's merit adjustment - an employee can
        # have several over an assignment, each with its own mark and the
        # scanned/uploaded form itself.
        db.execute("""CREATE TABLE performance_evaluations (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            eval_date TEXT NOT NULL, mark TEXT, notes TEXT,
            original_name TEXT, stored_name TEXT,
            uploaded_at TEXT NOT NULL, uploaded_by TEXT)""")
        applied.append("table: performance_evaluations")

    if "clockin_events" not in existing_tables:
        db.execute("""CREATE TABLE clockin_events (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL REFERENCES employees(emp_id),
            event_type TEXT NOT NULL, event_at TEXT NOT NULL, accepted TEXT NOT NULL,
            latitude REAL NOT NULL, longitude REAL NOT NULL, distance_meters REAL NOT NULL)""")
        applied.append("table: clockin_events")

    if "job_applications" not in existing_tables:
        # Online version of the paper "TM-Job Application Form" - candidates
        # fill this in themselves at the public /careers/apply page (no
        # login), HR reviews/decides at /hr/recruitment. Repeating groups of
        # unbounded length (family particulars, education, employment
        # history, language proficiency) are stored as JSON text rather than
        # child tables - simpler for a form this size, and HR only ever
        # reads them back for display, never queries into them.
        db.execute("""CREATE TABLE job_applications (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            submitted_at TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'New',
            position_applied TEXT,
            photo_stored_name TEXT,
            salutation TEXT, full_name TEXT NOT NULL, chinese_name TEXT, gender TEXT,
            ic_passport_no TEXT, marital_status TEXT, ic_color TEXT,
            date_of_birth TEXT, age TEXT, height_cm TEXT, weight_kg TEXT,
            address TEXT, home_tel_no TEXT, office_tel_no TEXT, home_telephone TEXT,
            handphone_no TEXT, email TEXT, religion TEXT, race TEXT, dialect TEXT,
            place_of_birth TEXT, nationality TEXT,
            driving_license TEXT, driving_license_class TEXT, car_owner TEXT,
            national_service_status TEXT, national_service_ord TEXT,
            national_service_vocation TEXT, national_service_last_rank TEXT,
            family_particulars_json TEXT, education_json TEXT,
            other_qualifications_json TEXT, languages_json TEXT,
            computer_skills TEXT,
            health_illness TEXT, health_illness_details TEXT,
            health_treatment TEXT, health_treatment_details TEXT,
            smoke_vape TEXT, smoke_vape_details TEXT,
            hobbies TEXT, memberships TEXT,
            employment_history_json TEXT,
            notice_period TEXT, earliest_start_date TEXT, expected_salary TEXT,
            reference_1_name TEXT, reference_1_occupation TEXT, reference_1_address TEXT,
            reference_1_tel TEXT, reference_1_years_known TEXT,
            reference_2_name TEXT, reference_2_occupation TEXT, reference_2_address TEXT,
            reference_2_tel TEXT, reference_2_years_known TEXT,
            supp_relatives_in_group TEXT, supp_relatives_in_group_details TEXT,
            supp_family_similar_industry TEXT, supp_family_similar_industry_details TEXT,
            supp_suspended_discharged TEXT, supp_suspended_discharged_details TEXT,
            supp_financial_embarrassment TEXT, supp_financial_embarrassment_details TEXT,
            supp_police_investigation TEXT, supp_police_investigation_details TEXT,
            supp_business_share TEXT, supp_business_share_details TEXT,
            supp_directorship TEXT, supp_directorship_details TEXT,
            emergency_contact_1_name TEXT, emergency_contact_1_relationship TEXT,
            emergency_contact_1_address TEXT, emergency_contact_1_email TEXT,
            emergency_contact_1_home_tel TEXT, emergency_contact_1_office_tel TEXT,
            emergency_contact_1_handphone TEXT,
            emergency_contact_2_name TEXT, emergency_contact_2_relationship TEXT,
            emergency_contact_2_address TEXT, emergency_contact_2_email TEXT,
            emergency_contact_2_home_tel TEXT, emergency_contact_2_office_tel TEXT,
            emergency_contact_2_handphone TEXT,
            declaration_agreed TEXT NOT NULL DEFAULT 'N',
            applicant_signature_name TEXT, declaration_date TEXT,
            decision TEXT, comments TEXT, appointment_department TEXT, official_use_date TEXT,
            reviewed_by TEXT, reviewed_at TEXT)""")
        applied.append("table: job_applications")

    if "job_application_documents" not in existing_tables:
        # Resume/CV, certificates, licenses etc. a candidate attaches to
        # their online application - same storage convention as
        # employee_documents (UPLOAD_DIR/<folder>/<uuid>_<original name>).
        db.execute("""CREATE TABLE job_application_documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            application_id INTEGER NOT NULL REFERENCES job_applications(id),
            doc_type TEXT NOT NULL, original_name TEXT NOT NULL, stored_name TEXT NOT NULL,
            uploaded_at TEXT NOT NULL)""")
        applied.append("table: job_application_documents")

    # Checked live (not against the existing_tables snapshot from before
    # this function ran) so this also applies right after the CREATE TABLE
    # above on a brand-new database.
    job_app_cols = [r[1] for r in db.execute("PRAGMA table_info(job_applications)").fetchall()]
    if "assigned_reviewer_username" not in job_app_cols:
        # Which hr_users account (a department manager with
        # can_review_recruitment='Y') this specific application is handed
        # to for review - NULL means unassigned, still HR's own to handle.
        # Manual per-application assignment, same idea as
        # employees.leave_approver_username, since applications only carry
        # a free-text position, not a real department field.
        db.execute("ALTER TABLE job_applications ADD COLUMN assigned_reviewer_username TEXT")
        applied.append("job_applications.assigned_reviewer_username")

    for col in ("bank_name", "bank_account_no", "epf_no", "tax_no"):
        if col not in job_app_cols:
            # HR-filled-in once hiring is confirmed, not part of the
            # candidate's own online submission - lives in the For
            # Official Use section alongside Decision/Status.
            db.execute(f"ALTER TABLE job_applications ADD COLUMN {col} TEXT")
            applied.append(f"job_applications.{col}")

    if "bank_info_token" not in job_app_cols:
        # Long random token, generated on demand (see
        # _get_or_create_bank_info_token), that lets HR send the candidate
        # a no-login link to fill in their own Bank Name/Account No/EPF
        # No/Tax No directly into this application, instead of HR relaying
        # it by hand - same "unguessable link, no account needed" shape as
        # /careers/apply itself.
        db.execute("ALTER TABLE job_applications ADD COLUMN bank_info_token TEXT")
        applied.append("job_applications.bank_info_token")

    ph_cols = [r[1] for r in db.execute("PRAGMA table_info(public_holidays)").fetchall()]
    if "state" not in ph_cols:
        # Which employees.base (MY/ZJ/CD) this holiday applies to - each
        # site sets its own exact dates, so every existing row predates
        # this and was Malaysia's calendar, defaulting to 'MY' rather
        # than silently applying to China staff too.
        db.execute("ALTER TABLE public_holidays ADD COLUMN state TEXT NOT NULL DEFAULT 'MY'")
        applied.append("public_holidays.state")

    db.execute("UPDATE hr_users SET can_approve_leave='Y', can_approve_appraisal='Y' WHERE username='kee'")
    yang_password = request.form.get("yang_password", "")
    if not db.execute("SELECT 1 FROM hr_users WHERE username='yang'").fetchone():
        db.execute(
            "INSERT INTO hr_users (username, password_hash, full_name, created_at, role, can_approve_leave, can_approve_appraisal, can_approve_ot) VALUES (?,?,?,?,?,?,?,?)",
            ("yang", generate_password_hash(yang_password), "Yang Hui",
             datetime.datetime.now().isoformat(timespec="seconds"), "approver", "N", "Y", "Y"),
        )
        applied.append("hr_users: yang (created)")
    elif yang_password and request.form.get("reset_yang_password") == "1":
        db.execute("UPDATE hr_users SET password_hash=? WHERE username='yang'", (generate_password_hash(yang_password),))
        applied.append("hr_users: yang (password reset)")
    if db.execute("SELECT 1 FROM hr_users WHERE username='yang' AND can_approve_ot != 'Y'").fetchone():
        db.execute("UPDATE hr_users SET can_approve_ot='Y' WHERE username='yang'")
        applied.append("hr_users: yang (can_approve_ot)")
    db.commit()
    return "OK - applied: " + (", ".join(applied) if applied else "(nothing new, already up to date)"), 200


@app.route("/hr/seed-ot-claims", methods=["POST"])
def hr_seed_ot_claims():
    """One-time helper: flags an employee ot_approval_required='Y' and
    inserts one or more Pending OT claims on their behalf, so OT that
    predates the OT Claim approval flow can be re-recorded properly
    through it (for review/approval by the employee's OT approver)
    without a live HR session. Does not touch attendance/payroll itself -
    that only happens once a claim is actually approved, same as any
    other OT claim. Same RESTORE_TOKEN gate as the other one-time routes;
    safe to re-run (each call just inserts more Pending claims).

    Expected JSON body: {"emp_id": "I001", "claims": [
        {"claim_date": "2026-08-17", "time_in": "08:30", "time_out": "17:45",
         "ot_before_start": "06:15", "ot_before_end": "08:30",
         "ot_start": "17:30", "ot_end": "17:45",
         "ot_hours_1_5": 1.5, "ot_hours_2_0": 0, "ot_hours_3_0": 0,
         "reason": "..."}, ...]}
    ot_hours_* are taken exactly as given, not recomputed from the time
    fields - those are stored for the record only (e.g. hours already
    hand-totaled from a signed paper claim form, which may round
    differently than a fresh calculation would).
    """
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    payload = json.loads(request.files["data"].read())
    db = get_db()
    emp_id = payload["emp_id"]
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return f"Refused: unknown emp_id {emp_id}", 400
    db.execute("UPDATE employees SET ot_approval_required='Y' WHERE emp_id=?", (emp_id,))
    now = datetime.datetime.now().isoformat(timespec="seconds")
    written = 0
    for claim in payload.get("claims", []):
        db.execute(
            """INSERT INTO ot_claims (emp_id, claim_date, time_in, time_out,
                   ot_before_start, ot_before_end, ot_start, ot_end,
                   ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, reason, status, submitted_by, submitted_at)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,'Pending','HR',?)""",
            (emp_id, claim["claim_date"], claim.get("time_in"), claim.get("time_out"),
             claim.get("ot_before_start"), claim.get("ot_before_end"),
             claim.get("ot_start"), claim.get("ot_end"),
             claim.get("ot_hours_1_5", 0) or 0,
             claim.get("ot_hours_2_0", 0) or 0, claim.get("ot_hours_3_0", 0) or 0,
             claim.get("reason"), now),
        )
        written += 1
    db.commit()
    return f"OK - flagged {emp_id} ot_approval_required=Y, wrote {written} pending OT claim(s)", 200


@app.route("/hr/seed-approved-ot-claims", methods=["POST"])
def hr_seed_approved_ot_claims():
    """One-time helper: inserts one or more already-Approved OT claims on
    an employee's behalf and immediately applies them to
    attendance/payroll - for a signed paper OT claim form HR is keying in
    after the fact, where there's no separate approval step left to do.
    Unlike /hr/seed-ot-claims (which always inserts Pending), this both
    writes the claim as Approved AND calls _apply_ot_claim_to_attendance
    for each one, exactly like a real reviewer clicking Approve would.
    Optionally corrects day_type on specific dates (e.g. a freshly-created
    attendance_daily row defaults to WORKED, which is wrong for a public
    holiday or rest day that had no row yet this month) via
    day_type_fixes. Same RESTORE_TOKEN gate as the other one-time routes;
    safe to re-run only if the prior attempt's claims were deleted first -
    otherwise re-running double-counts the hours.

    Expected JSON body: {"emp_id": "K002", "claims": [
        {"claim_date": "2026-09-04", "ot_before_start": "06:30", "ot_before_end": "08:30",
         "ot_start": "17:30", "ot_end": "18:00",
         "ot_hours_1_5": 2.5, "ot_hours_2_0": 0, "ot_hours_3_0": 0,
         "reason": "Send worker"}, ...],
      "day_type_fixes": {"2026-09-16": "PH", "2026-09-27": "REST"}}
    """
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    payload = json.loads(request.files["data"].read())
    db = get_db()
    emp_id = payload["emp_id"]
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return f"Refused: unknown emp_id {emp_id}", 400
    now = datetime.datetime.now().isoformat(timespec="seconds")
    written = 0
    for claim in payload.get("claims", []):
        ot_1_5 = claim.get("ot_hours_1_5", 0) or 0
        ot_2_0 = claim.get("ot_hours_2_0", 0) or 0
        ot_3_0 = claim.get("ot_hours_3_0", 0) or 0
        db.execute(
            """INSERT INTO ot_claims (emp_id, claim_date, time_in, time_out,
                   ot_before_start, ot_before_end, ot_start, ot_end,
                   ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, reason, status,
                   submitted_by, submitted_at, reviewed_by, reviewed_at)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,'Approved',?,?,?,?)""",
            (emp_id, claim["claim_date"], claim.get("time_in"), claim.get("time_out"),
             claim.get("ot_before_start"), claim.get("ot_before_end"),
             claim.get("ot_start"), claim.get("ot_end"),
             ot_1_5, ot_2_0, ot_3_0,
             claim.get("reason"), "HR (paper OT form)", now, "HR", now),
        )
        _apply_ot_claim_to_attendance(db, emp_id, claim["claim_date"], None, None, ot_1_5, ot_2_0, ot_3_0, claim.get("reason"))
        written += 1
    touched_months = set()
    for date_str, day_type in payload.get("day_type_fixes", {}).items():
        db.execute(
            "UPDATE attendance_daily SET day_type=? WHERE emp_id=? AND date=?",
            (day_type, emp_id, date_str),
        )
        year, month, _day = (int(p) for p in date_str.split("-"))
        touched_months.add((year, month))
    for year, month in touched_months:
        _sync_daily_to_monthly(db, emp_id, year, month)
    db.commit()
    return f"OK - wrote {written} Approved OT claim(s) for {emp_id}, applied to attendance/payroll", 200


@app.route("/hr/correct-approved-ot-claim", methods=["POST"])
def hr_correct_approved_ot_claim():
    """One-time fix: corrects an already-Approved OT claim's hours (e.g.
    rounding an odd duration like 20 minutes to the nearest 15-minute
    increment per company convention) and reflects the same delta in that
    date's attendance_daily row, then re-syncs the month - since the
    claim's hours were already applied once, this adjusts by the
    difference rather than re-applying the new totals outright. Also
    accepts new time_in/time_out for attendance_daily if given, to keep
    the displayed clock times consistent with the corrected duration.
    Same RESTORE_TOKEN gate as the other one-time routes.

    Expected JSON body: {"claim_id": 29,
      "ot_hours_1_5": 2.25, "ot_hours_2_0": 0, "ot_hours_3_0": 0,
      "time_in": "06:30", "time_out": "17:45"}
    """
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    payload = json.loads(request.files["data"].read())
    db = get_db()
    claim = db.execute("SELECT * FROM ot_claims WHERE id=?", (payload["claim_id"],)).fetchone()
    if claim is None:
        return "Refused: claim not found", 400
    if claim["status"] != "Approved":
        return "Refused: only an already-Approved claim needs this correction", 400
    new_1_5 = payload.get("ot_hours_1_5", claim["ot_hours_1_5"])
    new_2_0 = payload.get("ot_hours_2_0", claim["ot_hours_2_0"])
    new_3_0 = payload.get("ot_hours_3_0", claim["ot_hours_3_0"])
    delta_1_5 = new_1_5 - (claim["ot_hours_1_5"] or 0)
    delta_2_0 = new_2_0 - (claim["ot_hours_2_0"] or 0)
    delta_3_0 = new_3_0 - (claim["ot_hours_3_0"] or 0)
    db.execute(
        "UPDATE ot_claims SET ot_hours_1_5=?, ot_hours_2_0=?, ot_hours_3_0=? WHERE id=?",
        (new_1_5, new_2_0, new_3_0, claim["id"]),
    )
    db.execute(
        """UPDATE attendance_daily SET
             ot_hours_1_5 = COALESCE(ot_hours_1_5,0) + ?,
             ot_hours_2_0 = COALESCE(ot_hours_2_0,0) + ?,
             ot_hours_3_0 = COALESCE(ot_hours_3_0,0) + ?,
             time_in = COALESCE(?, time_in), time_out = COALESCE(?, time_out)
           WHERE emp_id=? AND date=?""",
        (delta_1_5, delta_2_0, delta_3_0, payload.get("time_in"), payload.get("time_out"),
         claim["emp_id"], claim["claim_date"]),
    )
    year, month, _day = (int(p) for p in claim["claim_date"].split("-"))
    _sync_daily_to_monthly(db, claim["emp_id"], year, month)
    db.commit()
    return (f"OK - claim {claim['id']} corrected to {new_1_5}/{new_2_0}/{new_3_0}h, "
            f"attendance_daily adjusted by {delta_1_5:+g}/{delta_2_0:+g}/{delta_3_0:+g}h"), 200


@app.route("/hr/ot-claims-cleanup", methods=["POST"])
def hr_ot_claims_cleanup():
    """One-time helper to reject specific OT claim IDs directly (e.g. to
    remove accidental duplicates from a scripted seed) without a live HR
    session. Only touches rows still Pending, so it can't undo a decision
    someone already made through the normal approval UI. Same
    RESTORE_TOKEN gate as the other one-time routes."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    ids = [int(x) for x in request.form.get("ids", "").split(",") if x.strip()]
    notes = request.form.get("review_notes") or None
    db = get_db()
    now = datetime.datetime.now().isoformat(timespec="seconds")
    updated = 0
    for claim_id in ids:
        cur = db.execute(
            """UPDATE ot_claims SET status='Rejected', reviewed_by='HR', reviewed_at=?, review_notes=?
               WHERE id=? AND status='Pending'""",
            (now, notes, claim_id),
        )
        updated += cur.rowcount
    db.commit()
    return f"OK - rejected {updated} claim(s)", 200


@app.route("/hr/set-work-pattern", methods=["POST"])
def hr_set_work_pattern():
    """One-off helper to set employees.work_pattern for a batch of emp_ids
    without a live HR session - e.g. tagging China HQ staff on an
    alternating-Saturday schedule as "2 Off Day (Saturday)". Same
    RESTORE_TOKEN gate as the other one-time routes.

    Form fields: emp_ids (comma-separated), work_pattern."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    emp_ids = [e.strip() for e in request.form.get("emp_ids", "").split(",") if e.strip()]
    work_pattern = request.form.get("work_pattern", "").strip()
    if not emp_ids or not work_pattern:
        return "Refused: emp_ids and work_pattern are required", 400
    db = get_db()
    updated = 0
    for emp_id in emp_ids:
        cur = db.execute("UPDATE employees SET work_pattern=? WHERE emp_id=?", (work_pattern, emp_id))
        updated += cur.rowcount
    db.commit()
    return f"OK - set work_pattern={work_pattern!r} for {updated} employee(s)", 200


@app.route("/hr/delete-attendance-daily", methods=["POST"])
def hr_delete_attendance_daily():
    """One-off helper to remove specific attendance_daily rows without a
    live HR session - e.g. undoing a wrongly-guessed OFF/REST day so the
    date goes back to having no record (pending a real clock-in or leave
    application), rather than a fabricated status. Recomputes
    attendance_monthly for every emp/month actually touched. Same
    RESTORE_TOKEN gate as the other one-time routes.

    Expected JSON body: {"EMP_ID": ["YYYY-MM-DD", ...], ...}
    """
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    payload = json.loads(request.files["data"].read())
    db = get_db()
    known_emp_ids = {r["emp_id"] for r in db.execute("SELECT emp_id FROM employees").fetchall()}
    deleted = 0
    months_touched = set()
    for emp_id, dates in payload.items():
        if emp_id not in known_emp_ids:
            return f"Refused: unknown emp_id {emp_id}", 400
        for date_str in dates:
            cur = db.execute("DELETE FROM attendance_daily WHERE emp_id=? AND date=?", (emp_id, date_str))
            deleted += cur.rowcount
            year, month, _day = (int(p) for p in date_str.split("-"))
            months_touched.add((emp_id, year, month))
    for emp_id, year, month in months_touched:
        _sync_daily_to_monthly(db, emp_id, year, month)
    db.commit()
    return f"OK - deleted {deleted} row(s), resynced {len(months_touched)} employee-month(s)", 200


@app.route("/hr/import-historical-payroll", methods=["POST"])
def hr_import_historical_payroll():
    """One-time replacement of Jan-Jul 2026 payroll_runs figures with the
    real numbers from the user's own source Excel files, for months that
    were finalized before the PCB year-to-date history fix existed and so
    had systematically wrong PCB (and, for some employees, EPF/SKBBK) -
    see the "just follow my excel" decision. Refuses anything August 2026
    or later so the accurate live-engine months can never be touched.
    Same RESTORE_TOKEN gate as the other one-time migration routes above;
    safe to re-run (upserts on the emp_id/year/month key)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    file = request.files.get("file")
    if file is None or file.filename == "":
        return "No file uploaded", 400
    records = json.load(file)
    db = get_db()
    known_emp_ids = {r["emp_id"] for r in db.execute("SELECT emp_id FROM employees").fetchall()}
    for r in records:
        if (r["year"], r["month"]) >= (2026, 8):
            return f"Refused: record for {r['emp_id']} {r['year']}-{r['month']:02d} is Aug 2026 or later - this import is Jan-Jul 2026 only", 400
        if r["emp_id"] not in known_emp_ids:
            return f"Refused: unknown emp_id {r['emp_id']}", 400
    now = datetime.datetime.now().isoformat(timespec="seconds")
    written = []
    for r in records:
        db.execute(
            """INSERT INTO payroll_runs (
                emp_id, year, month, basic_salary, fixed_allowance, variable_allowance,
                working_days_in_month, days_worked, paid_leave_days, unpaid_days, unpaid_deduction,
                ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_pay_1_5, ot_pay_2_0, ot_pay_3_0,
                ot_hourly_rate, ot_pay, days_employed, prorate_factor, transport_allowance,
                meal_allowance, cewi_allowance, gross_pay, epf_employee, additional_epf_employee,
                epf_employer, socso_employee, socso_employer, eis_employee, eis_employer, pcb,
                skbbk_employee, hrd_levy_employer, other_deduction, other_deduction_desc,
                total_deductions, net_pay, finalized_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(emp_id, year, month) DO UPDATE SET
                basic_salary=excluded.basic_salary, fixed_allowance=excluded.fixed_allowance,
                variable_allowance=excluded.variable_allowance,
                working_days_in_month=excluded.working_days_in_month,
                days_worked=excluded.days_worked, paid_leave_days=excluded.paid_leave_days,
                unpaid_days=excluded.unpaid_days, unpaid_deduction=excluded.unpaid_deduction,
                ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
                ot_hours_3_0=excluded.ot_hours_3_0, ot_pay_1_5=excluded.ot_pay_1_5,
                ot_pay_2_0=excluded.ot_pay_2_0, ot_pay_3_0=excluded.ot_pay_3_0,
                ot_hourly_rate=excluded.ot_hourly_rate, ot_pay=excluded.ot_pay,
                days_employed=excluded.days_employed, prorate_factor=excluded.prorate_factor,
                transport_allowance=excluded.transport_allowance,
                meal_allowance=excluded.meal_allowance, cewi_allowance=excluded.cewi_allowance,
                gross_pay=excluded.gross_pay, epf_employee=excluded.epf_employee,
                additional_epf_employee=excluded.additional_epf_employee,
                epf_employer=excluded.epf_employer, socso_employee=excluded.socso_employee,
                socso_employer=excluded.socso_employer, eis_employee=excluded.eis_employee,
                eis_employer=excluded.eis_employer, pcb=excluded.pcb,
                skbbk_employee=excluded.skbbk_employee, hrd_levy_employer=excluded.hrd_levy_employer,
                other_deduction=excluded.other_deduction, other_deduction_desc=excluded.other_deduction_desc,
                total_deductions=excluded.total_deductions, net_pay=excluded.net_pay,
                finalized_at=excluded.finalized_at""",
            (
                r["emp_id"], r["year"], r["month"], r["basic_salary"], r["fixed_allowance"],
                r["variable_allowance"], r["working_days_in_month"], r["days_worked"],
                r["paid_leave_days"], r["unpaid_days"], r["unpaid_deduction"],
                r["ot_hours_1_5"], r["ot_hours_2_0"], r["ot_hours_3_0"],
                r["ot_pay_1_5"], r["ot_pay_2_0"], r["ot_pay_3_0"],
                r["ot_hourly_rate"], r["ot_pay"], r["days_employed"], r["prorate_factor"],
                r["transport_allowance"], r["meal_allowance"], r["cewi_allowance"],
                r["gross_pay"], r["epf_employee"], r["additional_epf_employee"],
                r["epf_employer"], r["socso_employee"], r["socso_employer"],
                r["eis_employee"], r["eis_employer"], r["pcb"],
                r["skbbk_employee"], r["hrd_levy_employer"], r["other_deduction"], r["other_deduction_desc"],
                r["total_deductions"], r["net_pay"], now,
            ),
        )
        db.execute(
            """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
               VALUES (?,?,?,?,?,?)
               ON CONFLICT(emp_id, year, month) DO UPDATE SET
                 gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
                 pcb_deducted=excluded.pcb_deducted""",
            (r["emp_id"], r["year"], r["month"], r["gross_pay"], r["epf_employee"], r["pcb"]),
        )
        written.append(f"{r['emp_id']} {r['year']}-{r['month']:02d}")
    db.commit()
    return f"OK - imported {len(written)} records: " + ", ".join(written), 200


@app.route("/hr/backup-database")
def hr_backup_database():
    """Downloads the live payroll.db as-is - a manual safety copy, since
    the current Railway plan doesn't include automatic backups. Same
    RESTORE_TOKEN gate as the other one-time routes; read-only, makes no
    changes."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.args.get("token") != token:
        abort(404)
    return send_from_directory(
        DATA_DIR, "payroll.db", as_attachment=True,
        download_name=f"payroll_backup_{datetime.date.today().isoformat()}.db",
    )


@app.route("/hr/scheduled-backup")
def hr_scheduled_backup():
    """Downloads the live payroll.db as-is, for an unattended scheduled
    backup (e.g. Windows Task Scheduler) rather than a person manually
    fetching one. Deliberately gated by its own BACKUP_TOKEN env var, kept
    separate from RESTORE_TOKEN - RESTORE_TOKEN also unlocks every one-off
    data-fix route in this file and is added/removed by hand around each
    use, whereas this is meant to sit on permanently so backups keep
    running unattended. BACKUP_TOKEN only ever reaches this one read-only
    download - it's checked nowhere else."""
    token = os.environ.get("BACKUP_TOKEN")
    if not token or request.args.get("token") != token:
        abort(404)
    return send_from_directory(
        DATA_DIR, "payroll.db", as_attachment=True,
        download_name=f"payroll_backup_{datetime.date.today().isoformat()}.db",
    )


@app.route("/hr/backup-now")
def hr_backup_now():
    """Admin-only, login-gated download of a consistent copy of the live database (SQLite's own online-backup
    copy, so it is safe while the app is running). The one-click backup for a person who is signed in - the
    token routes above are for unattended / emergency use."""
    if session.get("hr_role") != "admin":
        abort(403)
    import tempfile
    fd, tmp_path = tempfile.mkstemp(suffix=".db")
    os.close(fd)
    try:
        src, dst = sqlite3.connect(DB_PATH), sqlite3.connect(tmp_path)
        src.backup(dst)
        dst.close()
        src.close()
        with open(tmp_path, "rb") as f:
            data = f.read()
    finally:
        try:
            os.remove(tmp_path)
        except OSError:
            pass
    name = f"payroll_backup_{datetime.datetime.now(MYT).strftime('%Y-%m-%d_%H%M%S')}.db"
    return Response(data, mimetype="application/octet-stream",
                    headers={"Content-Disposition": f"attachment; filename={name}"})


@app.route("/hr/backup-now-uploads")
def hr_backup_now_uploads():
    """Admin-only, login-gated zip of the uploads/ folder (photos, IC copies, receipts, other documents)."""
    if session.get("hr_role") != "admin":
        abort(403)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for root, _dirs, files in os.walk(UPLOAD_DIR):
            for fname in files:
                full_path = os.path.join(root, fname)
                zf.write(full_path, os.path.relpath(full_path, UPLOAD_DIR))
    name = f"uploads_backup_{datetime.datetime.now(MYT).strftime('%Y-%m-%d_%H%M%S')}.zip"
    return Response(buf.getvalue(), mimetype="application/zip",
                    headers={"Content-Disposition": f"attachment; filename={name}"})


@app.route("/hr/backup-uploads")
def hr_backup_uploads():
    """Downloads the uploads/ folder (photos, IC copies, receipts, other
    employee documents) as a single zip. Same RESTORE_TOKEN gate; read-only."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.args.get("token") != token:
        abort(404)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for root, _dirs, files in os.walk(UPLOAD_DIR):
            for fname in files:
                full_path = os.path.join(root, fname)
                zf.write(full_path, os.path.relpath(full_path, UPLOAD_DIR))
    buf.seek(0)
    filename = f"uploads_backup_{datetime.date.today().isoformat()}.zip"
    return Response(
        buf.getvalue(),
        mimetype="application/zip",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


ADJUSTABLE_ATTENDANCE_FIELDS = {
    "days_worked", "al_days", "mc_days", "hl_days", "ul_days", "other_paid_leave",
    "ph_days", "off_days", "rest_days", "absent_days", "working_days_in_month",
}


@app.route("/hr/adjust-attendance", methods=["POST"])
def hr_adjust_attendance():
    """One-off correction to a single attendance_monthly field for one
    employee/month (e.g. adding MC days from a paper leave slip), without
    disturbing the rest of that month's figures the way a full
    daily-attendance resync would if only some days were known. Adds
    `delta` to whatever the field currently holds (0 if no row exists
    yet). Same RESTORE_TOKEN gate as the other one-time routes."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    emp_id = request.form.get("emp_id")
    year = request.form.get("year", type=int)
    month = request.form.get("month", type=int)
    field = request.form.get("field")
    delta = request.form.get("delta", type=float)
    if field not in ADJUSTABLE_ATTENDANCE_FIELDS:
        return f"Refused: field must be one of {sorted(ADJUSTABLE_ATTENDANCE_FIELDS)}", 400
    db = get_db()
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return f"Refused: unknown emp_id {emp_id}", 400
    db.execute(
        f"""INSERT INTO attendance_monthly (emp_id, year, month, {field}) VALUES (?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET {field} = COALESCE({field}, 0) + ?""",
        (emp_id, year, month, delta, delta),
    )
    db.commit()
    new_val = db.execute(
        f"SELECT {field} FROM attendance_monthly WHERE emp_id=? AND year=? AND month=?",
        (emp_id, year, month),
    ).fetchone()[0]
    return f"OK - {emp_id} {year}-{month:02d} {field} adjusted by {delta:+g}, now {new_val}", 200


@app.route("/hr/seed-attendance-daily", methods=["POST"])
def hr_seed_attendance_daily():
    """One-time helper: accepts a JSON payload of daily attendance rows for
    one or more employees and writes them via the same path the Daily
    Attendance page itself uses (upsert into attendance_daily, then
    recompute attendance_monthly), so a real attendance sheet can be keyed
    in directly without an HR session. Same RESTORE_TOKEN gate as the
    other one-time routes; safe to re-run (upserts on emp_id/date).

    Expected JSON body: {"EMP_ID": {"YYYY-MM-DD": {"day_type": "WORKED",
    "time_in": "08:30", "time_out": "17:30", "meal": "Y",
    "ot_hours_1_5": 0, "ot_hours_2_0": 0, "ot_hours_3_0": 0,
    "ot_reason": null, "cewi": "Y"}, ...}, ...}
    "cewi" is optional - left out, the day's existing CEWI flag is kept.
    """
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    payload = json.loads(request.files["data"].read())
    db = get_db()
    known_emp_ids = {r["emp_id"] for r in db.execute("SELECT emp_id FROM employees").fetchall()}
    months_touched = set()
    written = 0
    for emp_id, day_rows in payload.items():
        if emp_id not in known_emp_ids:
            return f"Refused: unknown emp_id {emp_id}", 400
        for date_str, d in day_rows.items():
            year, month, _day = (int(p) for p in date_str.split("-"))
            db.execute(
                """INSERT INTO attendance_daily (
                       emp_id, date, day_type, time_in, time_out, meal_allowance_flag,
                       ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_reason, cewi_flag
                   ) VALUES (?,?,?,?,?,?,?,?,?,?,COALESCE(?, 'N'))
                   ON CONFLICT(emp_id, date) DO UPDATE SET
                     day_type=excluded.day_type, time_in=excluded.time_in, time_out=excluded.time_out,
                     meal_allowance_flag=excluded.meal_allowance_flag,
                     ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
                     ot_hours_3_0=excluded.ot_hours_3_0, ot_reason=excluded.ot_reason,
                     cewi_flag=COALESCE(?, cewi_flag)""",
                (emp_id, date_str, d.get("day_type", "WORKED"), d.get("time_in") or None,
                 d.get("time_out") or None, d.get("meal", "N"),
                 d.get("ot_hours_1_5", 0) or 0, d.get("ot_hours_2_0", 0) or 0,
                 d.get("ot_hours_3_0", 0) or 0, d.get("ot_reason") or None,
                 d.get("cewi"), d.get("cewi")),
            )
            written += 1
            months_touched.add((emp_id, year, month))
    for emp_id, year, month in months_touched:
        _sync_daily_to_monthly(db, emp_id, year, month)
    db.commit()
    return f"OK - wrote {written} daily rows across {len(months_touched)} employee-month(s)", 200


@app.route("/hr/backfill-ot-reasons", methods=["POST"])
def hr_backfill_ot_reasons():
    """One-time helper: fills each day's blank OT Reason on attendance_daily
    from its Approved OT claim's reason (claims approved before the reason
    was copied across). Never overwrites a reason already typed in. Same
    RESTORE_TOKEN gate as the other one-time routes; safe to re-run.
    Optional form fields: emp_id, year, month to narrow it; dry_run=1 only
    reports."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    where, params = ["oc.status='Approved'", "oc.reason IS NOT NULL", "oc.reason != ''"], []
    if request.form.get("emp_id"):
        where.append("oc.emp_id=?"); params.append(request.form["emp_id"])
    year, month = request.form.get("year", type=int), request.form.get("month", type=int)
    if year and month:
        where.append("oc.claim_date LIKE ?"); params.append(f"{year:04d}-{month:02d}-%")
    claims = db.execute(
        f"""SELECT oc.emp_id, oc.claim_date, oc.reason FROM ot_claims oc
            JOIN attendance_daily ad ON ad.emp_id = oc.emp_id AND ad.date = oc.claim_date
            WHERE {' AND '.join(where)} AND (ad.ot_reason IS NULL OR ad.ot_reason = '')""",
        params,
    ).fetchall()
    if request.form.get("dry_run") != "1":
        for c in claims:
            db.execute("UPDATE attendance_daily SET ot_reason=? WHERE emp_id=? AND date=?",
                       (c["reason"], c["emp_id"], c["claim_date"]))
        db.commit()
    return ("DRY RUN - would fill " if request.form.get("dry_run") == "1" else "OK - filled ") + f"{len(claims)} day(s)", 200


@app.route("/hr/bulk-set-medical-claim-limit", methods=["POST"])
def hr_bulk_set_medical_claim_limit():
    """One-time fix: sets the company-standard RM500/year medical claim
    limit for every employee who doesn't already have a custom (nonzero)
    limit set. Same RESTORE_TOKEN gate as the other one-time routes above;
    safe to re-run since it only ever touches rows still at 0/NULL."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    cur = db.execute(
        "UPDATE employees SET medical_claim_limit=500 WHERE medical_claim_limit IS NULL OR medical_claim_limit=0"
    )
    db.commit()
    return f"OK - updated {cur.rowcount} employee(s) to RM500/year", 200


@app.route("/hr/bulk-set-al-bf", methods=["POST"])
def hr_bulk_set_al_bf():
    """One-time fix: sets 2025 AL Brought Forward = 2 for the specific
    employees confirmed against Linda's 2026 Leave Record spreadsheet
    (everyone else on that sheet shows B/F 0). Same RESTORE_TOKEN gate as
    the other one-time routes above; safe to re-run since it just sets an
    explicit value for these emp_ids."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_ids = ["A006", "L001", "M001", "M002", "N001", "R001", "S001"]
    cur = db.executemany(
        "UPDATE employees SET al_bf_days=2 WHERE emp_id=?",
        [(e,) for e in emp_ids],
    )
    db.commit()
    return f"OK - set al_bf_days=2 for {cur.rowcount} employee(s): {', '.join(emp_ids)}", 200


@app.route("/hr/backfill-leave-attendance-daily", methods=["POST"])
def hr_backfill_leave_attendance_daily():
    """One-time fix: already-approved leave requests only ever updated
    attendance_monthly (via _sync_leave_to_attendance), never the
    attendance_daily day-by-day table, so approved leave looked like
    unrecorded/blank days on Daily Attendance and the all-staff view.
    Approvals from now on call _sync_leave_to_attendance_daily directly
    (see review_leave_request); this backfills every request approved
    before that existed. Does not touch attendance_monthly - those
    totals are already correct. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    approved = db.execute("SELECT * FROM leave_requests WHERE status='Approved'").fetchall()
    for lr in approved:
        _sync_leave_to_attendance_daily(db, lr)
    db.commit()
    return f"OK - backfilled attendance_daily for {len(approved)} approved leave request(s)", 200


@app.route("/hr/backfill-unrecorded-leave-attendance", methods=["POST"])
def hr_backfill_unrecorded_leave_attendance():
    """One-time fix: approving an 'Unrecorded Leave' Movement Notice never
    touched attendance at all (unlike a Leave Request) - approved notices
    from before this existed left their date range looking like a
    genuinely blank/unexplained attendance gap. Backfills both
    attendance_monthly (other_paid_leave) and attendance_daily
    (OTHER_PAID) for every already-approved 'Unrecorded Leave' notice.
    Re-running would double-count attendance_monthly (it adds, it doesn't
    upsert an absolute value), so this is NOT safe to call twice - unlike
    the other backfill routes above."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    trips = db.execute(
        "SELECT * FROM business_trips WHERE status='Approved' AND notice_type='Unrecorded Leave'"
    ).fetchall()
    for t in trips:
        _sync_days_to_attendance_monthly(db, t["emp_id"], t["start_date"], t["end_date"], "other_paid_leave")
        _sync_days_to_attendance_daily(db, t["emp_id"], t["start_date"], t["end_date"], "OTHER_PAID")
    db.commit()
    return f"OK - backfilled attendance for {len(trips)} approved Unrecorded Leave notice(s)", 200


@app.route("/hr/bulk-set-standard-hours", methods=["POST"])
def hr_bulk_set_standard_hours():
    """One-time fix: factory-floor employees (work_pattern Manual or 2 Off
    Day (Saturday)) had Normal Start/End Time stored as 08:00-17:00 for
    almost everyone, but their actual clock-in/out data consistently
    shows ~07:30 in / ~17:30 out (83% clock in during the 7am hour, 96%
    clock out during the 5pm hour) - confirmed with Linda as the real
    shift. Sets standard_start/standard_end=07:30/17:30 for every
    active employee on one of those two work patterns, so the late-in/
    early-out highlight on Daily Attendance checks against the real
    shift instead of a wrong default."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    cur = db.execute(
        """UPDATE employees SET standard_start='07:30', standard_end='17:30'
           WHERE status != 'Inactive' AND work_pattern IN ('Manual', '2 Off Day (Saturday)')"""
    )
    db.commit()
    return f"OK - set standard_start/end=07:30/17:30 for {cur.rowcount} employee(s)", 200


@app.route("/hr/bulk-set-base", methods=["POST"])
def hr_bulk_set_base():
    """One-time fix: sets Base=ZJ for the 4 employees confirmed against
    Linda's "8月份考勤.xlsx" attendance export (Imran Hakimi, Muhammad
    Aminin, Muhammad Asrin Hakimi, Muhammad Haziq Faiz) - these are the
    same 4 whose clock-in pattern didn't match the Johor Bahru factory
    floor's 07:30 shift. Safe to re-run since it just sets an explicit
    value for these emp_ids."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_ids = ["I002", "M006", "M007", "M008"]
    cur = db.executemany(
        "UPDATE employees SET base='ZJ' WHERE emp_id=?",
        [(e,) for e in emp_ids],
    )
    db.commit()
    return f"OK - set base=ZJ for {cur.rowcount} employee(s): {', '.join(emp_ids)}", 200


@app.route("/hr/bulk-set-base-cd", methods=["POST"])
def hr_bulk_set_base_cd():
    """One-time fix: sets Base=CD for the active employees Linda confirmed
    are Chengdu-based whose Base was still blank (the Johor Bahru-looking
    names from 新山工厂员工8月打卡明细.xlsx that she confirmed a second
    time are actually CD, not MY, despite the filename). Only touches
    rows that are still NULL, so it won't clobber anything already set
    (e.g. by Linda herself via Employee Edit) - safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_ids = ["A001", "A002", "A005", "A006", "C001", "L001", "M001", "M002", "M004", "M005",
               "N001", "R001", "S001"]
    cur = db.executemany(
        "UPDATE employees SET base='CD' WHERE emp_id=? AND base IS NULL",
        [(e,) for e in emp_ids],
    )
    db.commit()
    return f"OK - set base=CD for {cur.rowcount} employee(s) (only those still blank)", 200


@app.route("/hr/bulk-set-standard-hours-cd-zj", methods=["POST"])
def hr_bulk_set_standard_hours_cd_zj():
    """One-time fix: Linda confirmed CD and ZJ staff both actually work
    8:00am-5:30pm, not the 07:30-17:30 Johor Bahru factory shift they'd
    been bulk-set to (before Base existed to tell them apart). Updates
    Normal Start/End Time for every active employee whose base is CD or
    ZJ. Safe to re-run - always sets an explicit value."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    cur = db.execute(
        """UPDATE employees SET standard_start='08:00', standard_end='17:30'
           WHERE status != 'Inactive' AND base IN ('CD', 'ZJ')"""
    )
    db.commit()
    return f"OK - set standard_start/end=08:00/17:30 for {cur.rowcount} CD/ZJ employee(s)", 200


@app.route("/hr/fix-i001-standard-start", methods=["POST"])
def hr_fix_i001_standard_start():
    """One-time fix: Linda confirmed Iek Zen Cheng (I001) personally
    starts at 08:30, not the 08:00 just bulk-set for the rest of
    CD/ZJ - his consistent 08:30 clock-in every day in August wasn't a
    lateness pattern, it's his actual normal start time."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    cur = db.execute("UPDATE employees SET standard_start='08:30' WHERE emp_id='I001'")
    db.commit()
    return f"OK - set I001 standard_start=08:30 ({cur.rowcount} row updated)", 200


@app.route("/hr/fix-zj-hours-and-off-saturdays", methods=["POST"])
def hr_fix_zj_hours_and_off_saturdays():
    """One-time fix: Linda confirmed ZJ's real hours are 08:00-17:00 (not
    17:30), and their official OFF Saturdays in August 2026 are the 1st,
    15th, and 29th (not 8th/22nd like the Malaysia rule) - exactly the 3
    dates each of the 4 ZJ employees was missing from an otherwise
    complete August, confirming this. Sets standard_end=17:00, adds the
    3 OFF rows, then re-syncs each employee's August attendance_monthly
    from their now-complete daily rows (safe here specifically because
    every other day of the month already has a real entry - no risk of
    undercounting a day that's genuinely still unrecorded)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_ids = ["I002", "M006", "M007", "M008"]
    db.execute(
        f"""UPDATE employees SET standard_end='17:00'
            WHERE emp_id IN ({",".join("?" * len(emp_ids))})""",
        emp_ids,
    )
    off_dates = ["2026-08-01", "2026-08-15", "2026-08-29"]
    for emp_id in emp_ids:
        for d in off_dates:
            db.execute(
                """INSERT INTO attendance_daily (emp_id, date, day_type, time_in, time_out,
                       meal_allowance_flag, cewi_flag, ot_hours_1_5, ot_hours_2_0, ot_hours_3_0)
                   VALUES (?,?, 'OFF', NULL, NULL, 'N', 'N', 0, 0, 0)
                   ON CONFLICT(emp_id, date) DO UPDATE SET day_type='OFF', time_in=NULL, time_out=NULL""",
                (emp_id, d),
            )
        _sync_daily_to_monthly(db, emp_id, 2026, 8)
    db.commit()
    return f"OK - set standard_end=17:00 and OFF Saturdays for {len(emp_ids)} ZJ employee(s)", 200


@app.route("/hr/import-shamsury-august", methods=["POST"])
def hr_import_shamsury_august():
    """One-time import: Shamsury bin Azman's (S002) real August 2026
    attendance from "202608-PASIR GUDANG-ATTN-SHAMSURY (3).xlsx" - a
    complete day-by-day HR-prepared record, so entered as given (WORKED
    day_type gets his real 08:30-17:30 punch and Meal Allowance ticked;
    the UL 8/24-26 and AL 8/27-28 already matched his existing approved
    leave requests). 8/31 PH matches the real National Day (Merdeka Day)
    holiday on file. Safe to re-run - always sets an explicit value."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    worked = ("WORKED", "08:30", "17:30", "Y")
    off = ("OFF", None, None, "N")
    rest = ("REST", None, None, "N")
    ul = ("UL", None, None, "N")
    al = ("AL", None, None, "N")
    ph = ("PH", None, None, "N")
    days = {
        1: off, 2: rest, 3: worked, 4: worked, 5: worked, 6: worked, 7: worked,
        8: off, 9: rest, 10: worked, 11: worked, 12: worked, 13: worked, 14: worked,
        15: off, 16: rest, 17: worked, 18: worked, 19: worked, 20: worked, 21: worked,
        22: off, 23: rest, 24: ul, 25: ul, 26: ul, 27: al, 28: al, 29: off, 30: rest, 31: ph,
    }
    for day, (day_type, time_in, time_out, meal_flag) in days.items():
        date_str = f"2026-08-{day:02d}"
        db.execute(
            """INSERT INTO attendance_daily (emp_id, date, day_type, time_in, time_out,
                   meal_allowance_flag, cewi_flag, ot_hours_1_5, ot_hours_2_0, ot_hours_3_0)
               VALUES ('S002', ?, ?, ?, ?, ?, 'N', 0, 0, 0)
               ON CONFLICT(emp_id, date) DO UPDATE SET
                   day_type=excluded.day_type, time_in=excluded.time_in, time_out=excluded.time_out,
                   meal_allowance_flag=excluded.meal_allowance_flag""",
            (date_str, day_type, time_in, time_out, meal_flag),
        )
    _sync_daily_to_monthly(db, "S002", 2026, 8)
    db.commit()
    return "OK - imported Shamsury's (S002) August 2026 attendance (31 days)", 200


@app.route("/hr/fix-s002-standard-start", methods=["POST"])
def hr_fix_s002_standard_start():
    """One-time fix: Linda confirmed Shamsury bin Azman (S002) personally
    starts at 08:30, not the 07:30 the Malaysia factory-floor bulk
    correction had set him to - his consistent 08:30 clock-in in his
    real August attendance export wasn't lateness."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    cur = db.execute("UPDATE employees SET standard_start='08:30' WHERE emp_id='S002'")
    db.commit()
    return f"OK - set S002 standard_start=08:30 ({cur.rowcount} row updated)", 200


@app.route("/hr/fix-cewi-flag-non-eligible", methods=["POST"])
def hr_fix_cewi_flag_non_eligible():
    """One-time fix: adding the separate cewi_flag column backfilled it
    from meal_allowance_flag for every existing attendance_daily row, so
    an employee who isn't CEWI-eligible at all (employees.cewi_flag != 'Y')
    but had Meal ticked ended up showing a ticked CEWI box too - looked
    like they were CEWI-eligible even though it never affected payroll
    (cewi_allowance is already gated to 0 by the profile-level flag).
    Resets cewi_flag='N' on every such row and re-syncs the affected
    months' attendance_monthly. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    affected = db.execute(
        """SELECT ad.emp_id, substr(ad.date,1,4) AS y, substr(ad.date,6,2) AS m
           FROM attendance_daily ad JOIN employees e ON e.emp_id = ad.emp_id
           WHERE ad.cewi_flag='Y' AND e.cewi_flag != 'Y'
           GROUP BY ad.emp_id, y, m"""
    ).fetchall()
    cur = db.execute(
        """UPDATE attendance_daily SET cewi_flag='N'
           WHERE emp_id IN (SELECT emp_id FROM employees WHERE cewi_flag != 'Y')
             AND cewi_flag='Y'"""
    )
    for row in affected:
        _sync_daily_to_monthly(db, row["emp_id"], int(row["y"]), int(row["m"]))
    db.commit()
    return f"OK - reset cewi_flag on {cur.rowcount} row(s), re-synced {len(affected)} employee-month(s)", 200


@app.route("/hr/fill-cd-off-saturdays-blanks", methods=["POST"])
def hr_fill_cd_off_saturdays_blanks():
    """One-time fix: Linda confirmed 15 & 29 Aug 2026 are CD's official
    OFF Saturdays. Most CD employees already have real WORKED/leave data
    on those dates (they physically worked - any OT/AL-in-lieu for that
    gets claimed separately via OT Claims/Leave Requests, not by
    rewriting attendance here), so this only fills OFF for the specific
    (emp_id, date) cells that were a genuine blank - no attendance_daily
    row at all. Re-syncs each touched employee's August totals
    afterward. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    blanks = [("A006", "2026-08-29"), ("M002", "2026-08-15")]
    for emp_id, date_str in blanks:
        existing = db.execute(
            "SELECT 1 FROM attendance_daily WHERE emp_id=? AND date=?", (emp_id, date_str)
        ).fetchone()
        if existing:
            continue
        db.execute(
            """INSERT INTO attendance_daily (emp_id, date, day_type, time_in, time_out,
                   meal_allowance_flag, cewi_flag, ot_hours_1_5, ot_hours_2_0, ot_hours_3_0)
               VALUES (?,?, 'OFF', NULL, NULL, 'N', 'N', 0, 0, 0)""",
            (emp_id, date_str),
        )
    for emp_id in {e for e, _ in blanks}:
        _sync_daily_to_monthly(db, emp_id, 2026, 8)
    db.commit()
    return "OK - filled OFF for genuinely blank CD Saturdays (A006 8/29, M002 8/15)", 200


@app.route("/hr/fix-k002-meal-flag", methods=["POST"])
def hr_fix_k002_meal_flag():
    """One-time fix: Khairul Anuar (K002) is Meal Allowance-eligible
    (RM8/day) on his profile, but every WORKED day in his August 2026
    attendance was entered with the Meal checkbox left unticked - a gap
    from when his (heavy-OT) hours were recorded, not an intentional
    exclusion. Ticks Meal for every existing WORKED day and re-syncs
    August. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    cur = db.execute(
        """UPDATE attendance_daily SET meal_allowance_flag='Y'
           WHERE emp_id='K002' AND date LIKE '2026-08%' AND day_type='WORKED'"""
    )
    _sync_daily_to_monthly(db, "K002", 2026, 8)
    db.commit()
    return f"OK - ticked Meal on {cur.rowcount} WORKED day(s) for K002, re-synced August", 200


@app.route("/hr/replace-i001-ot-with-al", methods=["POST"])
def hr_replace_i001_ot_with_al():
    """One-time fix: Iek Zen Cheng (I001) is only entitled to a
    replacement day off for OT, not paid OT - his 2 already-Approved OT
    claims (1.5h normal-day OT on 8/17, 8.0h rest-day OT on 8/23) can't
    be deleted (Approved claims are refused - see delete_ot_claim), so
    this zeroes the OT hours those claims already wrote onto his
    attendance_daily/monthly instead, and credits AL in their place per
    Linda's conversion rule: rest-day (Sunday) OT = 2 flat AL days;
    normal-day OT = hours x 1.5 rate / working_hours_day (8.0) = 1.5 x
    1.5 / 8.0 = 0.28 days. Total credited: 2.28 days, added to
    al_bf_days since that's this app's only "extra AL on top of
    entitlement" mechanism. The ot_claims rows themselves are left
    Approved (unchanged, for audit trail) but get a review_notes
    explaining the reversal. This is a one-off correction only - not a
    standing rule for future claims (confirmed with Linda)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    db.execute(
        "UPDATE attendance_daily SET ot_hours_1_5=0 WHERE emp_id='I001' AND date='2026-08-17'"
    )
    db.execute(
        "UPDATE attendance_daily SET ot_hours_2_0=0 WHERE emp_id='I001' AND date='2026-08-23'"
    )
    _sync_daily_to_monthly(db, "I001", 2026, 8)
    db.execute(
        "UPDATE employees SET al_bf_days = COALESCE(al_bf_days,0) + 2.28 WHERE emp_id='I001'"
    )
    note = "Replaced with AL (2.28 days) instead of OT pay"
    db.execute(
        "UPDATE ot_claims SET review_notes=? WHERE emp_id='I001' AND claim_date IN ('2026-08-17','2026-08-23')",
        (note,),
    )
    db.commit()
    return "OK - zeroed I001's OT hours for 8/17 and 8/23, credited 2.28 AL days", 200


@app.route("/hr/shorten-i001-ot-claim-notes", methods=["POST"])
def hr_shorten_i001_ot_claim_notes():
    """One-time follow-up: shortens the review_notes set by
    /hr/replace-i001-ot-with-al (already run) to a label short enough to
    show as a badge in the OT Claims Recently Reviewed table's Action
    column - does not touch al_bf_days or attendance again, just the
    note text. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    cur = db.execute(
        """UPDATE ot_claims SET review_notes='Replaced with AL (2.28 days) instead of OT pay'
           WHERE emp_id='I001' AND claim_date IN ('2026-08-17','2026-08-23')"""
    )
    db.commit()
    return f"OK - shortened review_notes on {cur.rowcount} claim(s)", 200


@app.route("/hr/split-i001-ot-claim-notes", methods=["POST"])
def hr_split_i001_ot_claim_notes():
    """One-time follow-up: replaces the combined "2.28 days" note on both
    of I001's claims with each claim's own specific replacement amount,
    per Linda: the Sunday rest-day claim (8/23) replaced with 2 days of
    AL, the normal-day claim (8/17) replaced with 0.28 days of AL. Does
    not touch al_bf_days or attendance again, just the note text on each
    row. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    db.execute(
        """UPDATE ot_claims SET review_notes='Replaced with 2 days of AL instead of OT pay'
           WHERE emp_id='I001' AND claim_date='2026-08-23'"""
    )
    db.execute(
        """UPDATE ot_claims SET review_notes='Replaced with 0.28 days of AL instead of OT pay'
           WHERE emp_id='I001' AND claim_date='2026-08-17'"""
    )
    db.commit()
    return "OK - split I001's OT claim notes into per-claim replacement amounts", 200


@app.route("/hr/fix-a001-a002-cewi-flag", methods=["POST"])
def hr_fix_a001_a002_cewi_flag():
    """One-time fix: A001 and A002 are CEWI-eligible (RM7/day) on their
    profile, but every WORKED day in their August 2026 attendance was
    entered with the CEWI checkbox left unticked - same gap as K002's
    Meal Allowance. Ticks CEWI for every existing WORKED day and
    re-syncs August for both - this also incidentally corrects A002's
    stale monthly Meal Eligible Days (17, left over from before Meal/
    CEWI were tracked this way; his profile isn't Meal-eligible at all
    and no daily row has Meal ticked, so it recomputes to 0, which
    already matched what actually determined his pay - Meal Allowance
    is separately gated to 0 by his profile flag regardless)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    cur = db.execute(
        """UPDATE attendance_daily SET cewi_flag='Y'
           WHERE emp_id IN ('A001','A002') AND date LIKE '2026-08%' AND day_type='WORKED'"""
    )
    _sync_daily_to_monthly(db, "A001", 2026, 8)
    _sync_daily_to_monthly(db, "A002", 2026, 8)
    db.commit()
    return f"OK - ticked CEWI on {cur.rowcount} WORKED day(s) for A001/A002, re-synced August", 200


@app.route("/hr/import-halimah-august", methods=["POST"])
def hr_import_halimah_august():
    """One-time import: Halimah binti Hussin's (H001) real August 2026
    attendance from "202608-PASIR GUDANG-ATTN-HALIMAH.xlsx" - a complete
    day-by-day HR-prepared record. She joined 1 Aug 2026, so the whole
    month is either WORKED (08:30-17:30, Meal ticked - matches her
    already Y/RM8 profile), OFF (all 5 Saturdays), REST (Sundays), or
    PH (8/31, Merdeka Day) - no leave taken yet. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    worked = ("WORKED", "08:30", "17:30", "Y")
    off = ("OFF", None, None, "N")
    rest = ("REST", None, None, "N")
    ph = ("PH", None, None, "N")
    days = {
        1: off, 2: rest, 3: worked, 4: worked, 5: worked, 6: worked, 7: worked,
        8: off, 9: rest, 10: worked, 11: worked, 12: worked, 13: worked, 14: worked,
        15: off, 16: rest, 17: worked, 18: worked, 19: worked, 20: worked, 21: worked,
        22: off, 23: rest, 24: worked, 25: worked, 26: worked, 27: worked, 28: worked,
        29: off, 30: rest, 31: ph,
    }
    for day, (day_type, time_in, time_out, meal_flag) in days.items():
        date_str = f"2026-08-{day:02d}"
        db.execute(
            """INSERT INTO attendance_daily (emp_id, date, day_type, time_in, time_out,
                   meal_allowance_flag, cewi_flag, ot_hours_1_5, ot_hours_2_0, ot_hours_3_0)
               VALUES ('H001', ?, ?, ?, ?, ?, 'N', 0, 0, 0)
               ON CONFLICT(emp_id, date) DO UPDATE SET
                   day_type=excluded.day_type, time_in=excluded.time_in, time_out=excluded.time_out,
                   meal_allowance_flag=excluded.meal_allowance_flag""",
            (date_str, day_type, time_in, time_out, meal_flag),
        )
    _sync_daily_to_monthly(db, "H001", 2026, 8)
    db.commit()
    return "OK - imported Halimah's (H001) August 2026 attendance (31 days)", 200


@app.route("/hr/delete-duplicate-m002-doc", methods=["POST"])
def hr_delete_duplicate_m002_doc():
    """One-time fix: M002 uploaded the same supporting document twice
    (double-clicked +Add) onto his Medical Leave request (id 89, 8/14-15,
    covid-19) - doc ids 75 and 76 are the identical file, ~1 minute
    apart. Deletes the later duplicate (76), keeping 75. Safe to re-run
    (no-op once already deleted)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    doc = db.execute(
        """SELECT lrd.*, lr.emp_id FROM leave_request_documents lrd
           JOIN leave_requests lr ON lr.id = lrd.leave_request_id WHERE lrd.id=76""",
    ).fetchone()
    if doc is None:
        return "OK - already deleted (or never existed)", 200
    file_path = os.path.join(UPLOAD_DIR, doc["emp_id"], doc["stored_name"])
    if os.path.exists(file_path):
        os.remove(file_path)
    db.execute("DELETE FROM leave_request_documents WHERE id=76")
    db.commit()
    return "OK - deleted duplicate document (id 76)", 200


@app.route("/hr/set-i001-pcb-override-august", methods=["POST"])
def hr_set_i001_pcb_override_august():
    """One-time fix: I001's (Iek Zen Cheng) August 2026 PCB calculated
    RM72.19, but his official LHDN e-PCB slip (printed 2026-09-07) shows
    RM72.85 - traced to how our system projects the SOCSO/EIS relief
    and accumulated YTD PCB forward slightly differently than LHDN's
    own figures. Sets a Manual PCB Correction (same mechanism as
    set_pcb_override, which normally requires an HR session) so his
    August payslip matches the official slip. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    existing = db.execute(
        "SELECT 1 FROM payroll_runs WHERE emp_id='I001' AND year=2026 AND month=8"
    ).fetchone()
    if existing is None:
        return "This month hasn't been finalized yet - finalize it first.", 400
    reason = "LHDN e-PCB slip (printed 2026-09-07) - official MTD for August RM72.85"
    db.execute(
        "UPDATE payroll_runs SET pcb_override=?, pcb_override_reason=? WHERE emp_id='I001' AND year=2026 AND month=8",
        (72.85, reason),
    )
    result = payroll_calc.calculate_payroll(db, "I001", 2026, 8)
    db.execute(
        "UPDATE payroll_runs SET pcb=?, total_deductions=?, net_pay=? WHERE emp_id='I001' AND year=2026 AND month=8",
        (result["pcb"], result["total_deductions"], result["net_pay"]),
    )
    db.execute(
        """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
           VALUES ('I001', 2026, 8, ?, ?, ?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET pcb_deducted=excluded.pcb_deducted""",
        (result["gross_pay"], result["epf_employee"], result["pcb"]),
    )
    db.commit()
    return f"OK - set I001 August PCB override to RM72.85 (pcb={result['pcb']}, net_pay={result['net_pay']})", 200


@app.route("/hr/set-pcb-override", methods=["POST"])
def hr_set_pcb_override():
    """One-time helper: the same Manual PCB Correction as set_pcb_override
    (pins one finalized employee/month's PCB, e.g. to match their official
    LHDN e-PCB slip, and recomputes net pay + the PCB history record), but
    without a live HR session. Same RESTORE_TOKEN gate as the other
    one-time routes; safe to re-run.

    Form fields: emp_id, year, month, pcb_override, reason."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    emp_id = request.form.get("emp_id")
    year = request.form.get("year", type=int)
    month = request.form.get("month", type=int)
    value = request.form.get("pcb_override", type=float)
    reason = request.form.get("reason") or None
    db = get_db()
    if db.execute("SELECT 1 FROM payroll_runs WHERE emp_id=? AND year=? AND month=?",
                  (emp_id, year, month)).fetchone() is None:
        return "Refused: that month isn't finalized for this employee yet.", 400
    db.execute(
        "UPDATE payroll_runs SET pcb_override=?, pcb_override_reason=? WHERE emp_id=? AND year=? AND month=?",
        (value, reason, emp_id, year, month),
    )
    result = payroll_calc.calculate_payroll(db, emp_id, year, month)
    db.execute(
        "UPDATE payroll_runs SET pcb=?, total_deductions=?, net_pay=? WHERE emp_id=? AND year=? AND month=?",
        (result["pcb"], result["total_deductions"], result["net_pay"], emp_id, year, month),
    )
    db.execute(
        """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
           VALUES (?,?,?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET pcb_deducted=excluded.pcb_deducted""",
        (emp_id, year, month, result["gross_pay"], result["epf_employee"], result["pcb"]),
    )
    db.commit()
    return f"OK - {emp_id} {year}-{month:02d} PCB set to {result['pcb']:.2f}, net pay now {result['net_pay']:.2f}", 200


@app.route("/hr/delete-employee-month", methods=["POST"])
def hr_delete_employee_month():
    """One-time helper: removes a stray payroll month for an employee who had
    already left before that month began (payroll row, PCB history row,
    monthly attendance/adjustment rows and any daily attendance rows) - e.g.
    a leftover auto-filled row that would otherwise be paid out in the bank
    files. Refuses unless the employee's resignation date / last working day
    is before the first of that month. Same RESTORE_TOKEN gate as the other
    one-time routes; dry_run=1 only reports. Form fields: emp_id, year,
    month, dry_run (optional)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    emp_id = request.form.get("emp_id", "")
    year = request.form.get("year", type=int)
    month = request.form.get("month", type=int)
    db = get_db()
    emp = db.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None or not year or not month:
        return "Refused: unknown employee or bad year/month.", 400
    first = f"{year:04d}-{month:02d}-01"
    left = emp["last_working_day"] or emp["resignation_date"]
    if not left or left >= first:
        return f"Refused: {emp_id} has no leaving date before {first} (left: {left}).", 400
    prefix = f"{year:04d}-{month:02d}-%"
    targets = [
        ("payroll_runs", "emp_id=? AND year=? AND month=?", (emp_id, year, month)),
        ("pcb_monthly_record", "emp_id=? AND year=? AND month=?", (emp_id, year, month)),
        ("attendance_monthly", "emp_id=? AND year=? AND month=?", (emp_id, year, month)),
        ("monthly_adjustments", "emp_id=? AND year=? AND month=?", (emp_id, year, month)),
        ("attendance_daily", "emp_id=? AND date LIKE ?", (emp_id, prefix)),
    ]
    report = []
    for table, where, params in targets:
        n = db.execute(f"SELECT COUNT(*) FROM {table} WHERE {where}", params).fetchone()[0]
        if n and request.form.get("dry_run") != "1":
            db.execute(f"DELETE FROM {table} WHERE {where}", params)
        report.append(f"{table}: {n}")
    if request.form.get("dry_run") != "1":
        db.commit()
    return ("DRY RUN - would delete " if request.form.get("dry_run") == "1" else "OK - deleted ") + ", ".join(report), 200


@app.route("/hr/lock-pcb-l001-n001-s001-august", methods=["POST"])
def hr_lock_pcb_l001_n001_s001_august():
    """One-time fix: re-Finalizing August 2026 after the SOCSO/EIS/SKBBK
    wage-base fix (Other Ded. now correctly reduces the contribution
    wage base) also shifted these 3 employees' PCB slightly, since PCB's
    SOCSO/EIS relief input changed too. Linda wants the corrected
    SOCSO/EIS/SKBBK kept but PCB locked back to its original pre-fix
    value for these 3, via a Manual PCB Correction (same mechanism as
    set_pcb_override). Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    original_pcb = {"L001": 134.26, "N001": 114.56, "S001": 165.03}
    reason = "Locked to original pre-SOCSO/EIS-wage-base-fix PCB per Linda's request 2026-09-07"
    results = {}
    for emp_id, pcb_value in original_pcb.items():
        existing = db.execute(
            "SELECT 1 FROM payroll_runs WHERE emp_id=? AND year=2026 AND month=8", (emp_id,)
        ).fetchone()
        if existing is None:
            return f"{emp_id}: not finalized for August 2026 yet.", 400
        db.execute(
            "UPDATE payroll_runs SET pcb_override=?, pcb_override_reason=? WHERE emp_id=? AND year=2026 AND month=8",
            (pcb_value, reason, emp_id),
        )
        result = payroll_calc.calculate_payroll(db, emp_id, 2026, 8)
        db.execute(
            """UPDATE payroll_runs SET socso_employee=?, socso_employer=?, eis_employee=?,
               eis_employer=?, skbbk_employee=?, pcb=?, total_deductions=?, net_pay=?
               WHERE emp_id=? AND year=2026 AND month=8""",
            (result["socso_employee"], result["socso_employer"], result["eis_employee"],
             result["eis_employer"], result["skbbk_employee"], result["pcb"],
             result["total_deductions"], result["net_pay"], emp_id),
        )
        db.execute(
            """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
               VALUES (?, 2026, 8, ?, ?, ?)
               ON CONFLICT(emp_id, year, month) DO UPDATE SET pcb_deducted=excluded.pcb_deducted""",
            (emp_id, result["gross_pay"], result["epf_employee"], result["pcb"]),
        )
        results[emp_id] = (result["pcb"], result["net_pay"])
    db.commit()
    return f"OK - locked PCB for L001/N001/S001: {results}", 200


@app.route("/hr/bulk-enable-mobile-clockin", methods=["POST"])
def hr_bulk_enable_mobile_clockin():
    """One-time rollout: Linda confirmed moving mobile Clock In/Out from
    the small pilot group to all Active staff. Only flips
    mobile_clockin_enabled - doesn't touch anyone's Base or
    clockin_location_id, so anyone without a clock-in location
    configured for their Base yet will just see a clear "ask HR to
    configure it" message until one is set up. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    updated = db.execute(
        "UPDATE employees SET mobile_clockin_enabled='Y' WHERE status='Active' AND mobile_clockin_enabled != 'Y'"
    ).rowcount
    db.commit()
    total_active = db.execute("SELECT COUNT(*) AS c FROM employees WHERE status='Active'").fetchone()["c"]
    return f"OK - enabled mobile clock-in for {updated} more employee(s), {total_active} Active total now enabled", 200


@app.route("/hr/add-sept-wecom-payments", methods=["POST"])
def hr_add_sept_wecom_payments():
    """One-time entry: Linda's 6 September 2026 WeChat Work payment
    applications (RM1,200 each, "Unrecorded relieve leave" / relieve
    claim), logged into the new Company Payments Log for record only -
    no payroll impact. Dated 2026-09-01 since she only gave the month,
    not exact per-person dates; editable afterward via the UI. Safe to
    re-run - clears and re-inserts this exact batch each time rather
    than accumulating duplicates."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    now = datetime.datetime.now().isoformat(timespec="seconds")
    entries = [
        ("R001", "Unrecorded relieve leave", "Approved"),
        ("M004", "Unrecorded relieve leave", "Pending"),
        ("A005", "Unrecorded relieve leave", "Pending"),
        ("S001", "Claim for RM1,200 - relieve claim", "Pending"),
        ("A006", "Claim for RM1,200", "Pending"),
        ("M002", "Claim for RM1,200", "Pending"),
    ]
    db.execute(
        "DELETE FROM company_payments WHERE payment_date='2026-09-01' AND emp_id IN (?,?,?,?,?,?)",
        [emp_id for emp_id, _, _ in entries],
    )
    for emp_id, reason, status in entries:
        db.execute(
            """INSERT INTO company_payments (emp_id, payment_date, reason, amount, status, recorded_at)
               VALUES (?, '2026-09-01', ?, 1200.00, ?, ?)""",
            (emp_id, reason, status, now),
        )
    db.commit()
    return f"OK - logged {len(entries)} September payment record(s)", 200


@app.route("/hr/add-september-ul-a007-m005", methods=["POST"])
def hr_add_september_ul_a007_m005():
    """One-time fix: Linda confirmed A007 and M005's Unpaid Leave runs
    1 Aug through 30 Sept 2026 (August was already on file; only
    September was missing). September's attendance_monthly had
    defaulted to a full 25/25 days worked with no leave, which would
    have paid them normally - this adds a matching Approved UL leave
    request for Sept 1-30 for both, same as August's, and syncs it onto
    attendance_daily/monthly so September payroll zeroes out too."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    results = []
    for emp_id in ("A007", "M005"):
        leave_request_id, error = _validate_and_create_leave_request(
            db, emp_id, "Unpaid Leave", "2026-09-01", "2026-09-30", None, [], "Approved",
            reviewed_by="Linda Lim",
        )
        if error:
            results.append(f"{emp_id}: ERROR - {error}")
            continue
        leave_request = db.execute("SELECT * FROM leave_requests WHERE id=?", (leave_request_id,)).fetchone()
        _sync_leave_to_attendance(db, leave_request)
        _sync_leave_to_attendance_daily(db, leave_request)
        results.append(f"{emp_id}: leave_request #{leave_request_id} created and synced")
    db.commit()
    return "OK - " + "; ".join(results), 200


@app.route("/hr/fix-k002-mc-entitlement", methods=["POST"])
def hr_fix_k002_mc_entitlement():
    """One-time fix: K002 (Khairul Anuar) joined 2025-12-16 (under 2
    years' service), so per the company's MC entitlement policy (<2yrs
    = 14 days) his Medical Leave should be 14, not 22 - traced during a
    leave-entitlement audit of all active staff (the only mismatch
    found). An in-browser edit attempt hadn't taken effect, so applying
    it directly. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    db.execute("UPDATE employees SET mc_entitlement=14 WHERE emp_id='K002'")
    db.commit()
    return "OK - set K002 mc_entitlement to 14", 200


@app.route("/hr/fix-h001-l002-september-weekends", methods=["POST"])
def hr_fix_h001_l002_september_weekends():
    """One-time fix: H001 and L002 are both 'Weekly Fixed - 5-day
    (Mon-Fri)' - discovered (while investigating why their Daily
    Attendance page didn't show Sat/Sun as OFF/REST) that every Sat/Sun
    in September 2026 had already been saved as WORKED with no punch
    times, no meal, no reason - leftover from a whole-month Save done
    before the OFF/REST-default fix existed, not real attendance
    (confirmed nobody could have "worked" the still-future dates in
    that set). L002's Sept 6 and Sept 12 are excluded - those two carry
    real punch times, Meal, and a reason, i.e. genuine recorded weekend
    work, and are left untouched. Corrects the day_type on the affected
    rows only, then re-syncs attendance_monthly and re-finalizes
    September payroll for both so pay reflects the correction. Safe to
    re-run (each date is set to an explicit value, and finalize is
    idempotent)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()

    fixes = {
        "H001": ["2026-09-05", "2026-09-06", "2026-09-12", "2026-09-13",
                  "2026-09-19", "2026-09-20", "2026-09-26", "2026-09-27"],
        "L002": ["2026-09-05", "2026-09-13", "2026-09-19", "2026-09-20", "2026-09-26", "2026-09-27"],
    }
    applied = []
    for emp_id, dates in fixes.items():
        for date_str in dates:
            weekday = datetime.date.fromisoformat(date_str).weekday()
            day_type = "REST" if weekday == 6 else "OFF"
            db.execute(
                "UPDATE attendance_daily SET day_type=? WHERE emp_id=? AND date=? AND day_type='WORKED'",
                (day_type, emp_id, date_str),
            )
            applied.append(f"{emp_id} {date_str} -> {day_type}")

    results = []
    now = datetime.datetime.now().isoformat(timespec="seconds")
    for emp_id in fixes:
        _sync_daily_to_monthly(db, emp_id, 2026, 9)
        result = payroll_calc.calculate_payroll(db, emp_id, 2026, 9)
        db.execute(
            """INSERT INTO payroll_runs (
                emp_id, year, month, basic_salary, fixed_allowance, variable_allowance,
                working_days_in_month, days_worked, paid_leave_days, unpaid_days, unpaid_deduction,
                ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_pay_1_5, ot_pay_2_0, ot_pay_3_0,
                ot_hourly_rate, ot_pay, days_employed, prorate_factor, transport_allowance,
                meal_allowance, cewi_allowance, gross_pay, epf_employee, additional_epf_employee,
                epf_employer, socso_employee, socso_employer, eis_employee, eis_employer, pcb,
                skbbk_employee, hrd_levy_employer, other_deduction, other_deduction_desc,
                total_deductions, net_pay, finalized_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(emp_id, year, month) DO UPDATE SET
                basic_salary=excluded.basic_salary, fixed_allowance=excluded.fixed_allowance,
                variable_allowance=excluded.variable_allowance,
                working_days_in_month=excluded.working_days_in_month,
                days_worked=excluded.days_worked, paid_leave_days=excluded.paid_leave_days,
                unpaid_days=excluded.unpaid_days, unpaid_deduction=excluded.unpaid_deduction,
                ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
                ot_hours_3_0=excluded.ot_hours_3_0, ot_pay_1_5=excluded.ot_pay_1_5,
                ot_pay_2_0=excluded.ot_pay_2_0, ot_pay_3_0=excluded.ot_pay_3_0,
                ot_hourly_rate=excluded.ot_hourly_rate, ot_pay=excluded.ot_pay,
                days_employed=excluded.days_employed, prorate_factor=excluded.prorate_factor,
                transport_allowance=excluded.transport_allowance,
                meal_allowance=excluded.meal_allowance, cewi_allowance=excluded.cewi_allowance,
                gross_pay=excluded.gross_pay, net_pay=excluded.net_pay,
                pcb=excluded.pcb, epf_employee=excluded.epf_employee,
                additional_epf_employee=excluded.additional_epf_employee,
                epf_employer=excluded.epf_employer, socso_employee=excluded.socso_employee,
                socso_employer=excluded.socso_employer, eis_employee=excluded.eis_employee,
                eis_employer=excluded.eis_employer, skbbk_employee=excluded.skbbk_employee,
                hrd_levy_employer=excluded.hrd_levy_employer,
                other_deduction=excluded.other_deduction, other_deduction_desc=excluded.other_deduction_desc,
                total_deductions=excluded.total_deductions, finalized_at=excluded.finalized_at""",
            (
                result["emp_id"], 2026, 9, result["basic_salary"], result["fixed_allowance"],
                result["variable_allowance"], result["working_days_in_month"],
                result["working_days_in_month"] - result["unpaid_days"] - result["paid_leave_days"],
                result["paid_leave_days"], result["unpaid_days"], result["unpaid_deduction"],
                result["ot_hours_1_5"], result["ot_hours_2_0"], result["ot_hours_3_0"],
                result["ot_pay_1_5"], result["ot_pay_2_0"], result["ot_pay_3_0"],
                result["ot_hourly_rate"], result["ot_pay"], result["days_employed"], result["prorate_factor"],
                result["transport_allowance"], result["meal_allowance"], result["cewi_allowance"],
                result["gross_pay"], result["epf_employee"], result["additional_epf_employee"],
                result["epf_employer"],
                result["socso_employee"], result["socso_employer"], result["eis_employee"],
                result["eis_employer"], result["pcb"], result["skbbk_employee"],
                result["hrd_levy_employer"], result["other_deduction"], result["other_deduction_desc"],
                result["total_deductions"], result["net_pay"], now,
            ),
        )
        db.execute(
            """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
               VALUES (?,?,?,?,?,?)
               ON CONFLICT(emp_id, year, month) DO UPDATE SET
                 gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
                 pcb_deducted=excluded.pcb_deducted""",
            (emp_id, 2026, 9, result["gross_pay"], result["epf_employee"], result["pcb"]),
        )
        results.append(f"{emp_id}: re-finalized Sept 2026 (days_worked={result['working_days_in_month'] - result['unpaid_days'] - result['paid_leave_days']}, net_pay={result['net_pay']})")

    db.commit()
    return "OK - attendance fixed: " + "; ".join(applied) + " | payroll: " + "; ".join(results), 200


@app.route("/hr/fill-h001-september-full-attendance", methods=["POST"])
def hr_fill_h001_september_full_attendance():
    """One-time fix: H001's September 2026 WORKED rows (all weekdays,
    after the weekend OFF/REST correction above) had day_type set but no
    actual punch times - fills every WORKED weekday with her Normal
    Start/End Time (08:30-17:30) and ticks Meal Allowance (she's
    eligible). Also corrects Sept 16, which is Malaysia Day (Public
    Holiday) but had been left as WORKED, to PH. Leaves the already-
    correct OFF/REST weekend rows untouched. Re-syncs
    attendance_monthly and re-finalizes September payroll afterward.
    Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_id = "H001"

    ph_dates = {r["date"] for r in db.execute(
        "SELECT date FROM public_holidays WHERE date LIKE '2026-09%'"
    ).fetchall()}

    applied = []
    for day in range(1, 31):
        date_str = f"2026-09-{day:02d}"
        row = db.execute(
            "SELECT day_type FROM attendance_daily WHERE emp_id=? AND date=?", (emp_id, date_str)
        ).fetchone()
        if row is None or row["day_type"] in ("OFF", "REST"):
            continue
        if date_str in ph_dates:
            db.execute(
                "UPDATE attendance_daily SET day_type='PH', time_in=NULL, time_out=NULL, meal_allowance_flag='N' WHERE emp_id=? AND date=?",
                (emp_id, date_str),
            )
            applied.append(f"{date_str} -> PH")
        else:
            db.execute(
                "UPDATE attendance_daily SET day_type='WORKED', time_in='08:30', time_out='17:30', meal_allowance_flag='Y' WHERE emp_id=? AND date=?",
                (emp_id, date_str),
            )
            applied.append(f"{date_str} -> WORKED 08:30-17:30")

    _sync_daily_to_monthly(db, emp_id, 2026, 9)
    result = payroll_calc.calculate_payroll(db, emp_id, 2026, 9)
    now = datetime.datetime.now().isoformat(timespec="seconds")
    db.execute(
        """INSERT INTO payroll_runs (
            emp_id, year, month, basic_salary, fixed_allowance, variable_allowance,
            working_days_in_month, days_worked, paid_leave_days, unpaid_days, unpaid_deduction,
            ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_pay_1_5, ot_pay_2_0, ot_pay_3_0,
            ot_hourly_rate, ot_pay, days_employed, prorate_factor, transport_allowance,
            meal_allowance, cewi_allowance, gross_pay, epf_employee, additional_epf_employee,
            epf_employer, socso_employee, socso_employer, eis_employee, eis_employer, pcb,
            skbbk_employee, hrd_levy_employer, other_deduction, other_deduction_desc,
            total_deductions, net_pay, finalized_at
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(emp_id, year, month) DO UPDATE SET
            basic_salary=excluded.basic_salary, fixed_allowance=excluded.fixed_allowance,
            variable_allowance=excluded.variable_allowance,
            working_days_in_month=excluded.working_days_in_month,
            days_worked=excluded.days_worked, paid_leave_days=excluded.paid_leave_days,
            unpaid_days=excluded.unpaid_days, unpaid_deduction=excluded.unpaid_deduction,
            ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
            ot_hours_3_0=excluded.ot_hours_3_0, ot_pay_1_5=excluded.ot_pay_1_5,
            ot_pay_2_0=excluded.ot_pay_2_0, ot_pay_3_0=excluded.ot_pay_3_0,
            ot_hourly_rate=excluded.ot_hourly_rate, ot_pay=excluded.ot_pay,
            days_employed=excluded.days_employed, prorate_factor=excluded.prorate_factor,
            transport_allowance=excluded.transport_allowance,
            meal_allowance=excluded.meal_allowance, cewi_allowance=excluded.cewi_allowance,
            gross_pay=excluded.gross_pay, net_pay=excluded.net_pay,
            pcb=excluded.pcb, epf_employee=excluded.epf_employee,
            additional_epf_employee=excluded.additional_epf_employee,
            epf_employer=excluded.epf_employer, socso_employee=excluded.socso_employee,
            socso_employer=excluded.socso_employer, eis_employee=excluded.eis_employee,
            eis_employer=excluded.eis_employer, skbbk_employee=excluded.skbbk_employee,
            hrd_levy_employer=excluded.hrd_levy_employer,
            other_deduction=excluded.other_deduction, other_deduction_desc=excluded.other_deduction_desc,
            total_deductions=excluded.total_deductions, finalized_at=excluded.finalized_at""",
        (
            result["emp_id"], 2026, 9, result["basic_salary"], result["fixed_allowance"],
            result["variable_allowance"], result["working_days_in_month"],
            result["working_days_in_month"] - result["unpaid_days"] - result["paid_leave_days"],
            result["paid_leave_days"], result["unpaid_days"], result["unpaid_deduction"],
            result["ot_hours_1_5"], result["ot_hours_2_0"], result["ot_hours_3_0"],
            result["ot_pay_1_5"], result["ot_pay_2_0"], result["ot_pay_3_0"],
            result["ot_hourly_rate"], result["ot_pay"], result["days_employed"], result["prorate_factor"],
            result["transport_allowance"], result["meal_allowance"], result["cewi_allowance"],
            result["gross_pay"], result["epf_employee"], result["additional_epf_employee"],
            result["epf_employer"],
            result["socso_employee"], result["socso_employer"], result["eis_employee"],
            result["eis_employer"], result["pcb"], result["skbbk_employee"],
            result["hrd_levy_employer"], result["other_deduction"], result["other_deduction_desc"],
            result["total_deductions"], result["net_pay"], now,
        ),
    )
    db.execute(
        """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
           VALUES (?,?,?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET
             gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
             pcb_deducted=excluded.pcb_deducted""",
        (emp_id, 2026, 9, result["gross_pay"], result["epf_employee"], result["pcb"]),
    )
    db.commit()
    return (
        "OK - " + "; ".join(applied)
        + f" | payroll: days_worked={result['working_days_in_month'] - result['unpaid_days'] - result['paid_leave_days']}, net_pay={result['net_pay']}"
    ), 200


@app.route("/hr/fill-k003-september-full-attendance", methods=["POST"])
def hr_fill_k003_september_full_attendance():
    """One-time fix: K003 (Kee Kam Dick) had zero attendance_daily rows
    saved for September 2026 at all - Daily Attendance was only showing
    the pattern-based OFF/REST/WORKED display defaults, not real saved
    data. Inserts real rows for the whole month: weekdays as WORKED with
    his actual Normal Start/End Time (08:00-17:00, not eligible for Meal
    or CEWI so those stay unticked), Sept 16 (Malaysia Day) as PH, and
    weekends as OFF/REST. Re-syncs attendance_monthly and re-finalizes
    September payroll. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_id = "K003"

    ph_dates = {r["date"] for r in db.execute(
        "SELECT date FROM public_holidays WHERE date LIKE '2026-09%'"
    ).fetchall()}

    applied = []
    for day in range(1, 31):
        date_str = f"2026-09-{day:02d}"
        weekday = datetime.date.fromisoformat(date_str).weekday()
        if date_str in ph_dates:
            day_type, time_in, time_out = "PH", None, None
        elif weekday == 6:
            day_type, time_in, time_out = "REST", None, None
        elif weekday == 5:
            day_type, time_in, time_out = "OFF", None, None
        else:
            day_type, time_in, time_out = "WORKED", "08:00", "17:00"
        db.execute(
            """INSERT INTO attendance_daily (emp_id, date, day_type, time_in, time_out, meal_allowance_flag, cewi_flag)
               VALUES (?,?,?,?,?,'N','N')
               ON CONFLICT(emp_id, date) DO UPDATE SET
                 day_type=excluded.day_type, time_in=excluded.time_in, time_out=excluded.time_out""",
            (emp_id, date_str, day_type, time_in, time_out),
        )
        applied.append(f"{date_str} -> {day_type}" + (f" {time_in}-{time_out}" if time_in else ""))

    _sync_daily_to_monthly(db, emp_id, 2026, 9)
    result = payroll_calc.calculate_payroll(db, emp_id, 2026, 9)
    now = datetime.datetime.now().isoformat(timespec="seconds")
    db.execute(
        """INSERT INTO payroll_runs (
            emp_id, year, month, basic_salary, fixed_allowance, variable_allowance,
            working_days_in_month, days_worked, paid_leave_days, unpaid_days, unpaid_deduction,
            ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_pay_1_5, ot_pay_2_0, ot_pay_3_0,
            ot_hourly_rate, ot_pay, days_employed, prorate_factor, transport_allowance,
            meal_allowance, cewi_allowance, gross_pay, epf_employee, additional_epf_employee,
            epf_employer, socso_employee, socso_employer, eis_employee, eis_employer, pcb,
            skbbk_employee, hrd_levy_employer, other_deduction, other_deduction_desc,
            total_deductions, net_pay, finalized_at
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(emp_id, year, month) DO UPDATE SET
            basic_salary=excluded.basic_salary, fixed_allowance=excluded.fixed_allowance,
            variable_allowance=excluded.variable_allowance,
            working_days_in_month=excluded.working_days_in_month,
            days_worked=excluded.days_worked, paid_leave_days=excluded.paid_leave_days,
            unpaid_days=excluded.unpaid_days, unpaid_deduction=excluded.unpaid_deduction,
            ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
            ot_hours_3_0=excluded.ot_hours_3_0, ot_pay_1_5=excluded.ot_pay_1_5,
            ot_pay_2_0=excluded.ot_pay_2_0, ot_pay_3_0=excluded.ot_pay_3_0,
            ot_hourly_rate=excluded.ot_hourly_rate, ot_pay=excluded.ot_pay,
            days_employed=excluded.days_employed, prorate_factor=excluded.prorate_factor,
            transport_allowance=excluded.transport_allowance,
            meal_allowance=excluded.meal_allowance, cewi_allowance=excluded.cewi_allowance,
            gross_pay=excluded.gross_pay, net_pay=excluded.net_pay,
            pcb=excluded.pcb, epf_employee=excluded.epf_employee,
            additional_epf_employee=excluded.additional_epf_employee,
            epf_employer=excluded.epf_employer, socso_employee=excluded.socso_employee,
            socso_employer=excluded.socso_employer, eis_employee=excluded.eis_employee,
            eis_employer=excluded.eis_employer, skbbk_employee=excluded.skbbk_employee,
            hrd_levy_employer=excluded.hrd_levy_employer,
            other_deduction=excluded.other_deduction, other_deduction_desc=excluded.other_deduction_desc,
            total_deductions=excluded.total_deductions, finalized_at=excluded.finalized_at""",
        (
            result["emp_id"], 2026, 9, result["basic_salary"], result["fixed_allowance"],
            result["variable_allowance"], result["working_days_in_month"],
            result["working_days_in_month"] - result["unpaid_days"] - result["paid_leave_days"],
            result["paid_leave_days"], result["unpaid_days"], result["unpaid_deduction"],
            result["ot_hours_1_5"], result["ot_hours_2_0"], result["ot_hours_3_0"],
            result["ot_pay_1_5"], result["ot_pay_2_0"], result["ot_pay_3_0"],
            result["ot_hourly_rate"], result["ot_pay"], result["days_employed"], result["prorate_factor"],
            result["transport_allowance"], result["meal_allowance"], result["cewi_allowance"],
            result["gross_pay"], result["epf_employee"], result["additional_epf_employee"],
            result["epf_employer"],
            result["socso_employee"], result["socso_employer"], result["eis_employee"],
            result["eis_employer"], result["pcb"], result["skbbk_employee"],
            result["hrd_levy_employer"], result["other_deduction"], result["other_deduction_desc"],
            result["total_deductions"], result["net_pay"], now,
        ),
    )
    db.execute(
        """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
           VALUES (?,?,?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET
             gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
             pcb_deducted=excluded.pcb_deducted""",
        (emp_id, 2026, 9, result["gross_pay"], result["epf_employee"], result["pcb"]),
    )
    db.commit()
    return (
        "OK - " + "; ".join(applied)
        + f" | payroll: days_worked={result['working_days_in_month'] - result['unpaid_days'] - result['paid_leave_days']}, net_pay={result['net_pay']}"
    ), 200


@app.route("/hr/seed-china-2026-mid-autumn-national-day", methods=["POST"])
def hr_seed_china_2026_mid_autumn_national_day():
    """One-time seed: China (CD/ZJ) staff's 2026 Mid-Autumn Festival and
    National Day holiday block, per the company notice - Mid-Autumn
    Sept 25-26, National Day Oct 1-5 (5 days, including Oct 5 as the
    shifted rest day replacing Sept 20's normal Sunday rest - the notice
    also states Sept 20 itself is a normal working day, which isn't a
    Public Holidays entry, just something to remember when filling in
    Daily Attendance for China staff that week). Tagged state='China' so
    it only ever applies to China-based employees. Safe to re-run -
    checks each date isn't already on file before inserting."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    china_holidays = [
        ("2026-09-25", "Mid-Autumn Festival"),
        ("2026-09-26", "Mid-Autumn Festival"),
        ("2026-10-01", "National Day"),
        ("2026-10-02", "National Day"),
        ("2026-10-03", "National Day"),
        ("2026-10-04", "National Day"),
        ("2026-10-05", "National Day (shifted rest day, replacing Sept 20's Sunday rest)"),
    ]
    applied = []
    for date_str, name in china_holidays:
        if db.execute(
            "SELECT 1 FROM public_holidays WHERE date=? AND state='China'", (date_str,)
        ).fetchone():
            continue
        day = datetime.date.fromisoformat(date_str).strftime("%A")
        db.execute(
            "INSERT INTO public_holidays (date, day, name, state) VALUES (?,?,?,'China')",
            (date_str, day, name),
        )
        applied.append(f"{date_str} {name}")
    db.commit()
    return "OK - added: " + ("; ".join(applied) if applied else "(nothing new, already on file)"), 200


@app.route("/hr/split-china-zj-cd-holidays", methods=["POST"])
def hr_split_china_zj_cd_holidays():
    """One-time fix: Public Holidays' state was first scoped using
    employees.holiday_state (Johor/China), but ZJ's own 2026 Mid-Autumn/
    National Day notice turned out to differ from CD's (ZJ: Mid-Autumn 1
    day, National Day Sept 30 + Oct 1-4; CD: Mid-Autumn 2 days, National
    Day Oct 1-5) - one shared "China" calendar isn't precise enough.
    Switched the scoping to employees.base (MY/ZJ/CD) instead, since
    that's already reliably set per employee and directly matches each
    site. Relabels existing rows (Johor -> MY, China -> CD, since the
    'China' rows seeded earlier were actually CD's specific dates), then
    seeds ZJ's own correct dates. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    db.execute("UPDATE public_holidays SET state='MY' WHERE state='Johor'")
    db.execute("UPDATE public_holidays SET state='CD' WHERE state='China'")

    zj_holidays = [
        ("2026-09-25", "Mid-Autumn Festival"),
        ("2026-09-30", "National Day"),
        ("2026-10-01", "National Day"),
        ("2026-10-02", "National Day"),
        ("2026-10-03", "National Day"),
        ("2026-10-04", "National Day"),
    ]
    applied = []
    for date_str, name in zj_holidays:
        if db.execute(
            "SELECT 1 FROM public_holidays WHERE date=? AND state='ZJ'", (date_str,)
        ).fetchone():
            continue
        day = datetime.date.fromisoformat(date_str).strftime("%A")
        db.execute(
            "INSERT INTO public_holidays (date, day, name, state) VALUES (?,?,?,'ZJ')",
            (date_str, day, name),
        )
        applied.append(f"{date_str} {name}")
    db.commit()
    return "OK - relabeled Johor->MY, China->CD; added ZJ: " + (
        "; ".join(applied) if applied else "(nothing new, already on file)"
    ), 200


@app.route("/hr/fix-manual-pattern-september-weekends", methods=["POST"])
def hr_fix_manual_pattern_september_weekends():
    """One-time fix: like H001/L002 before, these 4 employees are all on
    the 'Manual' work pattern (no auto OFF/REST default), and a handful
    of their September 2026 Sat/Sun rows were left over from a
    whole-month Save as WORKED with no punch time, no meal, nothing -
    not real attendance. Confirmed against each employee's actual
    August 2026 pattern (Sunday always REST; Saturday follows their own
    OFF/WORKED rotation) before picking OFF vs REST per date. Only
    touches rows that are still fully blank (day_type='WORKED' AND both
    time_in/time_out NULL), so it can't clobber a day that turns out to
    have real punch data (e.g. M001's Sept 12, which has a real
    time_in, was deliberately left out of this fix). Re-syncs
    attendance_monthly and re-finalizes September payroll for each
    affected employee afterward. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()

    fixes = {
        "A002": {"2026-09-05": "OFF", "2026-09-06": "REST", "2026-09-13": "REST"},
        "I001": {"2026-09-12": "OFF", "2026-09-13": "REST"},
        "L001": {"2026-09-05": "OFF", "2026-09-06": "REST", "2026-09-13": "REST"},
        "M004": {"2026-09-05": "OFF", "2026-09-06": "REST", "2026-09-13": "REST"},
    }
    applied = []
    for emp_id, dates in fixes.items():
        for date_str, day_type in dates.items():
            cur = db.execute(
                "UPDATE attendance_daily SET day_type=? WHERE emp_id=? AND date=? "
                "AND day_type='WORKED' AND time_in IS NULL AND time_out IS NULL",
                (day_type, emp_id, date_str),
            )
            if cur.rowcount:
                applied.append(f"{emp_id} {date_str} -> {day_type}")

    results = []
    now = datetime.datetime.now().isoformat(timespec="seconds")
    for emp_id in fixes:
        _sync_daily_to_monthly(db, emp_id, 2026, 9)
        result = payroll_calc.calculate_payroll(db, emp_id, 2026, 9)
        db.execute(
            """INSERT INTO payroll_runs (
                emp_id, year, month, basic_salary, fixed_allowance, variable_allowance,
                working_days_in_month, days_worked, paid_leave_days, unpaid_days, unpaid_deduction,
                ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_pay_1_5, ot_pay_2_0, ot_pay_3_0,
                ot_hourly_rate, ot_pay, days_employed, prorate_factor, transport_allowance,
                meal_allowance, cewi_allowance, gross_pay, epf_employee, additional_epf_employee,
                epf_employer, socso_employee, socso_employer, eis_employee, eis_employer, pcb,
                skbbk_employee, hrd_levy_employer, other_deduction, other_deduction_desc,
                total_deductions, net_pay, finalized_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(emp_id, year, month) DO UPDATE SET
                basic_salary=excluded.basic_salary, fixed_allowance=excluded.fixed_allowance,
                variable_allowance=excluded.variable_allowance,
                working_days_in_month=excluded.working_days_in_month,
                days_worked=excluded.days_worked, paid_leave_days=excluded.paid_leave_days,
                unpaid_days=excluded.unpaid_days, unpaid_deduction=excluded.unpaid_deduction,
                ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
                ot_hours_3_0=excluded.ot_hours_3_0, ot_pay_1_5=excluded.ot_pay_1_5,
                ot_pay_2_0=excluded.ot_pay_2_0, ot_pay_3_0=excluded.ot_pay_3_0,
                ot_hourly_rate=excluded.ot_hourly_rate, ot_pay=excluded.ot_pay,
                days_employed=excluded.days_employed, prorate_factor=excluded.prorate_factor,
                transport_allowance=excluded.transport_allowance,
                meal_allowance=excluded.meal_allowance, cewi_allowance=excluded.cewi_allowance,
                gross_pay=excluded.gross_pay, net_pay=excluded.net_pay,
                pcb=excluded.pcb, epf_employee=excluded.epf_employee,
                additional_epf_employee=excluded.additional_epf_employee,
                epf_employer=excluded.epf_employer, socso_employee=excluded.socso_employee,
                socso_employer=excluded.socso_employer, eis_employee=excluded.eis_employee,
                eis_employer=excluded.eis_employer, skbbk_employee=excluded.skbbk_employee,
                hrd_levy_employer=excluded.hrd_levy_employer,
                other_deduction=excluded.other_deduction, other_deduction_desc=excluded.other_deduction_desc,
                total_deductions=excluded.total_deductions, finalized_at=excluded.finalized_at""",
            (
                result["emp_id"], 2026, 9, result["basic_salary"], result["fixed_allowance"],
                result["variable_allowance"], result["working_days_in_month"],
                result["working_days_in_month"] - result["unpaid_days"] - result["paid_leave_days"],
                result["paid_leave_days"], result["unpaid_days"], result["unpaid_deduction"],
                result["ot_hours_1_5"], result["ot_hours_2_0"], result["ot_hours_3_0"],
                result["ot_pay_1_5"], result["ot_pay_2_0"], result["ot_pay_3_0"],
                result["ot_hourly_rate"], result["ot_pay"], result["days_employed"], result["prorate_factor"],
                result["transport_allowance"], result["meal_allowance"], result["cewi_allowance"],
                result["gross_pay"], result["epf_employee"], result["additional_epf_employee"],
                result["epf_employer"],
                result["socso_employee"], result["socso_employer"], result["eis_employee"],
                result["eis_employer"], result["pcb"], result["skbbk_employee"],
                result["hrd_levy_employer"], result["other_deduction"], result["other_deduction_desc"],
                result["total_deductions"], result["net_pay"], now,
            ),
        )
        db.execute(
            """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
               VALUES (?,?,?,?,?,?)
               ON CONFLICT(emp_id, year, month) DO UPDATE SET
                 gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
                 pcb_deducted=excluded.pcb_deducted""",
            (emp_id, 2026, 9, result["gross_pay"], result["epf_employee"], result["pcb"]),
        )
        results.append(f"{emp_id}: re-finalized Sept 2026 (days_worked={result['working_days_in_month'] - result['unpaid_days'] - result['paid_leave_days']}, net_pay={result['net_pay']})")

    db.commit()
    return "OK - attendance fixed: " + ("; ".join(applied) if applied else "(nothing to fix, already applied)") + " | payroll: " + "; ".join(results), 200


@app.route("/hr/fix-i001-september-malaysia-day", methods=["POST"])
def hr_fix_i001_september_malaysia_day():
    """One-time fix: I001 (base MY) had Sept 16 2026 (Malaysia Day, a
    Public Holiday for MY-based staff) still sitting as a leftover
    WORKED placeholder with no punch time - same root cause as the
    other Manual-pattern fixes, just this one date is a PH rather than
    a rest day. Corrects it to PH and clears the blank time fields,
    matching how H001's Sept 16 was fixed earlier. Only touches the row
    if it's still the untouched WORKED-blank placeholder, so it can't
    clobber real data. Re-syncs attendance_monthly and re-finalizes
    September payroll afterward. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_id = "I001"
    date_str = "2026-09-16"

    cur = db.execute(
        "UPDATE attendance_daily SET day_type='PH', time_in=NULL, time_out=NULL, meal_allowance_flag='N' "
        "WHERE emp_id=? AND date=? AND day_type='WORKED' AND time_in IS NULL AND time_out IS NULL",
        (emp_id, date_str),
    )
    applied = f"{emp_id} {date_str} -> PH" if cur.rowcount else "(nothing to fix, already applied)"

    _sync_daily_to_monthly(db, emp_id, 2026, 9)
    result = payroll_calc.calculate_payroll(db, emp_id, 2026, 9)
    now = datetime.datetime.now().isoformat(timespec="seconds")
    db.execute(
        """INSERT INTO payroll_runs (
            emp_id, year, month, basic_salary, fixed_allowance, variable_allowance,
            working_days_in_month, days_worked, paid_leave_days, unpaid_days, unpaid_deduction,
            ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_pay_1_5, ot_pay_2_0, ot_pay_3_0,
            ot_hourly_rate, ot_pay, days_employed, prorate_factor, transport_allowance,
            meal_allowance, cewi_allowance, gross_pay, epf_employee, additional_epf_employee,
            epf_employer, socso_employee, socso_employer, eis_employee, eis_employer, pcb,
            skbbk_employee, hrd_levy_employer, other_deduction, other_deduction_desc,
            total_deductions, net_pay, finalized_at
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(emp_id, year, month) DO UPDATE SET
            basic_salary=excluded.basic_salary, fixed_allowance=excluded.fixed_allowance,
            variable_allowance=excluded.variable_allowance,
            working_days_in_month=excluded.working_days_in_month,
            days_worked=excluded.days_worked, paid_leave_days=excluded.paid_leave_days,
            unpaid_days=excluded.unpaid_days, unpaid_deduction=excluded.unpaid_deduction,
            ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
            ot_hours_3_0=excluded.ot_hours_3_0, ot_pay_1_5=excluded.ot_pay_1_5,
            ot_pay_2_0=excluded.ot_pay_2_0, ot_pay_3_0=excluded.ot_pay_3_0,
            ot_hourly_rate=excluded.ot_hourly_rate, ot_pay=excluded.ot_pay,
            days_employed=excluded.days_employed, prorate_factor=excluded.prorate_factor,
            transport_allowance=excluded.transport_allowance,
            meal_allowance=excluded.meal_allowance, cewi_allowance=excluded.cewi_allowance,
            gross_pay=excluded.gross_pay, net_pay=excluded.net_pay,
            pcb=excluded.pcb, epf_employee=excluded.epf_employee,
            additional_epf_employee=excluded.additional_epf_employee,
            epf_employer=excluded.epf_employer, socso_employee=excluded.socso_employee,
            socso_employer=excluded.socso_employer, eis_employee=excluded.eis_employee,
            eis_employer=excluded.eis_employer, skbbk_employee=excluded.skbbk_employee,
            hrd_levy_employer=excluded.hrd_levy_employer,
            other_deduction=excluded.other_deduction, other_deduction_desc=excluded.other_deduction_desc,
            total_deductions=excluded.total_deductions, finalized_at=excluded.finalized_at""",
        (
            result["emp_id"], 2026, 9, result["basic_salary"], result["fixed_allowance"],
            result["variable_allowance"], result["working_days_in_month"],
            result["working_days_in_month"] - result["unpaid_days"] - result["paid_leave_days"],
            result["paid_leave_days"], result["unpaid_days"], result["unpaid_deduction"],
            result["ot_hours_1_5"], result["ot_hours_2_0"], result["ot_hours_3_0"],
            result["ot_pay_1_5"], result["ot_pay_2_0"], result["ot_pay_3_0"],
            result["ot_hourly_rate"], result["ot_pay"], result["days_employed"], result["prorate_factor"],
            result["transport_allowance"], result["meal_allowance"], result["cewi_allowance"],
            result["gross_pay"], result["epf_employee"], result["additional_epf_employee"],
            result["epf_employer"],
            result["socso_employee"], result["socso_employer"], result["eis_employee"],
            result["eis_employer"], result["pcb"], result["skbbk_employee"],
            result["hrd_levy_employer"], result["other_deduction"], result["other_deduction_desc"],
            result["total_deductions"], result["net_pay"], now,
        ),
    )
    db.execute(
        """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
           VALUES (?,?,?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET
             gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
             pcb_deducted=excluded.pcb_deducted""",
        (emp_id, 2026, 9, result["gross_pay"], result["epf_employee"], result["pcb"]),
    )
    db.commit()
    return (
        "OK - attendance fixed: " + applied
        + f" | payroll: {emp_id} re-finalized Sept 2026 (days_worked="
        + f"{result['working_days_in_month'] - result['unpaid_days'] - result['paid_leave_days']}, net_pay={result['net_pay']})"
    ), 200


@app.route("/hr/fill-k002-september-sundays", methods=["POST"])
def hr_fill_k002_september_sundays():
    """One-time fix: K002 (Manual work pattern) has had no attendance
    saved at all for most of September 2026 (only Sept 2-3 MC exist),
    so every Sunday shows amber/unrecorded rather than REST - confirmed
    with HR that Sunday is her rest day. Fills in the past Sundays only
    (Sept 6, 13, 20 - Sept 27 hasn't happened yet, left alone) as REST.
    Only inserts a row where none exists yet, so it can't clobber real
    data. Re-syncs attendance_monthly and re-finalizes September
    payroll afterward. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_id = "K002"
    sundays = ["2026-09-06", "2026-09-13", "2026-09-20"]

    applied = []
    for date_str in sundays:
        cur = db.execute(
            "INSERT INTO attendance_daily (emp_id, date, day_type) "
            "SELECT ?, ?, 'REST' WHERE NOT EXISTS "
            "(SELECT 1 FROM attendance_daily WHERE emp_id=? AND date=?)",
            (emp_id, date_str, emp_id, date_str),
        )
        if cur.rowcount:
            applied.append(f"{emp_id} {date_str} -> REST")

    _sync_daily_to_monthly(db, emp_id, 2026, 9)
    result = payroll_calc.calculate_payroll(db, emp_id, 2026, 9)
    now = datetime.datetime.now().isoformat(timespec="seconds")
    db.execute(
        """INSERT INTO payroll_runs (
            emp_id, year, month, basic_salary, fixed_allowance, variable_allowance,
            working_days_in_month, days_worked, paid_leave_days, unpaid_days, unpaid_deduction,
            ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_pay_1_5, ot_pay_2_0, ot_pay_3_0,
            ot_hourly_rate, ot_pay, days_employed, prorate_factor, transport_allowance,
            meal_allowance, cewi_allowance, gross_pay, epf_employee, additional_epf_employee,
            epf_employer, socso_employee, socso_employer, eis_employee, eis_employer, pcb,
            skbbk_employee, hrd_levy_employer, other_deduction, other_deduction_desc,
            total_deductions, net_pay, finalized_at
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(emp_id, year, month) DO UPDATE SET
            basic_salary=excluded.basic_salary, fixed_allowance=excluded.fixed_allowance,
            variable_allowance=excluded.variable_allowance,
            working_days_in_month=excluded.working_days_in_month,
            days_worked=excluded.days_worked, paid_leave_days=excluded.paid_leave_days,
            unpaid_days=excluded.unpaid_days, unpaid_deduction=excluded.unpaid_deduction,
            ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
            ot_hours_3_0=excluded.ot_hours_3_0, ot_pay_1_5=excluded.ot_pay_1_5,
            ot_pay_2_0=excluded.ot_pay_2_0, ot_pay_3_0=excluded.ot_pay_3_0,
            ot_hourly_rate=excluded.ot_hourly_rate, ot_pay=excluded.ot_pay,
            days_employed=excluded.days_employed, prorate_factor=excluded.prorate_factor,
            transport_allowance=excluded.transport_allowance,
            meal_allowance=excluded.meal_allowance, cewi_allowance=excluded.cewi_allowance,
            gross_pay=excluded.gross_pay, net_pay=excluded.net_pay,
            pcb=excluded.pcb, epf_employee=excluded.epf_employee,
            additional_epf_employee=excluded.additional_epf_employee,
            epf_employer=excluded.epf_employer, socso_employee=excluded.socso_employee,
            socso_employer=excluded.socso_employer, eis_employee=excluded.eis_employee,
            eis_employer=excluded.eis_employer, skbbk_employee=excluded.skbbk_employee,
            hrd_levy_employer=excluded.hrd_levy_employer,
            other_deduction=excluded.other_deduction, other_deduction_desc=excluded.other_deduction_desc,
            total_deductions=excluded.total_deductions, finalized_at=excluded.finalized_at""",
        (
            result["emp_id"], 2026, 9, result["basic_salary"], result["fixed_allowance"],
            result["variable_allowance"], result["working_days_in_month"],
            result["working_days_in_month"] - result["unpaid_days"] - result["paid_leave_days"],
            result["paid_leave_days"], result["unpaid_days"], result["unpaid_deduction"],
            result["ot_hours_1_5"], result["ot_hours_2_0"], result["ot_hours_3_0"],
            result["ot_pay_1_5"], result["ot_pay_2_0"], result["ot_pay_3_0"],
            result["ot_hourly_rate"], result["ot_pay"], result["days_employed"], result["prorate_factor"],
            result["transport_allowance"], result["meal_allowance"], result["cewi_allowance"],
            result["gross_pay"], result["epf_employee"], result["additional_epf_employee"],
            result["epf_employer"],
            result["socso_employee"], result["socso_employer"], result["eis_employee"],
            result["eis_employer"], result["pcb"], result["skbbk_employee"],
            result["hrd_levy_employer"], result["other_deduction"], result["other_deduction_desc"],
            result["total_deductions"], result["net_pay"], now,
        ),
    )
    db.execute(
        """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
           VALUES (?,?,?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET
             gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
             pcb_deducted=excluded.pcb_deducted""",
        (emp_id, 2026, 9, result["gross_pay"], result["epf_employee"], result["pcb"]),
    )
    db.commit()
    return (
        "OK - attendance filled: " + ("; ".join(applied) if applied else "(nothing to fill, already applied)")
        + f" | payroll: {emp_id} re-finalized Sept 2026 (days_worked="
        + f"{result['working_days_in_month'] - result['unpaid_days'] - result['paid_leave_days']}, net_pay={result['net_pay']})"
    ), 200


@app.route("/hr/fill-w001-w002-september-attendance", methods=["POST"])
def hr_fill_w001_w002_september_attendance():
    """One-time fix: W001 and W002 (both Manual work pattern, base MY)
    had zero September 2026 attendance saved at all - confirmed with HR
    they worked Mon-Sat their Normal Start/End Time (W001 07:30-17:30,
    W002 08:30-17:30), Sunday is REST, and Sept 16 (Malaysia Day) is PH.
    Only fills days up to today (the rest of the month hasn't happened
    yet). Neither is Meal/CEWI eligible so those stay unticked. Only
    inserts a row where none exists yet, so it can't clobber real data.
    Re-syncs attendance_monthly and re-finalizes September payroll for
    both afterward. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    # Hardcoded to "today" as of when this fix was written (2026-09-18),
    # not datetime.date.today() - the real server clock is nowhere near
    # this app's 2026 test data, so it can't be used to bound "so far".
    last_day = datetime.date(2026, 9, 18)
    days_to_fill = (last_day - datetime.date(2026, 9, 1)).days + 1

    times = {"W001": ("07:30", "17:30"), "W002": ("08:30", "17:30")}
    applied = []
    for emp_id, (start, end) in times.items():
        for day in range(1, days_to_fill + 1):
            date_obj = datetime.date(2026, 9, day)
            date_str = date_obj.isoformat()
            if date_obj.weekday() == 6:
                day_type, time_in, time_out = "REST", None, None
            elif date_str == "2026-09-16":
                day_type, time_in, time_out = "PH", None, None
            else:
                day_type, time_in, time_out = "WORKED", start, end
            cur = db.execute(
                "INSERT INTO attendance_daily (emp_id, date, day_type, time_in, time_out) "
                "SELECT ?, ?, ?, ?, ? WHERE NOT EXISTS "
                "(SELECT 1 FROM attendance_daily WHERE emp_id=? AND date=?)",
                (emp_id, date_str, day_type, time_in, time_out, emp_id, date_str),
            )
            if cur.rowcount:
                applied.append(f"{emp_id} {date_str} -> {day_type}")

    results = []
    now = datetime.datetime.now().isoformat(timespec="seconds")
    for emp_id in times:
        _sync_daily_to_monthly(db, emp_id, 2026, 9)
        result = payroll_calc.calculate_payroll(db, emp_id, 2026, 9)
        db.execute(
            """INSERT INTO payroll_runs (
                emp_id, year, month, basic_salary, fixed_allowance, variable_allowance,
                working_days_in_month, days_worked, paid_leave_days, unpaid_days, unpaid_deduction,
                ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_pay_1_5, ot_pay_2_0, ot_pay_3_0,
                ot_hourly_rate, ot_pay, days_employed, prorate_factor, transport_allowance,
                meal_allowance, cewi_allowance, gross_pay, epf_employee, additional_epf_employee,
                epf_employer, socso_employee, socso_employer, eis_employee, eis_employer, pcb,
                skbbk_employee, hrd_levy_employer, other_deduction, other_deduction_desc,
                total_deductions, net_pay, finalized_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(emp_id, year, month) DO UPDATE SET
                basic_salary=excluded.basic_salary, fixed_allowance=excluded.fixed_allowance,
                variable_allowance=excluded.variable_allowance,
                working_days_in_month=excluded.working_days_in_month,
                days_worked=excluded.days_worked, paid_leave_days=excluded.paid_leave_days,
                unpaid_days=excluded.unpaid_days, unpaid_deduction=excluded.unpaid_deduction,
                ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
                ot_hours_3_0=excluded.ot_hours_3_0, ot_pay_1_5=excluded.ot_pay_1_5,
                ot_pay_2_0=excluded.ot_pay_2_0, ot_pay_3_0=excluded.ot_pay_3_0,
                ot_hourly_rate=excluded.ot_hourly_rate, ot_pay=excluded.ot_pay,
                days_employed=excluded.days_employed, prorate_factor=excluded.prorate_factor,
                transport_allowance=excluded.transport_allowance,
                meal_allowance=excluded.meal_allowance, cewi_allowance=excluded.cewi_allowance,
                gross_pay=excluded.gross_pay, net_pay=excluded.net_pay,
                pcb=excluded.pcb, epf_employee=excluded.epf_employee,
                additional_epf_employee=excluded.additional_epf_employee,
                epf_employer=excluded.epf_employer, socso_employee=excluded.socso_employee,
                socso_employer=excluded.socso_employer, eis_employee=excluded.eis_employee,
                eis_employer=excluded.eis_employer, skbbk_employee=excluded.skbbk_employee,
                hrd_levy_employer=excluded.hrd_levy_employer,
                other_deduction=excluded.other_deduction, other_deduction_desc=excluded.other_deduction_desc,
                total_deductions=excluded.total_deductions, finalized_at=excluded.finalized_at""",
            (
                result["emp_id"], 2026, 9, result["basic_salary"], result["fixed_allowance"],
                result["variable_allowance"], result["working_days_in_month"],
                result["working_days_in_month"] - result["unpaid_days"] - result["paid_leave_days"],
                result["paid_leave_days"], result["unpaid_days"], result["unpaid_deduction"],
                result["ot_hours_1_5"], result["ot_hours_2_0"], result["ot_hours_3_0"],
                result["ot_pay_1_5"], result["ot_pay_2_0"], result["ot_pay_3_0"],
                result["ot_hourly_rate"], result["ot_pay"], result["days_employed"], result["prorate_factor"],
                result["transport_allowance"], result["meal_allowance"], result["cewi_allowance"],
                result["gross_pay"], result["epf_employee"], result["additional_epf_employee"],
                result["epf_employer"],
                result["socso_employee"], result["socso_employer"], result["eis_employee"],
                result["eis_employer"], result["pcb"], result["skbbk_employee"],
                result["hrd_levy_employer"], result["other_deduction"], result["other_deduction_desc"],
                result["total_deductions"], result["net_pay"], now,
            ),
        )
        db.execute(
            """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
               VALUES (?,?,?,?,?,?)
               ON CONFLICT(emp_id, year, month) DO UPDATE SET
                 gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
                 pcb_deducted=excluded.pcb_deducted""",
            (emp_id, 2026, 9, result["gross_pay"], result["epf_employee"], result["pcb"]),
        )
        results.append(f"{emp_id}: re-finalized Sept 2026 (days_worked={result['working_days_in_month'] - result['unpaid_days'] - result['paid_leave_days']}, net_pay={result['net_pay']})")

    db.commit()
    return "OK - attendance filled: " + (f"{len(applied)} day(s) inserted" if applied else "(nothing to fill, already applied)") + " | payroll: " + "; ".join(results), 200


@app.route("/hr/fill-s001-september-sundays", methods=["POST"])
def hr_fill_s001_september_sundays():
    """One-time fix: S001 (Manual pattern, base CD) has real punch data
    for Sept 9-12 and 14-17, but nothing at all for Sept 1-8 or Sept 13
    (a Sunday) - confirmed with HR that Sunday is her rest day, so fills
    just that Sunday (Sept 6 too, also blank) as REST. Sept 1-5, 7, 8
    are weekdays with no confirmed data and are deliberately left alone
    - only the confirmed rest day is being filled here. Only inserts a
    row where none exists yet, so it can't clobber real data. Re-syncs
    attendance_monthly and re-finalizes September payroll afterward.
    Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_id = "S001"
    sundays = ["2026-09-06", "2026-09-13"]

    applied = []
    for date_str in sundays:
        cur = db.execute(
            "INSERT INTO attendance_daily (emp_id, date, day_type) "
            "SELECT ?, ?, 'REST' WHERE NOT EXISTS "
            "(SELECT 1 FROM attendance_daily WHERE emp_id=? AND date=?)",
            (emp_id, date_str, emp_id, date_str),
        )
        if cur.rowcount:
            applied.append(f"{emp_id} {date_str} -> REST")

    _sync_daily_to_monthly(db, emp_id, 2026, 9)
    result = payroll_calc.calculate_payroll(db, emp_id, 2026, 9)
    now = datetime.datetime.now().isoformat(timespec="seconds")
    db.execute(
        """INSERT INTO payroll_runs (
            emp_id, year, month, basic_salary, fixed_allowance, variable_allowance,
            working_days_in_month, days_worked, paid_leave_days, unpaid_days, unpaid_deduction,
            ot_hours_1_5, ot_hours_2_0, ot_hours_3_0, ot_pay_1_5, ot_pay_2_0, ot_pay_3_0,
            ot_hourly_rate, ot_pay, days_employed, prorate_factor, transport_allowance,
            meal_allowance, cewi_allowance, gross_pay, epf_employee, additional_epf_employee,
            epf_employer, socso_employee, socso_employer, eis_employee, eis_employer, pcb,
            skbbk_employee, hrd_levy_employer, other_deduction, other_deduction_desc,
            total_deductions, net_pay, finalized_at
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(emp_id, year, month) DO UPDATE SET
            basic_salary=excluded.basic_salary, fixed_allowance=excluded.fixed_allowance,
            variable_allowance=excluded.variable_allowance,
            working_days_in_month=excluded.working_days_in_month,
            days_worked=excluded.days_worked, paid_leave_days=excluded.paid_leave_days,
            unpaid_days=excluded.unpaid_days, unpaid_deduction=excluded.unpaid_deduction,
            ot_hours_1_5=excluded.ot_hours_1_5, ot_hours_2_0=excluded.ot_hours_2_0,
            ot_hours_3_0=excluded.ot_hours_3_0, ot_pay_1_5=excluded.ot_pay_1_5,
            ot_pay_2_0=excluded.ot_pay_2_0, ot_pay_3_0=excluded.ot_pay_3_0,
            ot_hourly_rate=excluded.ot_hourly_rate, ot_pay=excluded.ot_pay,
            days_employed=excluded.days_employed, prorate_factor=excluded.prorate_factor,
            transport_allowance=excluded.transport_allowance,
            meal_allowance=excluded.meal_allowance, cewi_allowance=excluded.cewi_allowance,
            gross_pay=excluded.gross_pay, net_pay=excluded.net_pay,
            pcb=excluded.pcb, epf_employee=excluded.epf_employee,
            additional_epf_employee=excluded.additional_epf_employee,
            epf_employer=excluded.epf_employer, socso_employee=excluded.socso_employee,
            socso_employer=excluded.socso_employer, eis_employee=excluded.eis_employee,
            eis_employer=excluded.eis_employer, skbbk_employee=excluded.skbbk_employee,
            hrd_levy_employer=excluded.hrd_levy_employer,
            other_deduction=excluded.other_deduction, other_deduction_desc=excluded.other_deduction_desc,
            total_deductions=excluded.total_deductions, finalized_at=excluded.finalized_at""",
        (
            result["emp_id"], 2026, 9, result["basic_salary"], result["fixed_allowance"],
            result["variable_allowance"], result["working_days_in_month"],
            result["working_days_in_month"] - result["unpaid_days"] - result["paid_leave_days"],
            result["paid_leave_days"], result["unpaid_days"], result["unpaid_deduction"],
            result["ot_hours_1_5"], result["ot_hours_2_0"], result["ot_hours_3_0"],
            result["ot_pay_1_5"], result["ot_pay_2_0"], result["ot_pay_3_0"],
            result["ot_hourly_rate"], result["ot_pay"], result["days_employed"], result["prorate_factor"],
            result["transport_allowance"], result["meal_allowance"], result["cewi_allowance"],
            result["gross_pay"], result["epf_employee"], result["additional_epf_employee"],
            result["epf_employer"],
            result["socso_employee"], result["socso_employer"], result["eis_employee"],
            result["eis_employer"], result["pcb"], result["skbbk_employee"],
            result["hrd_levy_employer"], result["other_deduction"], result["other_deduction_desc"],
            result["total_deductions"], result["net_pay"], now,
        ),
    )
    db.execute(
        """INSERT INTO pcb_monthly_record (emp_id, year, month, gross_remun, epf_employee, pcb_deducted)
           VALUES (?,?,?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET
             gross_remun=excluded.gross_remun, epf_employee=excluded.epf_employee,
             pcb_deducted=excluded.pcb_deducted""",
        (emp_id, 2026, 9, result["gross_pay"], result["epf_employee"], result["pcb"]),
    )
    db.commit()
    return (
        "OK - attendance filled: " + ("; ".join(applied) if applied else "(nothing to fill, already applied)")
        + f" | payroll: {emp_id} re-finalized Sept 2026 (days_worked="
        + f"{result['working_days_in_month'] - result['unpaid_days'] - result['paid_leave_days']}, net_pay={result['net_pay']})"
    ), 200


@app.route("/hr/fix-n001-may-al-days", methods=["POST"])
def hr_fix_n001_may_al_days():
    """One-time fix: N001's attendance_monthly for May 2026 had al_days=7,
    but the actual attendance_daily records for that month only have 5
    days marked AL (5/8, 5/9, 5/11, 5/12, 5/13) - matching her 2 Approved
    leave_requests for May (2 days + 3 days = 5). The extra 2 days were
    stale, left over from before those requests were properly reflected
    day-by-day, never re-synced since. Re-syncing from attendance_daily
    (the authoritative source) corrects it to 5, fixing her Staff Portal
    AL balance (was showing -2 days used 14, should be 0 used 12).
    Deliberately does NOT touch payroll_runs/re-finalize payroll - a
    much bigger, separate discrepancy was found there (May's finalized
    payroll_runs shows working_days_in_month=26/days_worked=26/
    paid_leave_days=0, completely disconnected from attendance_monthly,
    and the same pattern repeats across most of Jan-Jul 2026) that
    needs its own review with Linda before anything payroll-related is
    touched, not bundled into this display fix. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_id = "N001"

    before = db.execute(
        "SELECT al_days FROM attendance_monthly WHERE emp_id=? AND year=2026 AND month=5", (emp_id,)
    ).fetchone()
    _sync_daily_to_monthly(db, emp_id, 2026, 5)
    after = db.execute(
        "SELECT al_days FROM attendance_monthly WHERE emp_id=? AND year=2026 AND month=5", (emp_id,)
    ).fetchone()
    db.commit()
    return (
        f"OK - {emp_id} May 2026 attendance_monthly.al_days: "
        f"{before['al_days'] if before else None} -> {after['al_days'] if after else None} "
        "(payroll_runs deliberately untouched - see docstring)"
    ), 200


@app.route("/hr/split-al-bf-and-adjustment", methods=["POST"])
def hr_split_al_bf_and_adjustment():
    """One-time fix: the AL Adjustment Log briefly wrote its running
    total onto employees.al_bf_days (the true year-end brought-forward
    field) before al_adjustment_days existed as its own separate column
    - Linda pointed out AL Brought Forward needs to stay meaningful on
    its own (days carried from last year), separate from ad-hoc AL
    Adjustment entries (e.g. a replacement day for working a rest day/
    public holiday). For every employee with rows in al_adjustments,
    moves the sum of those days off al_bf_days and onto
    al_adjustment_days - net balance (al_bf_days + al_adjustment_days)
    is unchanged, this only re-labels which bucket it sits in. Safe to
    re-run (each employee's total is recomputed fresh, not incremented
    again)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    sums = db.execute(
        "SELECT emp_id, COALESCE(SUM(days),0) AS total FROM al_adjustments GROUP BY emp_id"
    ).fetchall()
    applied = []
    for row in sums:
        emp_id, total = row["emp_id"], row["total"]
        before = db.execute("SELECT al_bf_days, al_adjustment_days FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
        if before is None:
            continue
        if (before["al_adjustment_days"] or 0) != 0:
            continue  # already split for this employee - re-running must not subtract al_bf_days again
        db.execute(
            "UPDATE employees SET al_bf_days = COALESCE(al_bf_days,0) - ?, al_adjustment_days = ? WHERE emp_id=?",
            (total, total, emp_id),
        )
        applied.append(f"{emp_id}: al_bf_days {before['al_bf_days'] or 0} -> {(before['al_bf_days'] or 0) - total}, al_adjustment_days -> {total}")
    db.commit()
    return "OK - " + ("; ".join(applied) if applied else "(nothing to split, already applied)"), 200


@app.route("/hr/assign-w001-w002-k004-to-kee", methods=["POST"])
def hr_assign_w001_w002_k004_to_kee():
    """One-time fix: W001, W002, and K004 had no Appraisal supervisor or
    Leave Approver set, so they never showed up under Mr Kee's own
    restricted Appraisals/Leave Requests views - sets both fields to
    'kee' (hr_users.username) for all three. K003 is deliberately
    excluded - that's Kee's own employee record, so he can't be his own
    supervisor/approver. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_ids = ["W001", "W002", "K004"]
    applied = []
    for emp_id in emp_ids:
        cur = db.execute(
            "UPDATE employees SET appraisal_supervisor_username='kee', leave_approver_username='kee' WHERE emp_id=?",
            (emp_id,),
        )
        if cur.rowcount:
            applied.append(emp_id)
    db.commit()
    return "OK - assigned to Kee: " + (", ".join(applied) if applied else "(no matching employees found)"), 200


@app.route("/hr/clear-k004-pre-join-attendance", methods=["POST"])
def hr_clear_k004_pre_join_attendance():
    """One-time fix: K004 (Kong Wen Ho) joined 2026-09-16, but a Save
    Month on her Daily Attendance page wrote a row for every day of
    September - the same "whole-month Save defaults every blank day to
    WORKED" pattern behind most of this session's other fixes, just
    happening on day one for a brand-new employee this time. Deletes
    the rows for dates before her actual Date Joined (they were never
    real attendance - she wasn't employed yet), then re-syncs
    attendance_monthly. No payroll_runs exists yet for her, so nothing
    payroll-related to touch. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_id = "K004"
    emp = db.execute("SELECT date_joined FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
    if emp is None or not emp["date_joined"]:
        return "OK - (employee not found or no date_joined on file)", 200
    cur = db.execute(
        "DELETE FROM attendance_daily WHERE emp_id=? AND date < ?", (emp_id, emp["date_joined"]),
    )
    deleted = cur.rowcount
    _sync_daily_to_monthly(db, emp_id, 2026, 9)
    db.commit()
    return f"OK - deleted {deleted} pre-join attendance row(s) for {emp_id} (before {emp['date_joined']})", 200


@app.route("/hr/clear-k004-blank-placeholder-attendance", methods=["POST"])
def hr_clear_k004_blank_placeholder_attendance():
    """One-time fix: after the pre-join rows above were cleared, K004's
    September Daily Attendance page was Saved once more before the Save
    Month code fix (skip blank untouched WORKED days) went live, which
    wrote the same placeholder WORKED/blank rows straight back - both the
    pre-join days again and blank rows for future dates she has no real
    data for yet. Deletes every attendance_daily row for K004 that is
    still just the untouched WORKED default (day_type='WORKED', no Time
    In, no Time Out), leaving her real 16/17 September entries and her
    REST Sundays untouched, then re-syncs attendance_monthly. Safe to
    re-run - matches exactly what the deployed Save Month fix now
    prevents going forward."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    db = get_db()
    emp_id = "K004"
    cur = db.execute(
        """DELETE FROM attendance_daily
           WHERE emp_id=? AND day_type='WORKED' AND (time_in IS NULL OR time_in='')
             AND (time_out IS NULL OR time_out='')""",
        (emp_id,),
    )
    deleted = cur.rowcount
    _sync_daily_to_monthly(db, emp_id, 2026, 9)
    db.commit()
    return f"OK - deleted {deleted} blank placeholder attendance row(s) for {emp_id}", 200


@app.route("/hr/set-base-off-day", methods=["POST"])
def hr_set_base_off_day():
    """Reusable one-off tool for a base-wide day status (e.g. Chengdu's
    alternate off Saturdays, or a public holiday added to the calendar
    after HR had already saved blank WORKED placeholders for that date).
    POST fields: token, base (e.g. CD), date (YYYY-MM-DD), day_type
    (optional, one of DAY_TYPES, default "OFF"), dry_run (optional, "1" =
    only report, change nothing). For each employee of that base employed
    on that date: no row, or a WORKED row with no Time In and no Time Out
    (an untouched placeholder), becomes day_type. A WORKED row with a real
    punch time is NOT touched and is listed in the reply - they physically
    worked, and (as with August's off Saturdays) that's for HR to decide,
    not for a bulk change to erase. Any other existing status (leave,
    OFF/REST/PH already set, etc.) is left alone. Re-syncs each changed
    employee's month. Safe to re-run."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    base = request.form.get("base", "")
    date_str = request.form.get("date", "")
    day_type = request.form.get("day_type") or "OFF"
    dry_run = request.form.get("dry_run") == "1"
    if base not in BASE_OPTIONS:
        return f"ERROR - base must be one of {BASE_OPTIONS}", 400
    if day_type not in DAY_TYPES:
        return f"ERROR - day_type must be one of {DAY_TYPES}", 400
    try:
        the_date = datetime.date.fromisoformat(date_str)
    except ValueError:
        return "ERROR - date must be YYYY-MM-DD", 400
    db = get_db()
    employees = db.execute(
        """SELECT emp_id FROM employees
           WHERE base=? AND status='Active'
             AND (date_joined IS NULL OR date_joined = '' OR date_joined <= ?)
           ORDER BY emp_id""",
        (base, date_str),
    ).fetchall()
    changed, kept_punched, untouched = [], [], []
    for e in employees:
        emp_id = e["emp_id"]
        row = db.execute(
            "SELECT day_type, time_in, time_out FROM attendance_daily WHERE emp_id=? AND date=?",
            (emp_id, date_str),
        ).fetchone()
        if row is None or (row["day_type"] == "WORKED" and not row["time_in"] and not row["time_out"]):
            changed.append(emp_id)
            if not dry_run:
                db.execute(
                    """INSERT INTO attendance_daily (emp_id, date, day_type, time_in, time_out,
                           meal_allowance_flag, cewi_flag, ot_hours_1_5, ot_hours_2_0, ot_hours_3_0)
                       VALUES (?,?,?, NULL, NULL, 'N', 'N', 0, 0, 0)
                       ON CONFLICT(emp_id, date) DO UPDATE SET day_type=excluded.day_type, time_in=NULL,
                           time_out=NULL, meal_allowance_flag='N', cewi_flag='N'""",
                    (emp_id, date_str, day_type),
                )
        elif row["day_type"] == "WORKED":
            kept_punched.append(f"{emp_id} ({row['time_in'] or '-'}-{row['time_out'] or '-'})")
        else:
            untouched.append(f"{emp_id}={row['day_type']}")
    if not dry_run:
        for emp_id in changed:
            _sync_daily_to_monthly(db, emp_id, the_date.year, the_date.month)
        db.commit()
    return (
        f"{'DRY RUN - nothing changed. ' if dry_run else 'OK - '}{base} {date_str}: "
        f"{'would set' if dry_run else 'set'} {day_type} for {len(changed)}: {', '.join(changed) or '-'}. "
        f"Left alone (real punch times, still WORKED): {', '.join(kept_punched) or '-'}. "
        f"Left alone (already other status): {', '.join(untouched) or '-'}."
    ), 200


LEAVE_DAY_TYPE_TO_MONTHLY_COLUMN = {"AL": "al_days", "MC": "mc_days", "HL": "hl_days", "UL": "ul_days",
                                     "OTHER_PAID": "other_paid_leave"}


def _resync_leave_days_from_daily(db, emp_id, year, month):
    """Recomputes attendance_monthly's AL/MC/HL/UL/Other Paid columns for
    one employee/month by counting attendance_daily rows - the fix for a
    monthly leave total that has drifted from the daily records (e.g. an
    approved MC marked on the daily rows but reading a different number on
    the monthly row the Staff Portal shows). Deliberately touches ONLY
    those five columns: Days Worked, Working Days, Meal/CEWI days and OT
    are often typed by hand on the monthly Attendance page and a full
    rebuild from daily would overwrite them. Never touches payroll_runs.
    Returns the list of "column: before -> after" change strings (empty if
    nothing needed changing), or None if there's no attendance_monthly row
    for that month to correct. Doesn't commit."""
    monthly = db.execute(
        "SELECT * FROM attendance_monthly WHERE emp_id=? AND year=? AND month=?", (emp_id, year, month)
    ).fetchone()
    if monthly is None:
        return None
    counts = {col: 0.0 for col in LEAVE_DAY_TYPE_TO_MONTHLY_COLUMN.values()}
    daily_rows = db.execute(
        "SELECT * FROM attendance_daily WHERE emp_id=? AND date LIKE ?",
        (emp_id, f"{year:04d}-{month:02d}-%"),
    ).fetchall()
    for r in daily_rows:
        if r["day_type"] in LEAVE_DAY_TYPE_TO_MONTHLY_COLUMN:
            counts[LEAVE_DAY_TYPE_TO_MONTHLY_COLUMN[r["day_type"]]] += 1.0
        half_type = _half_leave_type(r)
        if half_type in LEAVE_DAY_TYPE_TO_MONTHLY_COLUMN:
            counts[LEAVE_DAY_TYPE_TO_MONTHLY_COLUMN[half_type]] += 0.5
    changes = [f"{col}: {monthly[col]} -> {val}" for col, val in counts.items() if (monthly[col] or 0) != val]
    if changes:
        db.execute(
            """UPDATE attendance_monthly SET al_days=?, mc_days=?, hl_days=?, ul_days=?, other_paid_leave=?
               WHERE emp_id=? AND year=? AND month=?""",
            (counts["al_days"], counts["mc_days"], counts["hl_days"], counts["ul_days"],
             counts["other_paid_leave"], emp_id, year, month),
        )
    return changes


def _approved_leave_overlaps(db, emp_id, leave_type, start_date, end_date, half_day=None):
    """True if this employee already has another Approved leave request of
    the SAME leave type overlapping this date range - the guard against
    the exact bug that inflated K002's September Medical Leave: the same
    leave submitted (or keyed in) and approved twice, each approval adding
    its days onto the monthly total again. Narrow on purpose - different
    leave TYPES overlapping the same day is a rare, legitimate edge case
    this doesn't block. A morning half-day and an afternoon half-day of the
    same type on the same date don't overlap (together they're one day)."""
    try:
        return db.execute(
            """SELECT 1 FROM leave_requests WHERE emp_id=? AND leave_type=? AND status='Approved'
               AND start_date<=? AND end_date>=?
               AND NOT (half_day IS NOT NULL AND ? IS NOT NULL AND half_day != ?)""",
            (emp_id, leave_type, end_date, start_date, half_day, half_day),
        ).fetchone() is not None
    except sqlite3.OperationalError:  # half_day column not migrated in yet
        return db.execute(
            """SELECT 1 FROM leave_requests WHERE emp_id=? AND leave_type=? AND status='Approved'
               AND start_date<=? AND end_date>=?""",
            (emp_id, leave_type, end_date, start_date),
        ).fetchone() is not None


def _unsync_deleted_leave_request(db, leave_request):
    """After an APPROVED leave request is deleted, undoes what approving it
    had already added: for each date in its range, if no OTHER approved
    request still covers that date, clears the attendance_daily row for
    that date - but only if it's still exactly the day_type this request
    set (so a day HR has since edited by hand, e.g. back to WORKED, is
    left alone) - then re-syncs attendance_monthly's leave columns for
    every month touched from what attendance_daily now says. This is the
    fix for the pattern behind K002's stale July AL: deleting an approved
    request used to leave its already-added days stranded on the monthly
    total forever, since the delete route never touched attendance_monthly
    at all. Doesn't commit."""
    day_type = LEAVE_TYPE_TO_DAY_TYPE.get(leave_request["leave_type"])
    if day_type is None:
        return
    half = _leave_half_day(leave_request)
    if half:
        date_str = leave_request["start_date"]
        row = db.execute(
            "SELECT * FROM attendance_daily WHERE emp_id=? AND date=?", (leave_request["emp_id"], date_str)
        ).fetchone()
        if row is not None:
            other = "PM" if half == "AM" else "AM"
            if _half_leave_type(row) == day_type and row["half_leave_session"] == half:
                db.execute(
                    "UPDATE attendance_daily SET half_leave_type=NULL, half_leave_session=NULL WHERE id=?",
                    (row["id"],),
                )
                if (not row["time_in"] and not row["time_out"] and row["meal_allowance_flag"] != "Y"
                        and row["cewi_flag"] != "Y"
                        and not (row["ot_hours_1_5"] or row["ot_hours_2_0"] or row["ot_hours_3_0"])):
                    db.execute("DELETE FROM attendance_daily WHERE id=?", (row["id"],))  # bare row we created
            elif row["day_type"] == day_type:
                # The two halves had merged into one full leave day; only
                # this half goes, so the other half stays as half leave.
                db.execute(
                    """UPDATE attendance_daily SET day_type='WORKED', half_leave_type=?, half_leave_session=?
                       WHERE id=?""",
                    (day_type, other, row["id"]),
                )
        d = datetime.date.fromisoformat(date_str)
        _resync_leave_days_from_daily(db, leave_request["emp_id"], d.year, d.month)
        # Approving took half a day off Days Worked and the whole day off Meal and
        # CEWI days (both are for full days only); give them back
        # (never above the month's working days).
        db.execute(
            """UPDATE attendance_monthly SET
                   days_worked = MIN(COALESCE(days_worked, 0) + 0.5, COALESCE(working_days_in_month, 0)),
                   meal_eligible_days = MIN(COALESCE(meal_eligible_days, 0) + 1, COALESCE(working_days_in_month, 0)),
                   cewi_eligible_days = MIN(COALESCE(cewi_eligible_days, 0) + 1, COALESCE(working_days_in_month, 0))
               WHERE emp_id=? AND year=? AND month=?""",
            (leave_request["emp_id"], d.year, d.month),
        )
        return
    start = datetime.date.fromisoformat(leave_request["start_date"])
    end = datetime.date.fromisoformat(leave_request["end_date"])
    months_touched = set()
    day = start
    while day <= end:
        date_str = day.isoformat()
        still_covered = db.execute(
            """SELECT 1 FROM leave_requests WHERE emp_id=? AND status='Approved'
               AND start_date<=? AND end_date>=?""",
            (leave_request["emp_id"], date_str, date_str),
        ).fetchone()
        if not still_covered:
            db.execute(
                "DELETE FROM attendance_daily WHERE emp_id=? AND date=? AND day_type=?",
                (leave_request["emp_id"], date_str, day_type),
            )
        months_touched.add((day.year, day.month))
        day += datetime.timedelta(days=1)
    for year, month in months_touched:
        _resync_leave_days_from_daily(db, leave_request["emp_id"], year, month)


@app.route("/hr/resync-leave-days-from-daily", methods=["POST"])
def hr_resync_leave_days_from_daily():
    """Reusable one-off tool: sets one employee's leave-day columns on
    attendance_monthly for one month from their attendance_daily rows (see
    _resync_leave_days_from_daily). Never touches payroll_runs, so a
    finalized payroll stays as it was. POST fields: token, emp_id, year,
    month, dry_run (optional, "1" = report only)."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    emp_id = request.form.get("emp_id", "")
    try:
        year, month = int(request.form.get("year", "")), int(request.form.get("month", ""))
        datetime.date(year, month, 1)
    except ValueError:
        return "ERROR - year and month must be a valid month", 400
    dry_run = request.form.get("dry_run") == "1"
    db = get_db()
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return f"ERROR - no employee {emp_id}", 404
    changes = _resync_leave_days_from_daily(db, emp_id, year, month)
    if changes is None:
        return f"ERROR - {emp_id} has no attendance_monthly row for {year}-{month:02d} to correct", 404
    if dry_run or not changes:
        db.rollback()
    else:
        db.commit()
    return (
        f"{'DRY RUN - nothing changed. ' if dry_run else 'OK - '}{emp_id} {year}-{month:02d} "
        f"leave days {'would change' if dry_run else 'changed'}: "
        f"{'; '.join(changes) if changes else 'nothing (already matches the daily records)'}. "
        "Days Worked, Working Days, Meal/CEWI, OT and payroll_runs untouched."
    ), 200


@app.route("/hr/add-tp3", methods=["POST"])
def hr_add_tp3():
    """Reusable one-off tool: records an employee's signed TP3 (prior
    employer income this year) - the three amounts PCB adds onto their year-
    to-date figures (tp3_prior_gross / _epf_employee / _pcb, marked
    submitted) and, optionally, the signed PDF filed under Documents as
    "TP3 (Prior Employer Income)". POST fields: token, emp_id, prior_gross,
    prior_epf, prior_pcb, tp3_date (optional), notes (optional), file
    (optional PDF), dry_run (optional, "1" = report only). Only the TP3
    columns of tax_profile are touched; the rest of the tax profile is kept.
    Re-running with the same file name doesn't file the PDF twice."""
    token = os.environ.get("RESTORE_TOKEN")
    if not token or request.form.get("token") != token:
        abort(404)
    emp_id = request.form.get("emp_id", "")
    dry_run = request.form.get("dry_run") == "1"
    db = get_db()
    if db.execute("SELECT 1 FROM employees WHERE emp_id=?", (emp_id,)).fetchone() is None:
        return f"ERROR - no employee {emp_id}", 404
    try:
        gross = round(float(request.form.get("prior_gross", "")), 2)
        epf = round(float(request.form.get("prior_epf", "")), 2)
        pcb = round(float(request.form.get("prior_pcb", "")), 2)
    except ValueError:
        return "ERROR - prior_gross, prior_epf and prior_pcb must be numbers", 400
    tp3_date = request.form.get("tp3_date") or None
    notes = request.form.get("notes") or None
    file = request.files.get("file")
    original_name = secure_filename(file.filename) if file and file.filename else None
    if original_name and original_name.rsplit(".", 1)[-1].lower() not in ALLOWED_DOC_EXTENSIONS:
        return "ERROR - file type not allowed", 400

    fields = ["tp3_submitted", "tp3_date", "tp3_prior_gross", "tp3_prior_epf_employee", "tp3_prior_pcb"]
    row = db.execute("SELECT * FROM tax_profile WHERE emp_id=?", (emp_id,)).fetchone()
    before = {f: (row[f] if row else None) for f in fields}
    after = {"tp3_submitted": "Y", "tp3_date": tp3_date, "tp3_prior_gross": gross,
             "tp3_prior_epf_employee": epf, "tp3_prior_pcb": pcb}
    changes = [f"{f}: {before[f]} -> {after[f]}" for f in fields if before[f] != after[f]]

    doc_note = "no file sent"
    if original_name:
        already = db.execute(
            "SELECT 1 FROM employee_documents WHERE emp_id=? AND doc_type='TP3 (Prior Employer Income)' AND original_name=?",
            (emp_id, original_name),
        ).fetchone()
        doc_note = f"{original_name} already filed - not added again" if already else f"{original_name} would be filed under Documents"

    if not dry_run:
        if row is None:
            db.execute("INSERT INTO tax_profile (emp_id) VALUES (?)", (emp_id,))
        db.execute(
            """UPDATE tax_profile SET tp3_submitted='Y', tp3_date=?, tp3_prior_gross=?,
                   tp3_prior_epf_employee=?, tp3_prior_pcb=? WHERE emp_id=?""",
            (tp3_date, gross, epf, pcb, emp_id),
        )
        if original_name and not already:
            emp_dir = os.path.join(UPLOAD_DIR, emp_id)
            os.makedirs(emp_dir, exist_ok=True)
            stored_name = f"{uuid.uuid4().hex}_{original_name}"
            file.save(os.path.join(emp_dir, stored_name))
            db.execute(
                """INSERT INTO employee_documents (emp_id, doc_type, original_name, stored_name, notes, uploaded_at)
                   VALUES (?,?,?,?,?,?)""",
                (emp_id, "TP3 (Prior Employer Income)", original_name, stored_name, notes,
                 datetime.datetime.now().isoformat(timespec="seconds")),
            )
            doc_note = f"{original_name} filed under Documents"
        db.commit()
    return (
        f"{'DRY RUN - nothing changed. ' if dry_run else 'OK - '}{emp_id} TP3: "
        f"{'; '.join(changes) if changes else 'tax profile already matches'}. Document: {doc_note}."
    ), 200


if __name__ == "__main__":
    app.run(debug=True, port=5000)
