from __future__ import annotations
import calendar
import datetime
import os
import sqlite3
from pathlib import Path
from contextlib import contextmanager
from collections import defaultdict
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from .dashboard import add_sps_dashboard
from .paths import APP_DIR
from .security import admin_write, require_admin
_HERE = str(APP_DIR)
DB_PATH = str(APP_DIR / 'production_issues.db')


TABLE_COLS = [
    ("date", "Date", 125, False),
    ("system", "System No.", 230, True),
    ("family", "Product Family", 130, False),
    ("type", "Issue Type", 165, True),
    ("sps", "SPS No.", 145, False),
    ("ncr", "NCR No.", 145, False),
    ("status", "Status", 145, False),
    ("desc", "Issue Description", 530, True),
    ("solution", "Solution", 530, True),
    ("sol_date", "Sol. Date", 145, False),
    ("crf", "CRF", 100, False),
    ("esw", "ESW", 100, False),
    ("scv", "SCV", 100, False),
    ("remarks", "Remarks", 530, True),
]


FAMILIES = ["FEP", "DDP", "ETCH", "MDP", "EPI", "SPOTBUY/SPARES"]


ISSUE_TYPES = [
    "BOM Error",
    "Document Discrepancy",
    "Document Error",
    "Missing Document",
    "Design Error",
    "Request for Deviation",
    "Others",
]


TRACKER_TYPES = ["Engineering", "Material"]


MONTH_NAMES = ["All"] + [datetime.date(2000, m, 1).strftime("%B") for m in range(1, 13)]


YEAR_OPTS = ["All"] + [str(y) for y in range(2022, datetime.date.today().year + 3)]


TREND_MONTHS = [calendar.month_abbr[i] for i in range(1, 13)]


BULK_IMPORT_COLORS = ["#60a5fa", "#34d399", "#f59e0b", "#f472b6", "#a78bfa", "#22d3ee", "#f87171", "#cbd5e1"]


TREND_ISSUE_COLORS = {
    "BOM Error": "#34d399",
    "Document Discrepancy": "#60a5fa",
    "Document Error": "#f59e0b",
    "Missing Document": "#f472b6",
    "Design Error": "#a78bfa",
    "Request for Deviation": "#22d3ee",
    "Others": "#fb7185",
}


BULK_IMPORT_HEADERS = [
    "Date Reported",
    "System Number",
    "Product Family",
    "Issue Type",
    "Issue Description",
    "SPS Number",
    "NCR Number",
    "Status",
    "Solution",
    "Solution Date",
    "CRF",
    "ESW",
    "SCV",
    "Remarks",
    "Tracker Type",
]


BULK_IMPORT_TEMPLATE_PREFIX = "PIT_Bulk_Import_Template"


@contextmanager
def _db():
    connection = sqlite3.connect(f'{Path(DB_PATH).as_uri()}?mode=rw', uri=True, timeout=30)
    try:
        with connection:
            yield connection
    finally:
        connection.close()


def _row_factory(cursor, row):
    return dict(zip([d[0] for d in cursor.description], row))


def _normalize_key(value):
    return "".join(ch for ch in str(value or "").strip().lower() if ch.isalnum())


def _clean_text(value):
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    return str(value).strip()


def _coerce_date_to_iso(value):
    if not value:
        return ""
    if isinstance(value, datetime.datetime):
        return value.date().strftime("%Y-%m-%d")
    if isinstance(value, datetime.date):
        return value.strftime("%Y-%m-%d")
    text = _clean_text(value)
    if not text:
        return ""
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y", "%d %b %Y", "%d %B %Y"):
        try:
            return datetime.datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except Exception:
            pass
    return text


def _resolve_choice(value, allowed_values):
    text = _clean_text(value)
    if not text:
        return ""
    norm = _normalize_key(text)
    for allowed in allowed_values:
        if _normalize_key(allowed) == norm:
            return allowed
    return text


def _available_issue_years(tracker_type=None):
    q = "SELECT DISTINCT strftime('%Y', date_reported) AS y FROM issues WHERE date_reported<>''"
    args = []
    if tracker_type in TRACKER_TYPES:
        q += " AND tracker_type=?"
        args.append(tracker_type)
    q += " ORDER BY y DESC"
    with _db() as c:
        years = [r[0] for r in c.execute(q, args).fetchall() if r and r[0]]
    if not years:
        years = [str(datetime.date.today().year)]
    return years


def _bulk_import_template_path():
    return os.path.join(_HERE, f"{BULK_IMPORT_TEMPLATE_PREFIX}.xlsx")


def create_bulk_import_template(filepath):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bulk Import"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(BULK_IMPORT_HEADERS))}1"

    header_fill = PatternFill("solid", fgColor="1B5DA8")
    header_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_idx, header in enumerate(BULK_IMPORT_HEADERS, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        ws.column_dimensions[get_column_letter(col_idx)].width = {
            "Date Reported": 14,
            "System Number": 24,
            "Product Family": 16,
            "Issue Type": 20,
            "Issue Description": 55,
            "SPS Number": 14,
            "NCR Number": 14,
            "Status": 14,
            "Solution": 55,
            "Solution Date": 14,
            "CRF": 12,
            "ESW": 12,
            "SCV": 12,
            "Remarks": 35,
            "Tracker Type": 16,
        }.get(header, 18)

    ws.row_dimensions[1].height = 24

    dv_family = DataValidation(type="list", formula1=f'"{",".join(FAMILIES)}"', allow_blank=True)
    dv_issue = DataValidation(type="list", formula1=f'"{",".join(ISSUE_TYPES)}"', allow_blank=True)
    dv_status = DataValidation(type="list", formula1='"Open,Clarification,Closed"', allow_blank=True)
    dv_tracker = DataValidation(type="list", formula1=f'"{",".join(TRACKER_TYPES)}"', allow_blank=True)
    ws.add_data_validation(dv_family)
    ws.add_data_validation(dv_issue)
    ws.add_data_validation(dv_status)
    ws.add_data_validation(dv_tracker)
    dv_family.add("C2:C5000")
    dv_issue.add("D2:D5000")
    dv_status.add("H2:H5000")
    dv_tracker.add("O2:O5000")

    thin_wrap = Alignment(horizontal="left", vertical="top", wrap_text=True)
    date_fmt = "yyyy-mm-dd"
    for row_idx in range(2, 5001):
        ws.cell(row_idx, 1).number_format = date_fmt
        ws.cell(row_idx, 5).alignment = thin_wrap
        ws.cell(row_idx, 9).alignment = thin_wrap
        ws.cell(row_idx, 10).number_format = date_fmt
        ws.cell(row_idx, 14).alignment = thin_wrap

    center_cols = [2, 3, 4, 6, 7, 8, 11, 12, 13, 15]
    for row_idx in range(2, 5001):
        for col_idx in center_cols:
            ws.cell(row_idx, col_idx).alignment = Alignment(horizontal="center", vertical="center")

    tips = wb.create_sheet("Instructions")
    tips.column_dimensions["A"].width = 92
    for idx, text in enumerate(
        [
            "Fill one issue per row on the Bulk Import sheet.",
            "Leave any field blank if you do not want to populate it.",
            "Status defaults to Open when left blank.",
            "Tracker Type defaults to the active workspace when left blank.",
            "Date Reported and Solution Date accept Excel dates or ISO dates like 2026-07-10.",
            "Issue Description, Solution, and Remarks wrap text automatically.",
        ],
        1,
    ):
        tips.cell(idx, 1, text)

    wb.save(filepath)


@admin_write
def import_bulk_issues(filepath, default_tracker_type="Engineering"):
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = None
    header_map = {}
    required_keys = [_normalize_key(h) for h in [
        "Date Reported",
        "System Number",
        "Product Family",
        "Issue Type",
        "Issue Description",
        "SPS Number",
    ]]
    for candidate in wb.worksheets:
        for row in candidate.iter_rows(min_row=1, max_row=min(10, candidate.max_row), values_only=True):
            if not row:
                continue
            candidate_map = {_normalize_key(v): idx for idx, v in enumerate(row) if _normalize_key(v)}
            if candidate_map and all(key in candidate_map for key in required_keys):
                ws = candidate
                header_map = candidate_map
                break
        if ws is not None:
            break

    if ws is None or not header_map:
        raise ValueError("Could not find a header row in the workbook.")

    imported = 0
    skipped = []
    inserts = []
    for excel_row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not row or all(cell is None or _clean_text(cell) == "" for cell in row):
            continue

        def cell(name):
            idx = header_map.get(_normalize_key(name))
            if idx is None or idx >= len(row):
                return None
            return row[idx]

        d = _coerce_date_to_iso(cell("Date Reported"))
        sys_num = _clean_text(cell("System Number"))
        family = _resolve_choice(cell("Product Family"), FAMILIES)
        issue_type = _resolve_choice(cell("Issue Type"), ISSUE_TYPES)
        issue_desc = _clean_text(cell("Issue Description"))
        sps = _clean_text(cell("SPS Number"))
        ncr = _clean_text(cell("NCR Number"))
        status = _resolve_choice(cell("Status"), ["Open", "Clarification", "Closed"]) or "Open"
        solution = _clean_text(cell("Solution"))
        solution_date = _coerce_date_to_iso(cell("Solution Date"))
        crf = _clean_text(cell("CRF"))
        esw = _clean_text(cell("ESW"))
        scv = _clean_text(cell("SCV"))
        remarks = _clean_text(cell("Remarks"))
        tracker_type = _resolve_choice(cell("Tracker Type"), TRACKER_TYPES) or default_tracker_type

        inserts.append((d, sys_num, family, issue_type, issue_desc, sps, ncr, status, solution, solution_date, crf, esw, scv, remarks, tracker_type))

    if not inserts:
        return 0, skipped

    with _db() as c:
        require_admin()
        c.executemany(
            """
            INSERT INTO issues
            (date_reported, system_number, product_family, issue_type,
             issue_desc, sps_number, ncr_number, status,
             solution, solution_date, crf, esw, scv, remarks, tracker_type)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            inserts,
        )
        imported = len(inserts)

    return imported, skipped


def fetch_trend_data(tracker_scope="All", year_scope="All", month_scope="All", dimension="issue_type"):
    group_col = "issue_type" if dimension == "issue_type" else "product_family"
    params = []
    base_where = ["date_reported<>''"]
    if tracker_scope in TRACKER_TYPES:
        base_where.append("tracker_type=?")
        params.append(tracker_scope)

    if year_scope != "All":
        base_where.append("strftime('%Y', date_reported)=?")
        params.append(year_scope)

    if month_scope != "All":
        month_idx = datetime.datetime.strptime(month_scope, "%B").month
        base_where.append("CAST(strftime('%m', date_reported) AS INTEGER)=?")
        params.append(month_idx)

    where_sql = " AND ".join(base_where)
    with _db() as c:
        q = f"""
            SELECT CAST(strftime('%m', date_reported) AS INTEGER) AS month_idx,
                   {group_col} AS bucket,
                   COUNT(*) AS cnt
            FROM issues
            WHERE {where_sql}
            GROUP BY month_idx, bucket
        """
        rows = c.execute(q, params).fetchall()

    months = {i: defaultdict(int) for i in range(1, 13)}
    totals_by_bucket = defaultdict(int)
    if month_scope != "All":
        month_counts = defaultdict(int)
        for month_idx, bucket, cnt in rows:
            bucket = bucket or "Unspecified"
            month_counts[bucket] += cnt
            totals_by_bucket[bucket] += cnt
        return {
            "mode": "month",
            "dimension": dimension,
            "tracker_scope": tracker_scope,
            "year_scope": year_scope,
            "month_scope": month_scope,
            "buckets": month_counts,
            "totals": dict(totals_by_bucket),
        }

    for month_idx, bucket, cnt in rows:
        bucket = bucket or "Unspecified"
        months[int(month_idx or 0)][bucket] += cnt
        totals_by_bucket[bucket] += cnt

    return {
        "mode": "year",
        "dimension": dimension,
        "tracker_scope": tracker_scope,
        "year_scope": year_scope,
        "month_scope": month_scope,
        "months": {m: dict(months[m]) for m in range(1, 13)},
        "totals": dict(totals_by_bucket),
    }


def init_db():
    with _db() as c:
        c.execute(
            """
            CREATE TABLE IF NOT EXISTS issues (
                id             INTEGER PRIMARY KEY AUTOINCREMENT,
                date_reported  TEXT DEFAULT '',
                system_number  TEXT DEFAULT '',
                product_family TEXT DEFAULT '',
                issue_type     TEXT DEFAULT '',
                issue_desc     TEXT DEFAULT '',
                sps_number     TEXT DEFAULT '',
                ncr_number     TEXT DEFAULT '',
                status         TEXT DEFAULT 'Open',
                solution       TEXT DEFAULT '',
                solution_date  TEXT DEFAULT '',
                crf            TEXT DEFAULT '',
                esw            TEXT DEFAULT '',
                scv            TEXT DEFAULT '',
                remarks        TEXT DEFAULT '',
                tracker_type   TEXT DEFAULT 'Engineering',
                created_at     TEXT DEFAULT (datetime('now','localtime'))
            )
            """
        )
        existing = {r[1] for r in c.execute("PRAGMA table_info(issues)")}
        for col, defn in [
            ("ncr_number", "TEXT DEFAULT ''"),
            ("solution", "TEXT DEFAULT ''"),
            ("solution_date", "TEXT DEFAULT ''"),
            ("crf", "TEXT DEFAULT ''"),
            ("esw", "TEXT DEFAULT ''"),
            ("scv", "TEXT DEFAULT ''"),
            ("remarks", "TEXT DEFAULT ''"),
            ("tracker_type", "TEXT DEFAULT 'Engineering'"),
        ]:
            if col not in existing:
                c.execute(f"ALTER TABLE issues ADD COLUMN {col} {defn}")
        c.execute("CREATE INDEX IF NOT EXISTS idx_tracker_type ON issues(tracker_type)")


def fetch_issues(
    status_f="All",
    family_f="All",
    itype_f="All",
    month_f="All",
    year_f="All",
    tracker_type="Engineering",
):
    q = """
        SELECT id, date_reported, system_number, product_family, issue_type,
               issue_desc, sps_number, ncr_number, status,
               solution, solution_date, crf, esw, scv, remarks, tracker_type, created_at
        FROM issues WHERE 1=1
    """
    args = []
    if status_f != "All":
        q += " AND status=?"
        args.append(status_f)
    if family_f != "All":
        q += " AND product_family=?"
        args.append(family_f)
    if itype_f != "All":
        q += " AND issue_type=?"
        args.append(itype_f)
    if month_f != "All":
        q += " AND CAST(strftime('%m', date_reported) AS INTEGER)=?"
        args.append(datetime.datetime.strptime(month_f, "%B").month)
    if year_f != "All":
        q += " AND strftime('%Y', date_reported)=?"
        args.append(year_f)
    q += " AND tracker_type=?"
    args.append(tracker_type)
    q += " ORDER BY date_reported DESC, id DESC"
    with _db() as c:
        c.row_factory = _row_factory
        return c.execute(q, args).fetchall()


def fetch_by_id(db_id):
    with _db() as c:
        c.row_factory = _row_factory
        return c.execute("SELECT * FROM issues WHERE id=?", (db_id,)).fetchone()


@admin_write
def insert_issue(date_reported, system_number, product_family, issue_type, issue_desc, sps_number, ncr_number, tracker_type="Engineering"):
    with _db() as c:
        require_admin()
        cur = c.execute(
            """
            INSERT INTO issues
            (date_reported, system_number, product_family, issue_type,
             issue_desc, sps_number, ncr_number, tracker_type)
            VALUES (?,?,?,?,?,?,?,?)
            """,
            (date_reported, system_number, product_family, issue_type, issue_desc, sps_number, ncr_number, tracker_type),
        )
        return cur.lastrowid


@admin_write
def update_issue(
    db_id,
    date_reported,
    system_number,
    product_family,
    issue_type,
    issue_desc,
    sps_number,
    ncr_number,
    status,
    solution,
    solution_date,
    crf,
    esw,
    scv,
    remarks,
    tracker_type,
):
    with _db() as c:
        require_admin()
        c.execute(
            """
            UPDATE issues SET
                date_reported=?, system_number=?, product_family=?, issue_type=?,
                issue_desc=?, sps_number=?, ncr_number=?, status=?,
                solution=?, solution_date=?, crf=?, esw=?, scv=?, remarks=?, tracker_type=?
            WHERE id=?
            """,
            (
                date_reported,
                system_number,
                product_family,
                issue_type,
                issue_desc,
                sps_number,
                ncr_number,
                status,
                solution,
                solution_date,
                crf,
                esw,
                scv,
                remarks,
                tracker_type,
                db_id,
            ),
        )


@admin_write
def delete_by_ids(ids):
    with _db() as c:
        require_admin()
        c.executemany("DELETE FROM issues WHERE id=?", [(i,) for i in ids])


def get_counts(tracker_type="Engineering"):
    with _db() as c:
        total = c.execute("SELECT COUNT(*) FROM issues WHERE tracker_type=?", (tracker_type,)).fetchone()[0]
        open_ = c.execute("SELECT COUNT(*) FROM issues WHERE status='Open' AND tracker_type=?", (tracker_type,)).fetchone()[0]
        closed = c.execute("SELECT COUNT(*) FROM issues WHERE status='Closed' AND tracker_type=?", (tracker_type,)).fetchone()[0]
        clarif = c.execute("SELECT COUNT(*) FROM issues WHERE status='Clarification' AND tracker_type=?", (tracker_type,)).fetchone()[0]
    return total, open_, closed, clarif


def _fmt_date(d):
    try:
        return datetime.datetime.strptime(d, "%Y-%m-%d").strftime("%d %b %Y")
    except Exception:
        return d or ""


def _xl_border():
    s = Side(style="thin", color="B0C8E0")
    return Border(left=s, right=s, top=s, bottom=s)


def _auto_row_height(text, col_width_chars, base_pt=13, min_pt=18, padding=4):
    if not text:
        return min_pt
    lines = sum(max(1, -(-len(p) // max(1, col_width_chars))) for p in str(text).splitlines())
    return max(min_pt, lines * base_pt + padding)


def _fetch_sps_trend(start, through):
    # The trend covers all statuses and both trackers independently of the issue log filters.
    with _db() as conn:
        rows = conn.execute("""
            SELECT tracker_type, strftime('%Y-%m', date_reported),
                   COALESCE(NULLIF(TRIM(product_family), ''), 'Unspecified'),
                   COALESCE(NULLIF(TRIM(issue_type), ''), 'Unspecified'),
                   COUNT(DISTINCT TRIM(sps_number))
            FROM issues
            WHERE date(date_reported) BETWEEN ? AND ?
                  AND tracker_type IN (?, ?) AND TRIM(sps_number) <> ''
            GROUP BY 1, 2, 3, 4
        """, (start.isoformat(), through.isoformat(), *TRACKER_TYPES)).fetchall()
    counts = {tracker: {} for tracker in TRACKER_TYPES}
    for tracker, month, family, issue_type, count in rows:
        counts[tracker][month, family, issue_type] = count
    return counts


def _recent_sps_months(today):
    current_month = today.replace(day=1)
    previous_month = (current_month - datetime.timedelta(days=1)).replace(day=1)
    first_month = (previous_month - datetime.timedelta(days=1)).replace(day=1)
    return [first_month, previous_month, current_month]


def seed_sample_issues():
    months = _recent_sps_months(datetime.date.today())
    samples = [
        (0, "DDP", "BOM Error", "Closed", "Engineering"),
        (0, "DDP", "Document Error", "Open", "Engineering"),
        (1, "EPI", "Design Error", "Clarification", "Engineering"),
        (1, "EPI", "Document Discrepancy", "Closed", "Engineering"),
        (2, "ETCH", "Missing Document", "Closed", "Engineering"),
        (2, "FEP", "BOM Error", "Open", "Engineering"),
        (0, "FEP", "Request for Deviation", "Closed", "Material"),
        (1, "DDP", "Request for Deviation", "Open", "Material"),
        (2, "MDP", "Others", "Clarification", "Material"),
    ]
    with _db() as conn:
        conn.executemany("""
            INSERT INTO issues (date_reported, system_number, product_family, issue_type, issue_desc,
                                sps_number, status, tracker_type)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, [(months[month].isoformat(), f"SAMPLE-{i:02}", family, category, "Sample issue",
               f"SAMPLE-SPS-{i:02}", status, tracker)
              for i, (month, family, category, status, tracker) in enumerate(samples, 1)])


def export_excel(engineering_rows, material_rows, filepath, customer_mode=False, export_scope="Both",
                 include_sps_trend=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Production Issues"

    if customer_mode:
        headers = ["Date Reported", "System Number", "Product Family", "Issue Type", "Issue Description", "SPS Number", "Remarks"]
        col_widths = [14, 22, 14, 18, 60, 13, 35]
        left_cols = {4, 6}
    else:
        headers = [
            "Date Reported",
            "System Number",
            "Product Family",
            "Issue Type",
            "Issue Description",
            "SPS Number",
            "NCR Number",
            "Status",
            "Solution",
            "Solution Date",
            "CRF",
            "ESW",
            "SCV",
            "Remarks",
        ]
        col_widths = [14, 22, 14, 18, 55, 13, 13, 10, 45, 14, 12, 12, 12, 35]
        left_cols = {4, 8, 13}

    hdr_fill = PatternFill("solid", fgColor="1B5DA8")
    hdr_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    title_font = Font(name="Calibri", bold=True, color="FFFFFF", size=16)
    ctr = Alignment(horizontal="center", vertical="top", wrap_text=True)
    lft = Alignment(horizontal="left", vertical="top", wrap_text=True)
    title_align = Alignment(horizontal="center", vertical="center")

    current_row = 1

    def write_block(rows, title, start_row):
        if not rows:
            return start_row

        ws.merge_cells(f"A{start_row}:{get_column_letter(len(headers))}{start_row}")
        cell = ws.cell(row=start_row, column=1, value=title)
        cell.font = title_font
        cell.fill = PatternFill("solid", fgColor="007EA5")
        cell.alignment = title_align

        start_row += 1
        for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
            cell = ws.cell(row=start_row, column=ci, value=h)
            cell.font = hdr_font
            cell.fill = hdr_fill
            cell.alignment = ctr
            cell.border = _xl_border()
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.row_dimensions[start_row].height = 26
        start_row += 1

        open_fill = PatternFill("solid", fgColor="FDEDEC")
        closed_fill = PatternFill("solid", fgColor="EAFAF1")
        alt_fill = PatternFill("solid", fgColor="EBF4FF")

        for row in rows:
            fill = open_fill if row["status"] == "Open" else closed_fill if row["status"] == "Closed" else alt_fill
            values = (
                [_fmt_date(row["date_reported"]), row["system_number"], row["product_family"], row["issue_type"], row["issue_desc"], row["sps_number"], row["remarks"]]
                if customer_mode
                else [
                    _fmt_date(row["date_reported"]),
                    row["system_number"],
                    row["product_family"],
                    row["issue_type"],
                    row["issue_desc"],
                    row["sps_number"],
                    row["ncr_number"],
                    row["status"],
                    row["solution"],
                    _fmt_date(row["solution_date"]),
                    row["crf"],
                    row["esw"],
                    row["scv"],
                    row["remarks"],
                ]
            )
            row_h = max((_auto_row_height(val, cw) for ci0, (val, cw) in enumerate(zip(values, col_widths)) if ci0 in left_cols), default=18)
            ws.row_dimensions[start_row].height = row_h
            for ci, (val, cw) in enumerate(zip(values, col_widths), 1):
                cell = ws.cell(row=start_row, column=ci, value=val)
                cell.fill = fill
                cell.border = _xl_border()
                cell.font = Font(name="Calibri", size=10)
                cell.alignment = lft if (ci - 1) in left_cols else ctr
            start_row += 1
        return start_row

    if export_scope == "Engineering":
        current_row = write_block(engineering_rows, "ENGINEERING ISSUES LOG", current_row)
    elif export_scope == "Material":
        current_row = write_block(material_rows, "MATERIAL ISSUES LOG", current_row)
    else:
        current_row = write_block(engineering_rows, "ENGINEERING ISSUES LOG", current_row)
        current_row += 2
        current_row = write_block(material_rows, "MATERIAL ISSUES LOG", current_row)

    if customer_mode and include_sps_trend:
        today = datetime.date.today()
        months = _recent_sps_months(today)
        counts = _fetch_sps_trend(months[0], today)
        add_sps_dashboard(wb, months, today, counts, FAMILIES, ISSUE_TYPES)
    wb.save(filepath)


def _fmt_display_date(value):
    if not value:
        return ""
    try:
        return datetime.datetime.strptime(value, "%Y-%m-%d").strftime("%d %b %Y")
    except Exception:
        return value


def _parse_iso_date(value):
    if not value:
        return None
    try:
        return datetime.datetime.strptime(value, "%Y-%m-%d").date()
    except Exception:
        return None
