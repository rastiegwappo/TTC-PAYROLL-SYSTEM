from __future__ import annotations

from datetime import date, datetime, timedelta
from decimal import Decimal
from functools import wraps
from threading import Lock
import csv
import os
import sqlite3
from io import BytesIO, StringIO

from flask import Flask, flash, make_response, redirect, render_template, request, session, url_for
from openpyxl import Workbook
from werkzeug.security import check_password_hash, generate_password_hash


app = Flask(__name__, instance_relative_config=True)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "ttc-payroll-secret-key")


@app.after_request
def set_no_cache_headers(response):
    """Prevent back-button access to cached authenticated pages after logout."""
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response.headers["Pragma"] = "no-cache"
    response.headers["Expires"] = "0"
    return response


def default_db_path() -> str:
    """
    PythonAnywhere-friendly default:
    - uses $DB_PATH if provided
    - else stores SQLite DB in Flask instance folder (writable)
    """
    env = os.getenv("DB_PATH")
    if env:
        return env
    os.makedirs(app.instance_path, exist_ok=True)
    return os.path.join(app.instance_path, "payroll_system.db")


# SQLite database path
DB_PATH = default_db_path()

PAYROLL_CYCLE_DAYS = 15
CATEGORIES = ["PM Shift", "Special Shift", "Trainer and Leaders"]
DEFAULT_ADMIN_USERNAME = "admin"
DEFAULT_ADMIN_PASSWORD = "p@ssw0rd"
SYSTEM_ADMIN_ACCOUNTS = [
    ("admin", DEFAULT_ADMIN_PASSWORD),
    ("gm", "p@ssw0rd"),
    ("accounting", "p@ssw0rd"),
]
CATEGORY_TO_SLUG = {
    "PM Shift": "pm-shift",
    "Special Shift": "special-shift",
    "Trainer and Leaders": "trainer-and-leaders",
}
CATEGORY_FROM_SLUG = {v: k for k, v in CATEGORY_TO_SLUG.items()}
CATEGORY_TYPE_MAP = {
    "PM Shift": 1,
    "Special Shift": 2,
    "Trainer and Leaders": 3,
}
DEDUCTION_FIELDS = [
    "bc_penalties",
    "qc",
    "loan",
    "canteen",
    "ttc_savings",
    "ca",
    "avon_pc",
    "others",
]
ROLE_TO_SHIFT = {
    "PM Shift": "PM Shift",
    "Special Shift": "Special Shift",
    "Trainer and Leaders": "Trainer and Leaders",
}
SCHEMA_LOCK = Lock()
SCHEMA_READY = False


def chunk_list(items: list, size: int):
    if size <= 0:
        return [items]
    return [items[i : i + size] for i in range(0, len(items), size)]


def parse_date(value: str | None):
    if not value:
        return None
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError:
        return None


def csv_response(filename: str, headers: list[str], rows: list[list]):
    output = StringIO()
    writer = csv.writer(output)
    writer.writerow(headers)
    writer.writerows(rows)
    response = make_response(output.getvalue())
    response.headers["Content-Type"] = "text/csv"
    response.headers["Content-Disposition"] = f'attachment; filename="{filename}"'
    return response


def excel_response(filename: str, sheet_title: str, headers: list[str], rows: list[list]):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31] if sheet_title else "Sheet1"
    ws.append(headers)
    for row in rows:
        ws.append(list(row))
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    response = make_response(bio.getvalue())
    response.headers["Content-Type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    response.headers["Content-Disposition"] = f'attachment; filename="{filename}"'
    return response


def dict_factory(cursor, row):
    """Convert SQLite rows to dictionaries."""
    d = {}
    for idx, col in enumerate(cursor.description):
        d[col[0]] = row[idx]
    return d


def get_db():
    """Get SQLite database connection."""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = dict_factory
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA synchronous = NORMAL")
    conn.execute("PRAGMA temp_store = MEMORY")
    conn.execute("PRAGMA cache_size = -8000")
    return conn


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if "admin_id" not in session:
            return redirect(url_for("login"))
        return view(*args, **kwargs)

    return wrapped


def decimal_or_zero(value: str) -> Decimal:
    try:
        return Decimal(value or "0")
    except Exception:
        return Decimal("0")


def verify_password(stored_password: str, provided_password: str) -> bool:
    # Support both hashed and legacy plain-text passwords.
    if stored_password == provided_password:
        return True
    try:
        return check_password_hash(stored_password, provided_password)
    except ValueError:
        return False


def table_exists(cur, table_name: str) -> bool:
    cur.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name=?",
        (table_name,)
    )
    return cur.fetchone() is not None


def column_exists(cur, table_name: str, column_name: str) -> bool:
    cur.execute(f"PRAGMA table_info({table_name})")
    columns = cur.fetchall()
    return any(col["name"] == column_name for col in columns)


def ensure_column(cur, table_name: str, column_name: str, column_ddl: str):
    if not column_exists(cur, table_name, column_name):
        cur.execute(f"ALTER TABLE {table_name} ADD COLUMN {column_name} {column_ddl}")


def get_type_id_for_category(category: str) -> int:
    return CATEGORY_TYPE_MAP.get(category, 1)


def shift_from_role(role: str) -> str:
    return ROLE_TO_SHIFT.get(role, "PM Shift")


def make_event_message(title: str, message: str, meta: str = "") -> str:
    safe_title = (title or "").replace("|", "/")
    safe_message = (message or "").replace("|", "/")
    safe_meta = (meta or "").replace("|", "/")
    return f"EVENT|{safe_title}|{safe_message}|{safe_meta}"


def payslip_period_dates(cycle: dict):
    """Dates shown on payslips: admin override on the cycle, else payroll cycle range."""
    start = cycle.get("payslip_cutoff_start") or cycle.get("cycle_start")
    end = cycle.get("payslip_cutoff_end") or cycle.get("cycle_end")
    if start is None or end is None:
        raise ValueError("cycle row is missing cycle_start / cycle_end (or payslip cutoff dates)")
    
    # Convert string dates to datetime objects if necessary
    if isinstance(start, str):
        start = datetime.strptime(start, "%Y-%m-%d").date()
    if isinstance(end, str):
        end = datetime.strptime(end, "%Y-%m-%d").date()
    
    return start, end


def effective_payroll_cut_off_date(cycle: dict):
    """End date stored on payroll rows; matches payslip period end."""
    return payslip_period_dates(cycle)[1]

def convert_datetime_fields(records):
    """Convert string datetime fields to datetime objects for template rendering."""
    if not records:
        return records
    
    if not isinstance(records, list):
        records = [records]
    
    converted = []
    for record in records:
        if isinstance(record, dict):
            rec = dict(record)
            # Convert datetime string fields
            for field in ['created_at', 'cycle_start', 'cycle_end', 'cut_off_date']:
                if field in rec and isinstance(rec[field], str) and rec[field]:
                    try:
                        rec[field] = datetime.strptime(rec[field], "%Y-%m-%d").date()
                    except (ValueError, TypeError):
                        try:
                            # Try datetime format with time
                            rec[field] = datetime.fromisoformat(rec[field].replace('Z', '+00:00'))
                        except (ValueError, TypeError):
                            pass
            converted.append(rec)
        else:
            converted.append(record)
    
    return converted[0] if len(converted) == 1 and not isinstance(records, list) else converted


def insert_payroll_row(cur, teacher_id: int, cycle_id: int, cut_off_date, category: str):
    if column_exists(cur, "payrolls", "type_id"):
        cur.execute(
            """
            INSERT INTO payrolls (teacher_id, cycle_id, cut_off_date, type_id)
            VALUES (?, ?, ?, ?)
            """,
            (teacher_id, cycle_id, cut_off_date, get_type_id_for_category(category)),
        )
        return cur.lastrowid
    else:
        cur.execute(
            """
            INSERT INTO payrolls (teacher_id, cycle_id, cut_off_date)
            VALUES (?, ?, ?)
            """,
            (teacher_id, cycle_id, cut_off_date),
        )
        return cur.lastrowid


def resolve_payroll_id(cur, teacher_id: int | None = None, cycle_id: int | None = None, payroll_id: int | None = None):
    if payroll_id:
        return payroll_id
    if teacher_id and cycle_id:
        cur.execute(
            """
            SELECT payroll_id
            FROM payrolls
            WHERE teacher_id = ? AND cycle_id = ?
            ORDER BY payroll_id DESC
            LIMIT 1
            """,
            (teacher_id, cycle_id),
        )
        row = cur.fetchone()
        return row["payroll_id"] if row else None
    return None


def insert_history_row(
    cur,
    action: str,
    teacher_id: int | None = None,
    cycle_id: int | None = None,
    category: str | None = None,
    payroll_id: int | None = None,
):
    has_payroll_id = column_exists(cur, "payroll_history", "payroll_id")
    has_teacher_id = column_exists(cur, "payroll_history", "teacher_id")
    has_cycle_id = column_exists(cur, "payroll_history", "cycle_id")
    has_category = column_exists(cur, "payroll_history", "category")
    has_teacher_name = column_exists(cur, "payroll_history", "teacher_name")

    resolved_payroll_id = resolve_payroll_id(cur, teacher_id, cycle_id, payroll_id)

    cols = []
    vals = []
    params = []

    if has_payroll_id and resolved_payroll_id is not None:
        cols.append("payroll_id")
        vals.append("?")
        params.append(resolved_payroll_id)
    if has_teacher_id and teacher_id is not None:
        cols.append("teacher_id")
        vals.append("?")
        params.append(teacher_id)
    if has_teacher_name and teacher_id is not None:
        cur.execute("SELECT first_name, last_name FROM teachers WHERE teacher_id = ?", (teacher_id,))
        row = cur.fetchone()
        if row:
            teacher_name = f"{row['first_name']} {row['last_name']}"
            cols.append("teacher_name")
            vals.append("?")
            params.append(teacher_name)
    if has_cycle_id and cycle_id is not None:
        cols.append("cycle_id")
        vals.append("?")
        params.append(cycle_id)
    if has_category and category is not None:
        cols.append("category")
        vals.append("?")
        params.append(category)

    cols.append("action")
    vals.append("?")
    params.append(action)

    sql = f"INSERT INTO payroll_history ({', '.join(cols)}) VALUES ({', '.join(vals)})"
    cur.execute(sql, tuple(params))


def ensure_schema():
    with get_db() as conn:
        conn.execute("PRAGMA foreign_keys = ON")
        cur = conn.cursor()
        # Create admins table
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS admins (
                admin_id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password TEXT NOT NULL
            )
            """
        )
            
        # Create payroll_cycles table
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS payroll_cycles (
                cycle_id INTEGER PRIMARY KEY AUTOINCREMENT,
                cycle_start DATE NOT NULL,
                cycle_end DATE NOT NULL,
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
            
        if table_exists(cur, "payroll_cycles"):
            ensure_column(cur, "payroll_cycles", "payslip_cutoff_start", "DATE NULL")
            ensure_column(cur, "payroll_cycles", "payslip_cutoff_end", "DATE NULL")
            
        # Create teachers table
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS teachers (
                teacher_id INTEGER PRIMARY KEY AUTOINCREMENT,
                first_name TEXT NOT NULL,
                last_name TEXT NOT NULL,
                ttc_name TEXT NOT NULL DEFAULT '',
                position TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'Active',
                category TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
            
        # Create payrolls table
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS payrolls (
                payroll_id INTEGER PRIMARY KEY AUTOINCREMENT,
                teacher_id INTEGER,
                cycle_id INTEGER,
                cut_off_date DATE,
                num_book_class DECIMAL(10,2) DEFAULT 0,
                lock_system DECIMAL(10,2) DEFAULT 0,
                no_book_assured DECIMAL(10,2) DEFAULT 0,
                num_ot DECIMAL(10,2) DEFAULT 0,
                class_refund DECIMAL(10,2) DEFAULT 0,
                total_book_class DECIMAL(10,2) DEFAULT 0,
                rate DECIMAL(10,2) DEFAULT 0,
                incentives DECIMAL(10,2) DEFAULT 0,
                nd DECIMAL(10,2) DEFAULT 0,
                trainings DECIMAL(10,2) DEFAULT 0,
                duties DECIMAL(10,2) DEFAULT 0,
                total_earnings DECIMAL(12,2) DEFAULT 0,
                bc_penalties DECIMAL(10,2) DEFAULT 0,
                qc DECIMAL(10,2) DEFAULT 0,
                loan DECIMAL(10,2) DEFAULT 0,
                canteen DECIMAL(10,2) DEFAULT 0,
                ttc_savings DECIMAL(10,2) DEFAULT 0,
                ca DECIMAL(10,2) DEFAULT 0,
                avon_pc DECIMAL(10,2) DEFAULT 0,
                others DECIMAL(10,2) DEFAULT 0,
                total_deductions DECIMAL(12,2) DEFAULT 0,
                net_pay DECIMAL(12,2) DEFAULT 0,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(teacher_id, cycle_id),
                FOREIGN KEY (teacher_id) REFERENCES teachers(teacher_id) ON DELETE SET NULL,
                FOREIGN KEY (cycle_id) REFERENCES payroll_cycles(cycle_id) ON DELETE CASCADE
            )
            """
        )
            
        # Create payroll_history table
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS payroll_history (
                history_id INTEGER PRIMARY KEY AUTOINCREMENT,
                payroll_id INTEGER,
                teacher_id INTEGER,
                teacher_name TEXT,
                cycle_id INTEGER,
                category TEXT,
                action TEXT NOT NULL,
                action_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (payroll_id) REFERENCES payrolls(payroll_id) ON DELETE SET NULL
            )
            """
        )
            
        # Create payroll_snapshots table
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS payroll_snapshots (
                snapshot_id INTEGER PRIMARY KEY AUTOINCREMENT,
                teacher_id INTEGER,
                teacher_name TEXT,
                ttc_name TEXT,
                cycle_id INTEGER,
                category TEXT NOT NULL,
                cut_off_date DATE,
                bc_penalties DECIMAL(10,2) DEFAULT 0,
                qc DECIMAL(10,2) DEFAULT 0,
                loan DECIMAL(10,2) DEFAULT 0,
                canteen DECIMAL(10,2) DEFAULT 0,
                ttc_savings DECIMAL(10,2) DEFAULT 0,
                ca DECIMAL(10,2) DEFAULT 0,
                avon_pc DECIMAL(10,2) DEFAULT 0,
                others DECIMAL(10,2) DEFAULT 0,
                total_earnings DECIMAL(12,2) DEFAULT 0,
                total_deductions DECIMAL(12,2) DEFAULT 0,
                net_pay DECIMAL(12,2) DEFAULT 0,
                snapshot_note TEXT,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                reset_batch_id INTEGER
            )
            """
        )
            
        # Create payroll_reset_batches table
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS payroll_reset_batches (
                batch_id INTEGER PRIMARY KEY AUTOINCREMENT,
                cycle_id INTEGER NOT NULL,
                category TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                note TEXT
            )
            """
        )
            
        # Create indices for better query performance
        try:
            cur.execute("CREATE INDEX IF NOT EXISTS idx_teachers_category ON teachers(category)")
        except:
            pass
        try:
            cur.execute("CREATE INDEX IF NOT EXISTS idx_teachers_category_created ON teachers(category, created_at)")
        except:
            pass
        try:
            cur.execute("CREATE INDEX IF NOT EXISTS idx_payrolls_cycle ON payrolls(cycle_id)")
        except:
            pass
        try:
            cur.execute("CREATE INDEX IF NOT EXISTS idx_payrolls_teacher_cycle ON payrolls(teacher_id, cycle_id)")
        except:
            pass
        try:
            cur.execute("CREATE INDEX IF NOT EXISTS idx_payroll_history_category ON payroll_history(category)")
        except:
            pass
        try:
            cur.execute("CREATE INDEX IF NOT EXISTS idx_snapshot_category ON payroll_snapshots(category)")
        except:
            pass
        try:
            cur.execute("CREATE INDEX IF NOT EXISTS idx_snapshot_cycle ON payroll_snapshots(cycle_id)")
        except:
            pass
        try:
            cur.execute("CREATE INDEX IF NOT EXISTS idx_prb_category_time ON payroll_reset_batches(category, created_at)")
        except:
            pass
            
        # Handle legacy data migrations
        if table_exists(cur, "payroll_snapshots"):
            cur.execute("UPDATE payroll_snapshots SET category = ? WHERE category = ?", ("Trainer", "Trainers"))
            cur.execute("UPDATE payroll_snapshots SET category = ? WHERE category = ?", ("Leaders", "Trainer and Leader"))
            cur.execute("UPDATE payroll_snapshots SET category = ? WHERE category = ?", ("PM Shift", "Teacher"))
            ensure_column(cur, "payroll_snapshots", "reset_batch_id", "INTEGER NULL")
            ensure_column(cur, "payroll_snapshots", "bc_penalties", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payroll_snapshots", "qc", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payroll_snapshots", "loan", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payroll_snapshots", "canteen", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payroll_snapshots", "ttc_savings", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payroll_snapshots", "ca", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payroll_snapshots", "avon_pc", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payroll_snapshots", "others", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payroll_snapshots", "teacher_name", "TEXT NULL")
            ensure_column(cur, "payroll_snapshots", "ttc_name", "TEXT NULL")
            ensure_column(cur, "payroll_snapshots", "shift_info", "TEXT NULL")

            cur.execute("UPDATE payroll_snapshots SET category = ? WHERE category IS NULL OR category = ''", ("PM Shift",))

        if table_exists(cur, "teachers"):
            ensure_column(cur, "teachers", "ttc_name", "TEXT NOT NULL DEFAULT ''")
            ensure_column(cur, "teachers", "position", "TEXT NOT NULL DEFAULT 'Teacher'")
            ensure_column(cur, "teachers", "status", "TEXT NOT NULL DEFAULT 'Active'")
            ensure_column(cur, "teachers", "category", "TEXT NOT NULL DEFAULT 'PM Shift'")
            ensure_column(cur, "teachers", "shift_info", "TEXT NOT NULL DEFAULT 'PM Shift'")
            ensure_column(cur, "teachers", "created_at", "TIMESTAMP DEFAULT CURRENT_TIMESTAMP")
            cur.execute("UPDATE teachers SET category = ? WHERE category = ?", ("Trainer and Leaders", "Trainers"))
            cur.execute("UPDATE teachers SET category = ? WHERE category = ?", ("Trainer and Leaders", "Trainer and Leader"))
            cur.execute("UPDATE teachers SET category = ? WHERE category = ?", ("Trainer and Leaders", "Trainer"))
            cur.execute("UPDATE teachers SET category = ? WHERE category = ?", ("Trainer and Leaders", "Leaders"))
            cur.execute("UPDATE teachers SET category = ? WHERE category = ?", ("PM Shift", "Teacher"))
            cur.execute("UPDATE teachers SET category = ? WHERE category IS NULL OR category = ''", ("PM Shift",))
            cur.execute("UPDATE teachers SET status = ? WHERE status IS NULL OR status = ''", ("Active",))
            cur.execute("UPDATE teachers SET position = ? WHERE position IS NULL OR position = ''", ("Teacher",))
            cur.execute(
                """
                UPDATE teachers
                SET shift_info = CASE category
                    WHEN 'PM Shift' THEN 'PM Shift'
                    WHEN 'Special Shift' THEN 'Special Shift'
                    WHEN 'Trainer and Leaders' THEN 'Trainer and Leaders'
                    ELSE 'PM Shift'
                END
                """
            )
            cur.execute(
                "UPDATE teachers SET ttc_name = first_name || ' ' || last_name WHERE ttc_name IS NULL OR ttc_name = ''"
            )

        if table_exists(cur, "payrolls"):
            ensure_column(cur, "payrolls", "cycle_id", "INTEGER NULL")
            ensure_column(cur, "payrolls", "cut_off_date", "DATE NULL")
            ensure_column(cur, "payrolls", "num_book_class", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "lock_system", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "no_book_assured", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "num_ot", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "class_refund", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "total_book_class", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "rate", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "incentives", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "nd", "DECIMAL(10,2) DEFAULT 0")
            if column_exists(cur, "payrolls", "holidays"):
                cur.execute(
                    "UPDATE payrolls SET nd = COALESCE(nd, 0) + COALESCE(holidays, 0) WHERE COALESCE(holidays, 0) <> 0"
                )
            ensure_column(cur, "payrolls", "trainings", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "duties", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "total_earnings", "DECIMAL(12,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "bc_penalties", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "qc", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "loan", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "canteen", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "ttc_savings", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "ca", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "avon_pc", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "others", "DECIMAL(10,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "total_deductions", "DECIMAL(12,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "net_pay", "DECIMAL(12,2) DEFAULT 0")
            ensure_column(cur, "payrolls", "updated_at", "TIMESTAMP DEFAULT CURRENT_TIMESTAMP")
            if column_exists(cur, "payrolls", "type_id"):
                cur.execute(
                    """
                    UPDATE payrolls
                    SET type_id =
                        CASE (SELECT category FROM teachers WHERE teacher_id = payrolls.teacher_id)
                            WHEN 'PM Shift' THEN 1
                            WHEN 'Special Shift' THEN 2
                            WHEN 'Trainer and Leaders' THEN 3
                            ELSE 1
                        END
                    WHERE type_id IS NULL OR type_id = 0
                    """
                )

        if table_exists(cur, "payroll_history"):
            ensure_column(cur, "payroll_history", "action", "TEXT NOT NULL DEFAULT 'Updated'")
            ensure_column(cur, "payroll_history", "teacher_id", "INTEGER NULL")
            ensure_column(cur, "payroll_history", "cycle_id", "INTEGER NULL")
            ensure_column(cur, "payroll_history", "category", "TEXT NULL")
            ensure_column(cur, "payroll_history", "teacher_name", "TEXT NULL")
            cur.execute("UPDATE payroll_history SET category = ? WHERE category = ?", ("Trainer and Leaders", "Trainers"))
            cur.execute("UPDATE payroll_history SET category = ? WHERE category = ?", ("Trainer and Leaders", "Trainer and Leader"))
            cur.execute("UPDATE payroll_history SET category = ? WHERE category = ?", ("Trainer and Leaders", "Trainer"))
            cur.execute("UPDATE payroll_history SET category = ? WHERE category = ?", ("Trainer and Leaders", "Leaders"))
            cur.execute("UPDATE payroll_history SET category = ? WHERE category = ?", ("PM Shift", "Teacher"))

        # Ensure required admin accounts exist and keep credentials consistent.
        for username, password in SYSTEM_ADMIN_ACCOUNTS:
            cur.execute("SELECT admin_id FROM admins WHERE username = ?", (username,))
            admin = cur.fetchone()
            if not admin:
                cur.execute(
                    "INSERT INTO admins (username, password) VALUES (?, ?)",
                    (username, generate_password_hash(password)),
                )
            else:
                cur.execute(
                    "UPDATE admins SET password = ? WHERE admin_id = ?",
                    (generate_password_hash(password), admin["admin_id"]),
                )

        # Ensure active cycle exists
        cur.execute("SELECT * FROM payroll_cycles WHERE is_active = 1 ORDER BY cycle_id DESC LIMIT 1")
        cycle = cur.fetchone()
        if not cycle:
            start = date.today()
            end = start + timedelta(days=PAYROLL_CYCLE_DAYS - 1)
            cur.execute(
                "INSERT INTO payroll_cycles (cycle_start, cycle_end, is_active) VALUES (?, ?, 1)",
                (start, end),
            )
            cur.execute("SELECT * FROM payroll_cycles WHERE is_active = 1 ORDER BY cycle_id DESC LIMIT 1")
            cycle = cur.fetchone()
        elif cycle.get("cycle_end") is None:
            cur.execute(
                "SELECT * FROM payroll_cycles WHERE cycle_id = ? LIMIT 1",
                (cycle["cycle_id"],),
            )
            cycle = cur.fetchone()

        # Attach old payroll rows to the active cycle when missing.
        cur.execute(
            "UPDATE payrolls SET cycle_id = ?, cut_off_date = ? WHERE cycle_id IS NULL",
            (cycle["cycle_id"], effective_payroll_cut_off_date(cycle)),
        )
            
        conn.commit()


@app.before_request
def bootstrap():
    global SCHEMA_READY
    if SCHEMA_READY:
        return
    with SCHEMA_LOCK:
        if not SCHEMA_READY:
            ensure_schema()
            SCHEMA_READY = True


def get_active_cycle(cur):
    cur.execute("SELECT * FROM payroll_cycles WHERE is_active = 1 ORDER BY cycle_id DESC LIMIT 1")
    return cur.fetchone()


def render_category_dashboard(selected_category: str):
    if selected_category not in CATEGORIES:
        selected_category = "PM Shift"

    query = request.args.get("q", "").strip()
    with get_db() as conn:
        cur = conn.cursor()
        cycle = get_active_cycle(cur)
        if query:
            wildcard = f"%{query}%"
            cur.execute(
                """
                SELECT t.teacher_id, t.first_name, t.last_name, t.ttc_name, t.position, t.status, t.category, t.shift_info,
                       COALESCE(p.total_earnings, 0) AS gross_pay,
                       COALESCE(p.total_deductions, 0) AS deductions,
                       COALESCE(p.net_pay, 0) AS net_pay
                FROM teachers t
                LEFT JOIN payrolls p ON p.teacher_id = t.teacher_id AND p.cycle_id = ?
                WHERE t.category = ?
                  AND (
                      (t.first_name || ' ' || t.last_name) LIKE ?
                      OR t.ttc_name LIKE ?
                      OR t.position LIKE ?
                      OR t.status LIKE ?
                  )
                ORDER BY t.created_at ASC, t.teacher_id ASC
                """,
                (cycle["cycle_id"], selected_category, wildcard, wildcard, wildcard, wildcard),
            )
        else:
            cur.execute(
                """
                SELECT t.teacher_id, t.first_name, t.last_name, t.ttc_name, t.position, t.status, t.category, t.shift_info,
                       COALESCE(p.total_earnings, 0) AS gross_pay,
                       COALESCE(p.total_deductions, 0) AS deductions,
                       COALESCE(p.net_pay, 0) AS net_pay
                FROM teachers t
                LEFT JOIN payrolls p ON p.teacher_id = t.teacher_id AND p.cycle_id = ?
                WHERE t.category = ?
                ORDER BY t.created_at ASC, t.teacher_id ASC
                """,
                (cycle["cycle_id"], selected_category),
            )
        teachers = cur.fetchall()
        teacher_directory = teachers

        cur.execute(
            """
            SELECT
                COALESCE(SUM(p.bc_penalties), 0) AS bc_penalties,
                COALESCE(SUM(p.qc), 0) AS qc,
                COALESCE(SUM(p.loan), 0) AS loan,
                COALESCE(SUM(p.canteen), 0) AS canteen,
                COALESCE(SUM(p.ttc_savings), 0) AS ttc_savings,
                COALESCE(SUM(p.ca), 0) AS ca,
                COALESCE(SUM(p.avon_pc), 0) AS avon_pc,
                COALESCE(SUM(p.others), 0) AS others,
                COALESCE(SUM(p.total_deductions), 0) AS total_deductions,
                COALESCE(SUM(p.net_pay), 0) AS total_net_pay
            FROM payrolls p
            JOIN teachers t ON t.teacher_id = p.teacher_id
            WHERE p.cycle_id = ? AND t.category = ?
            """,
            (cycle["cycle_id"], selected_category),
        )
        totals = cur.fetchone()

    payslip_start, payslip_end = payslip_period_dates(cycle)

    return render_template(
        "dashboard.html",
        categories=CATEGORIES,
        category_to_slug=CATEGORY_TO_SLUG,
        selected_category=selected_category,
        teachers=teachers,
        totals=totals,
        cycle=cycle,
        payslip_start=payslip_start,
        payslip_end=payslip_end,
        teacher_directory=teacher_directory,
        query=query,
    )


def get_history_records(
    selected_category: str,
    query: str = "",
    start_date=None,
    end_date=None,
    period: str = "all",
    teacher_id: int | None = None,
):
    date_clause = ""
    params = [selected_category]
    teacher_clause = ""
    if teacher_id is not None:
        teacher_clause = " AND s.teacher_id = ? "
        params.append(teacher_id)
    if period == "day":
        date_clause = " AND DATE(s.created_at) = DATE('now') "
    elif period == "week":
        date_clause = " AND strftime('%Y-%W', s.created_at) = strftime('%Y-%W', 'now') "
    elif period == "month":
        date_clause = " AND strftime('%Y-%m', s.created_at) = strftime('%Y-%m', 'now') "
    elif period == "year":
        date_clause = " AND strftime('%Y', s.created_at) = strftime('%Y', 'now') "
    if start_date:
        date_clause += " AND DATE(s.created_at) >= ? "
        params.append(start_date)
    if end_date:
        date_clause += " AND DATE(s.created_at) <= ? "
        params.append(end_date)

    search_clause = ""
    if query:
        search_clause = " AND (COALESCE(s.teacher_name, (t.first_name || ' ' || t.last_name)) LIKE ? OR COALESCE(s.ttc_name, t.ttc_name) LIKE ? OR s.snapshot_note LIKE ?) "
        wildcard = f"%{query}%"
        params.extend([wildcard, wildcard, wildcard])

    with get_db() as conn:
        cur = conn.cursor()
        cur.execute(
            f"""
            SELECT s.snapshot_id, s.teacher_id, s.created_at, COALESCE(s.teacher_name, (t.first_name || ' ' || t.last_name)) AS teacher_name,
                   COALESCE(NULLIF(COALESCE(s.ttc_name, t.ttc_name), ''), COALESCE(s.teacher_name, (t.first_name || ' ' || t.last_name))) AS ttc_name,
                   s.category, s.cut_off_date,
                   s.bc_penalties, s.qc, s.loan, s.canteen, s.ttc_savings, s.ca, s.avon_pc, s.others,
                   s.total_earnings, s.total_deductions, s.net_pay,
                   c.cycle_start, c.cycle_end, s.snapshot_note
            FROM payroll_snapshots s
            LEFT JOIN teachers t ON t.teacher_id = s.teacher_id
            LEFT JOIN payroll_cycles c ON c.cycle_id = s.cycle_id
            WHERE s.category = ?
            {teacher_clause}
            {date_clause}
            {search_clause}
            ORDER BY s.created_at DESC
            """,
            tuple(params),
        )
        return cur.fetchall()


def get_deduction_aggregates(
    selected_category: str,
    query: str = "",
    start_date=None,
    end_date=None,
    period: str = "all",
    teacher_id: int | None = None,
):
    """Sum of each deduction column across filtered payroll_snapshots for the category."""
    date_clause = ""
    params = [selected_category]
    teacher_clause = ""
    if teacher_id is not None:
        teacher_clause = " AND s.teacher_id = ? "
        params.append(teacher_id)
    if period == "day":
        date_clause = " AND DATE(s.created_at) = DATE('now') "
    elif period == "week":
        date_clause = " AND strftime('%Y-%W', s.created_at) = strftime('%Y-%W', 'now') "
    elif period == "month":
        date_clause = " AND strftime('%Y-%m', s.created_at) = strftime('%Y-%m', 'now') "
    elif period == "year":
        date_clause = " AND strftime('%Y', s.created_at) = strftime('%Y', 'now') "
    if start_date:
        date_clause += " AND DATE(s.created_at) >= ? "
        params.append(start_date)
    if end_date:
        date_clause += " AND DATE(s.created_at) <= ? "
        params.append(end_date)

    search_clause = ""
    if query:
        search_clause = " AND (COALESCE(s.teacher_name, (t.first_name || ' ' || t.last_name)) LIKE ? OR COALESCE(s.ttc_name, t.ttc_name) LIKE ? OR s.snapshot_note LIKE ?) "
        wildcard = f"%{query}%"
        params.extend([wildcard, wildcard, wildcard])

    with get_db() as conn:
        cur = conn.cursor()
        cur.execute(
            f"""
            SELECT
                COALESCE(SUM(s.bc_penalties), 0) AS bc_penalties,
                COALESCE(SUM(s.qc), 0) AS qc,
                COALESCE(SUM(s.loan), 0) AS loan,
                COALESCE(SUM(s.canteen), 0) AS canteen,
                COALESCE(SUM(s.ttc_savings), 0) AS ttc_savings,
                COALESCE(SUM(s.ca), 0) AS ca,
                COALESCE(SUM(s.avon_pc), 0) AS avon_pc,
                COALESCE(SUM(s.others), 0) AS others,
                COALESCE(SUM(s.total_deductions), 0) AS total_deductions,
                COUNT(*) AS snapshot_count
            FROM payroll_snapshots s
            LEFT JOIN teachers t ON t.teacher_id = s.teacher_id
            WHERE s.category = ?
            {teacher_clause}
            {date_clause}
            {search_clause}
            """,
            tuple(params),
        )
        return cur.fetchone()


def get_deduction_batch_history(
    selected_category: str,
    query: str = "",
    start_date=None,
    end_date=None,
    period: str = "all",
):
    """One row per New Payroll reset (dated), with deduction totals for that reset only."""
    date_clause = ""
    params = [selected_category]
    if period == "day":
        date_clause = " AND DATE(b.created_at) = DATE('now') "
    elif period == "week":
        date_clause = " AND strftime('%Y-%W', b.created_at) = strftime('%Y-%W', 'now') "
    elif period == "month":
        date_clause = " AND strftime('%Y-%m', b.created_at) = strftime('%Y-%m', 'now') "
    elif period == "year":
        date_clause = " AND strftime('%Y', b.created_at) = strftime('%Y', 'now') "
    if start_date:
        date_clause += " AND DATE(b.created_at) >= ? "
        params.append(start_date)
    if end_date:
        date_clause += " AND DATE(b.created_at) <= ? "
        params.append(end_date)

    search_clause = ""
    if query:
        search_clause = " AND (COALESCE(s.teacher_name, (t.first_name || ' ' || t.last_name)) LIKE ? OR COALESCE(s.ttc_name, t.ttc_name) LIKE ? OR s.snapshot_note LIKE ?) "
        wildcard = f"%{query}%"
        params.extend([wildcard, wildcard, wildcard])

    with get_db() as conn:
        cur = conn.cursor()
        cur.execute(
            f"""
            SELECT
                b.batch_id,
                b.created_at,
                b.cycle_id,
                b.category,
                b.note,
                COALESCE(SUM(s.bc_penalties), 0) AS bc_penalties,
                COALESCE(SUM(s.qc), 0) AS qc,
                COALESCE(SUM(s.loan), 0) AS loan,
                COALESCE(SUM(s.canteen), 0) AS canteen,
                COALESCE(SUM(s.ttc_savings), 0) AS ttc_savings,
                COALESCE(SUM(s.ca), 0) AS ca,
                COALESCE(SUM(s.avon_pc), 0) AS avon_pc,
                COALESCE(SUM(s.others), 0) AS others,
                COALESCE(SUM(s.total_deductions), 0) AS total_deductions,
                COALESCE(SUM(s.net_pay), 0) AS total_net_pay,
                COUNT(s.snapshot_id) AS teacher_count
            FROM payroll_reset_batches b
            INNER JOIN payroll_snapshots s ON s.reset_batch_id = b.batch_id
            LEFT JOIN teachers t ON t.teacher_id = s.teacher_id
            WHERE b.category = ?
            {date_clause}
            {search_clause}
            GROUP BY b.batch_id
            ORDER BY b.created_at DESC
            """,
            tuple(params),
        )
        return cur.fetchall()


@app.route("/", methods=["GET", "POST"])
def login():
    if session.get("admin_id"):
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM admins WHERE username = ?", (username,))
            admin = cur.fetchone()
        if not admin or not verify_password(admin["password"], password):
            flash("Invalid username or password.", "danger")
            return render_template("login.html")
        session["admin_id"] = admin["admin_id"]
        session["username"] = admin["username"]
        return redirect(url_for("dashboard"))
    return render_template("login.html")


@app.route("/logout")
def logout():
    """No login_required so expired sessions can still clear client state."""
    session.clear()
    resp = redirect(url_for("login"))
    resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    resp.headers["Pragma"] = "no-cache"
    resp.headers["Expires"] = "0"
    return resp


@app.route("/dashboard")
@login_required
def dashboard():
    return redirect(url_for("dashboard_by_category", category_slug=CATEGORY_TO_SLUG["PM Shift"]))


@app.route("/dashboard/<category_slug>")
@login_required
def dashboard_by_category(category_slug: str):
    selected_category = CATEGORY_FROM_SLUG.get(category_slug, "PM Shift")
    return render_category_dashboard(selected_category)


@app.route("/teachers/add", methods=["POST"])
@login_required
def add_teacher():
    first_name = request.form.get("first_name", "").strip()
    last_name = request.form.get("last_name", "").strip()
    ttc_name = request.form.get("ttc_name", "").strip()
    position = request.form.get("position", "").strip()
    status = request.form.get("status", "Active")
    category = request.form.get("category", "PM Shift")
    shift_info = shift_from_role(category)
    if not ttc_name:
        ttc_name = f"{first_name} {last_name}".strip()

    if (
        not first_name
        or not last_name
        or not ttc_name
        or not position
        or category not in CATEGORIES
    ):
        flash("Please complete all teacher fields with valid values.", "danger")
        return redirect(url_for("dashboard_by_category", category_slug=CATEGORY_TO_SLUG.get(category, "pm-shift")))

    with get_db() as conn:
        cur = conn.cursor()
        cycle = get_active_cycle(cur)
        cur.execute(
            """
            INSERT INTO teachers (first_name, last_name, ttc_name, position, status, category, shift_info)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (first_name, last_name, ttc_name, position, status, category, shift_info),
        )
        teacher_id = cur.lastrowid
        payroll_id = insert_payroll_row(cur, teacher_id, cycle["cycle_id"], effective_payroll_cut_off_date(cycle), category)
        insert_history_row(
            cur,
            action="Teacher added to category",
            teacher_id=teacher_id,
            cycle_id=cycle["cycle_id"],
            category=category,
            payroll_id=payroll_id,
        )
    flash(
        make_event_message(
            "Teacher Added",
            f"{first_name} {last_name} was added to {category}.",
            f"Shift: {shift_info}",
        ),
        "success",
    )
    return redirect(url_for("dashboard_by_category", category_slug=CATEGORY_TO_SLUG.get(category, "pm-shift")))


@app.route("/teachers/<int:teacher_id>/delete", methods=["POST"])
@login_required
def delete_teacher(teacher_id: int):
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT category, first_name, last_name FROM teachers WHERE teacher_id = ?", (teacher_id,))
        teacher = cur.fetchone()
        if not teacher:
            flash("Teacher not found.", "danger")
            return redirect(url_for("dashboard"))
        category = teacher["category"] or "PM Shift"
        teacher_name = f"{teacher['first_name']} {teacher['last_name']}"
            
        # Preserve teacher name in history before deleting
        if column_exists(cur, "payroll_history", "teacher_name"):
            cur.execute(
                "UPDATE payroll_history SET teacher_name = ? WHERE teacher_id = ? AND (teacher_name IS NULL OR teacher_name = '')",
                (teacher_name, teacher_id)
            )
        if table_exists(cur, "payroll_snapshots") and column_exists(cur, "payroll_snapshots", "teacher_name"):
            cur.execute(
                "UPDATE payroll_snapshots SET teacher_name = ? WHERE teacher_id = ? AND (teacher_name IS NULL OR teacher_name = '')",
                (teacher_name, teacher_id),
            )
            
        # Set teacher_id to NULL in payroll_history to preserve history
        cur.execute("UPDATE payroll_history SET teacher_id = NULL WHERE teacher_id = ?", (teacher_id,))
        if table_exists(cur, "payroll_snapshots"):
            cur.execute("UPDATE payroll_snapshots SET teacher_id = NULL WHERE teacher_id = ?", (teacher_id,))
            
        # Note: payrolls teacher_id will be set to NULL by foreign key constraint
            
        cur.execute("DELETE FROM teachers WHERE teacher_id = ?", (teacher_id,))
        flash(
            make_event_message(
                "Teacher Deleted",
                f"{teacher_name} was removed from records.",
                f"Role: {category}",
            ),
            "success",
        )
    return redirect(url_for("dashboard_by_category", category_slug=CATEGORY_TO_SLUG.get(category, "pm-shift")))


@app.route("/teachers/<int:teacher_id>/edit", methods=["POST"])
@login_required
def edit_teacher(teacher_id: int):
    first_name = request.form.get("first_name", "").strip()
    last_name = request.form.get("last_name", "").strip()
    ttc_name = request.form.get("ttc_name", "").strip()
    position = request.form.get("position", "").strip()
    status = request.form.get("status", "Active")
    category = request.form.get("category", "PM Shift")
    shift_info = shift_from_role(category)
    if not ttc_name:
        ttc_name = f"{first_name} {last_name}".strip()

    if (
        not first_name
        or not last_name
        or not ttc_name
        or not position
        or category not in CATEGORIES
    ):
        flash("Please complete all teacher fields with valid values.", "danger")
        redir = request.form.get("redirect_category_slug", "").strip() or CATEGORY_TO_SLUG.get(category, "pm-shift")
        return redirect(url_for("dashboard_by_category", category_slug=redir))

    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT category FROM teachers WHERE teacher_id = ?", (teacher_id,))
        prev = cur.fetchone()
        if not prev:
            flash("Teacher not found.", "danger")
            return redirect(url_for("dashboard"))
        cur.execute(
            """
            UPDATE teachers
                SET first_name=?, last_name=?, ttc_name=?, position=?, status=?, category=?, shift_info=?
            WHERE teacher_id=?
            """,
                (first_name, last_name, ttc_name, position, status, category, shift_info, teacher_id),
        )
        if column_exists(cur, "payrolls", "type_id"):
            cur.execute(
                "UPDATE payrolls SET type_id = ? WHERE teacher_id = ?",
                (get_type_id_for_category(category), teacher_id),
            )
        cycle = get_active_cycle(cur)
        insert_history_row(
            cur,
            action="Teacher information updated",
            teacher_id=teacher_id,
            cycle_id=cycle["cycle_id"],
            category=category,
        )
    flash(
        make_event_message(
            "Teacher Updated",
            f"{first_name} {last_name} profile was updated.",
            f"Role: {category} | Shift: {shift_info}",
        ),
        "success",
    )
    redir = request.form.get("redirect_category_slug", "").strip() or CATEGORY_TO_SLUG.get(category, "pm-shift")
    return redirect(url_for("dashboard_by_category", category_slug=redir))


@app.route("/cycle/payslip-cutoff", methods=["POST"])
@login_required
def update_payslip_cutoff():
    redirect_slug = request.form.get("redirect_category_slug", "").strip() or CATEGORY_TO_SLUG["PM Shift"]

    if request.form.get("clear_payslip_cutoff"):
        with get_db() as conn:
            cur = conn.cursor()
            cycle = get_active_cycle(cur)
            if cycle:
                cur.execute(
                    """
                    UPDATE payroll_cycles
                    SET payslip_cutoff_start = NULL, payslip_cutoff_end = NULL
                    WHERE cycle_id = ?
                    """,
                    (cycle["cycle_id"],),
                )
        flash(
            make_event_message(
                "Cutoff Updated",
                "Custom payslip cutoff was cleared.",
                "Using payroll cycle dates",
            ),
            "success",
        )
        return redirect(url_for("dashboard_by_category", category_slug=redirect_slug))

    start_raw = request.form.get("payslip_cutoff_start", "").strip()
    end_raw = request.form.get("payslip_cutoff_end", "").strip()
    start = parse_date(start_raw) if start_raw else None
    end = parse_date(end_raw) if end_raw else None

    if not start or not end:
        flash("Enter both the cutoff start and end dates.", "warning")
        return redirect(request.referrer or url_for("dashboard"))
    if end < start:
        flash("Cutoff end date must be on or after the start date.", "danger")
        return redirect(request.referrer or url_for("dashboard"))

    with get_db() as conn:
        cur = conn.cursor()
        cycle = get_active_cycle(cur)
        if not cycle:
            flash("No active payroll cycle found.", "danger")
            return redirect(url_for("dashboard"))
        cur.execute(
            """
            UPDATE payroll_cycles
            SET payslip_cutoff_start = ?, payslip_cutoff_end = ?
            WHERE cycle_id = ?
            """,
            (start, end, cycle["cycle_id"]),
        )

    flash(
        make_event_message(
            "Cutoff Saved",
            "Payslip cutoff period was saved successfully.",
            f"{start} to {end}",
        ),
        "success",
    )
    return redirect(url_for("dashboard_by_category", category_slug=redirect_slug))


@app.route("/payroll/<int:teacher_id>", methods=["GET", "POST"])
@login_required
def payroll_form(teacher_id: int):
    with get_db() as conn:
        cur = conn.cursor()
        cycle = get_active_cycle(cur)
        cur.execute("SELECT * FROM teachers WHERE teacher_id = ?", (teacher_id,))
        teacher = cur.fetchone()
        if not teacher:
            flash("Teacher not found.", "danger")
            return redirect(url_for("dashboard_by_category", category_slug="pm-shift"))

        cur.execute(
            "SELECT * FROM payrolls WHERE teacher_id = ? AND cycle_id = ? ORDER BY payroll_id DESC LIMIT 1",
            (teacher_id, cycle["cycle_id"]),
        )
        payroll = cur.fetchone()
        if not payroll:
            insert_payroll_row(cur, teacher_id, cycle["cycle_id"], effective_payroll_cut_off_date(cycle), teacher["category"])
            cur.execute(
                "SELECT * FROM payrolls WHERE teacher_id = ? AND cycle_id = ? ORDER BY payroll_id DESC LIMIT 1",
                (teacher_id, cycle["cycle_id"]),
            )
            payroll = cur.fetchone()

        if request.method == "POST":
            earning_keys = [
                "num_book_class",
                "lock_system",
                "no_book_assured",
                "num_ot",
                "class_refund",
                "rate",
                "incentives",
                "nd",
                "trainings",
                "duties",
            ]
            deduction_keys = [
                "bc_penalties",
                "qc",
                "loan",
                "canteen",
                "ttc_savings",
                "ca",
                "avon_pc",
                "others",
            ]
            earnings_data = {k: decimal_or_zero(request.form.get(k, "0")) for k in earning_keys}
            deductions_data = {k: decimal_or_zero(request.form.get(k, "0")) for k in deduction_keys}

            total_book_class = (
                earnings_data["num_book_class"]
                + earnings_data["lock_system"]
                + earnings_data["no_book_assured"]
                + earnings_data["num_ot"]
                + earnings_data["class_refund"]
            )
            rate_and_incentives = (
                earnings_data["rate"]
                + earnings_data["incentives"]
            )
            total_earnings = (
                (total_book_class * rate_and_incentives)
                + earnings_data["nd"]
                + earnings_data["trainings"]
                + earnings_data["duties"]
            )
            total_deductions = sum(deductions_data.values(), Decimal("0"))
            net_pay = total_earnings - total_deductions

            # Convert Decimal to float for SQLite compatibility
            cur.execute(
                """
                UPDATE payrolls
                SET num_book_class=?, lock_system=?, no_book_assured=?, num_ot=?, class_refund=?,
                    total_book_class=?, rate=?, incentives=?, nd=?, trainings=?, duties=?, total_earnings=?,
                    bc_penalties=?, qc=?, loan=?, canteen=?, ttc_savings=?, ca=?, avon_pc=?, others=?,
                    total_deductions=?, net_pay=?, cut_off_date=?
                WHERE payroll_id=?
                """,
                (
                    float(earnings_data["num_book_class"]),
                    float(earnings_data["lock_system"]),
                    float(earnings_data["no_book_assured"]),
                    float(earnings_data["num_ot"]),
                    float(earnings_data["class_refund"]),
                    float(total_book_class),
                    float(earnings_data["rate"]),
                    float(earnings_data["incentives"]),
                    float(earnings_data["nd"]),
                    float(earnings_data["trainings"]),
                    float(earnings_data["duties"]),
                    float(total_earnings),
                    float(deductions_data["bc_penalties"]),
                    float(deductions_data["qc"]),
                    float(deductions_data["loan"]),
                    float(deductions_data["canteen"]),
                    float(deductions_data["ttc_savings"]),
                    float(deductions_data["ca"]),
                    float(deductions_data["avon_pc"]),
                    float(deductions_data["others"]),
                    float(total_deductions),
                    float(net_pay),
                    effective_payroll_cut_off_date(cycle),
                    payroll["payroll_id"],
                ),
            )
            insert_history_row(
                cur,
                action="Payroll updated",
                teacher_id=teacher_id,
                cycle_id=cycle["cycle_id"],
                category=teacher["category"],
                payroll_id=payroll["payroll_id"],
            )
            flash(
                make_event_message(
                    "Payroll Saved",
                    f"Payroll updated for {teacher['first_name']} {teacher['last_name']}.",
                    f"Net Pay: {float(net_pay):,.2f}",
                ),
                "success",
            )
            return redirect(url_for("payroll_form", teacher_id=teacher_id))

        cur.execute(
            "SELECT * FROM payrolls WHERE teacher_id = ? AND cycle_id = ? ORDER BY payroll_id DESC LIMIT 1",
            (teacher_id, cycle["cycle_id"]),
        )
        payroll = cur.fetchone()

    payslip_start, payslip_end = payslip_period_dates(cycle)
    return render_template(
        "payroll_form.html",
        teacher=teacher,
        payroll=payroll,
        cycle=cycle,
        payslip_start=payslip_start,
        payslip_end=payslip_end,
        category_to_slug=CATEGORY_TO_SLUG,
    )


@app.route("/payslips/<category_slug>")
@login_required
def payslip_sheet(category_slug: str):
    selected_category = CATEGORY_FROM_SLUG.get(category_slug, "PM Shift")
    with get_db() as conn:
        cur = conn.cursor()
        cycle = get_active_cycle(cur)
        cur.execute(
            """
            SELECT
                t.teacher_id,
                t.first_name,
                t.last_name,
                t.ttc_name,
                t.category,
                t.shift_info,
                p.payroll_id,
                COALESCE(p.num_book_class, 0) AS num_book_class,
                COALESCE(p.lock_system, 0) AS lock_system,
                COALESCE(p.no_book_assured, 0) AS no_book_assured,
                COALESCE(p.num_ot, 0) AS num_ot,
                COALESCE(p.class_refund, 0) AS class_refund,
                COALESCE(p.total_book_class, 0) AS total_book_class,
                COALESCE(p.rate, 0) AS rate,
                COALESCE(p.incentives, 0) AS incentives,
                COALESCE(p.nd, 0) AS nd,
                COALESCE(p.trainings, 0) AS trainings,
                COALESCE(p.duties, 0) AS duties,
                COALESCE(p.total_earnings, 0) AS total_earnings,
                COALESCE(p.bc_penalties, 0) AS bc_penalties,
                COALESCE(p.qc, 0) AS qc,
                COALESCE(p.loan, 0) AS loan,
                COALESCE(p.canteen, 0) AS canteen,
                COALESCE(p.ttc_savings, 0) AS ttc_savings,
                COALESCE(p.ca, 0) AS ca,
                COALESCE(p.avon_pc, 0) AS avon_pc,
                COALESCE(p.others, 0) AS others,
                COALESCE(p.total_deductions, 0) AS total_deductions,
                COALESCE(p.net_pay, 0) AS net_pay
            FROM teachers t
            LEFT JOIN payrolls p ON p.teacher_id = t.teacher_id AND p.cycle_id = ?
            WHERE t.category = ? AND t.status = 'Active'
            ORDER BY t.last_name, t.first_name
            """,
            (cycle["cycle_id"], selected_category),
        )
        payroll_rows = cur.fetchall()

    sheets = chunk_list(payroll_rows, 4)
    payslip_start, payslip_end = payslip_period_dates(cycle)
    return render_template(
        "statement_of_account.html",
        selected_category=selected_category,
        cycle=cycle,
        payslip_start=payslip_start,
        payslip_end=payslip_end,
        sheets=sheets,
        category_to_slug=CATEGORY_TO_SLUG,
    )


@app.route("/history")
@login_required
def history():
    return redirect(url_for("history_by_category", category_slug=CATEGORY_TO_SLUG["PM Shift"]))


@app.route("/history/<category_slug>")
@login_required
def history_by_category(category_slug: str):
    selected_category = CATEGORY_FROM_SLUG.get(category_slug, "PM Shift")
    query = request.args.get("q", "").strip()
    start_date = parse_date(request.args.get("start_date"))
    end_date = parse_date(request.args.get("end_date"))
    period = request.args.get("period", "all")
    records = convert_datetime_fields(get_history_records(
        selected_category,
        query=query,
        start_date=start_date,
        end_date=end_date,
        period=period,
    ))
    deduction_aggregates = get_deduction_aggregates(
        selected_category,
        query=query,
        start_date=start_date,
        end_date=end_date,
        period=period,
    )
    deduction_batches = convert_datetime_fields(get_deduction_batch_history(
        selected_category,
        query=query,
        start_date=start_date,
        end_date=end_date,
        period=period,
    ))
    return render_template(
        "history.html",
        records=records,
        deduction_aggregates=deduction_aggregates,
        deduction_batches=deduction_batches,
        selected_category=selected_category,
        categories=CATEGORIES,
        category_to_slug=CATEGORY_TO_SLUG,
        query=query,
        start_date=request.args.get("start_date", ""),
        end_date=request.args.get("end_date", ""),
        period=period,
    )


@app.route("/export/category/<category_slug>")
@login_required
def export_category(category_slug: str):
    selected_category = CATEGORY_FROM_SLUG.get(category_slug, "PM Shift")
    query = request.args.get("q", "").strip()
    with get_db() as conn:
        cur = conn.cursor()
        cycle = get_active_cycle(cur)
        if query:
            wildcard = f"%{query}%"
            cur.execute(
                """
                SELECT (t.first_name || ' ' || t.last_name) AS teacher_name, t.ttc_name, t.position, t.status,
                       COALESCE(p.total_earnings, 0) AS gross_pay, COALESCE(p.total_deductions, 0) AS deductions, COALESCE(p.net_pay, 0) AS net_pay
                FROM teachers t
                LEFT JOIN payrolls p ON p.teacher_id = t.teacher_id AND p.cycle_id = ?
                WHERE t.category = ? AND (
                    (t.first_name || ' ' || t.last_name) LIKE ?
                    OR t.ttc_name LIKE ?
                    OR t.position LIKE ?
                    OR t.status LIKE ?
                )
                ORDER BY t.last_name, t.first_name
                """,
                (cycle["cycle_id"], selected_category, wildcard, wildcard, wildcard, wildcard),
            )
        else:
            cur.execute(
                """
                SELECT (t.first_name || ' ' || t.last_name) AS teacher_name, t.ttc_name, t.position, t.status,
                       COALESCE(p.total_earnings, 0) AS gross_pay, COALESCE(p.total_deductions, 0) AS deductions, COALESCE(p.net_pay, 0) AS net_pay
                FROM teachers t
                LEFT JOIN payrolls p ON p.teacher_id = t.teacher_id AND p.cycle_id = ?
                WHERE t.category = ?
                ORDER BY t.last_name, t.first_name
                """,
                (cycle["cycle_id"], selected_category),
            )
        rows = cur.fetchall()

    excel_rows = [[r["teacher_name"], r["ttc_name"], r["position"], r["status"], r["gross_pay"], r["deductions"], r["net_pay"]] for r in rows]
    return excel_response(
        f"{CATEGORY_TO_SLUG[selected_category]}-teachers.xlsx",
        "Teachers",
        ["Real Name", "TTC Name", "Position", "Status", "Gross Pay", "Deductions", "Net Pay"],
        excel_rows,
    )


@app.route("/export/teacher/<int:teacher_id>")
@login_required
def export_teacher(teacher_id: int):
    with get_db() as conn:
        cur = conn.cursor()
        cycle = get_active_cycle(cur)
        cur.execute(
            """
            SELECT (t.first_name || ' ' || t.last_name) AS teacher_name, t.ttc_name, t.category, t.position, t.status,
                   COALESCE(p.total_earnings, 0) AS gross_pay, COALESCE(p.total_deductions, 0) AS deductions, COALESCE(p.net_pay, 0) AS net_pay,
                   p.cut_off_date
            FROM teachers t
            LEFT JOIN payrolls p ON p.teacher_id = t.teacher_id AND p.cycle_id = ?
            WHERE t.teacher_id = ?
            """,
            (cycle["cycle_id"], teacher_id),
        )
        row = cur.fetchone()
        if not row:
            flash("Teacher record not found for export.", "danger")
            return redirect(url_for("dashboard"))
    return excel_response(
        f"teacher-{teacher_id}-summary.xlsx",
        "Payroll",
        ["Real Name", "TTC Name", "Category", "Position", "Status", "Gross Pay", "Deductions", "Net Pay", "Cut-off Date"],
        [[row["teacher_name"], row["ttc_name"], row["category"], row["position"], row["status"], row["gross_pay"], row["deductions"], row["net_pay"], row["cut_off_date"]]],
    )


@app.route("/history/<category_slug>/export")
@login_required
def export_history(category_slug: str):
    selected_category = CATEGORY_FROM_SLUG.get(category_slug, "PM Shift")
    query = request.args.get("q", "").strip()
    start_date = parse_date(request.args.get("start_date"))
    end_date = parse_date(request.args.get("end_date"))
    period = request.args.get("period", "all")
    teacher_id = request.args.get("teacher_id", type=int)
    records = get_history_records(
        selected_category,
        query=query,
        start_date=start_date,
        end_date=end_date,
        period=period,
        teacher_id=teacher_id,
    )
    rows = [
        [
            r["created_at"],
            r["teacher_name"],
            r["ttc_name"],
            r["category"],
            r["bc_penalties"],
            r["qc"],
            r["loan"],
            r["canteen"],
            r["ttc_savings"],
            r["ca"],
            r["avon_pc"],
            r["others"],
            r["total_earnings"],
            r["total_deductions"],
            r["net_pay"],
            r["cut_off_date"],
            f"{r['cycle_start']} to {r['cycle_end']}",
            r["snapshot_note"],
        ]
        for r in records
    ]
    suffix = f"-teacher-{teacher_id}" if teacher_id else ""
    return excel_response(
        f"{CATEGORY_TO_SLUG[selected_category]}-history{suffix}.xlsx",
        "History",
        [
            "Saved At",
            "Real Name",
            "TTC Name",
            "Category",
            "BC Penalties",
            "QC",
            "Loan",
            "Canteen",
            "TTC Savings",
            "CA",
            "Avon/PC",
            "Others",
            "Gross Pay",
            "Deductions",
            "Net Pay",
            "Cut-off Date",
            "Cycle",
            "Note",
        ],
        rows,
    )


@app.route("/history/<category_slug>/export-deduction-breakdown")
@login_required
def export_deduction_breakdown(category_slug: str):
    """Export deduction breakdown by payroll reset (dated)."""
    selected_category = CATEGORY_FROM_SLUG.get(category_slug, "PM Shift")
    query = request.args.get("q", "").strip()
    start_date = parse_date(request.args.get("start_date"))
    end_date = parse_date(request.args.get("end_date"))
    period = request.args.get("period", "all")
    
    # Get deduction batch history
    batches = get_deduction_batch_history(
        selected_category,
        query=query,
        start_date=start_date,
        end_date=end_date,
        period=period,
    )
    
    # Convert to Excel rows
    rows = []
    for batch in batches:
        rows.append([
            batch["created_at"],
            batch["category"],
            batch["teacher_count"],
            batch["bc_penalties"],
            batch["qc"],
            batch["loan"],
            batch["canteen"],
            batch["ttc_savings"],
            batch["ca"],
            batch["avon_pc"],
            batch["others"],
            batch["total_deductions"],
            batch["total_net_pay"],
            batch["note"],
        ])
    
    return excel_response(
        f"{CATEGORY_TO_SLUG[selected_category]}-deduction-breakdown.xlsx",
        "Deduction Breakdown",
        [
            "Reset Date",
            "Category",
            "Teacher Count",
            "BC Penalties",
            "QC",
            "Loan",
            "Canteen",
            "TTC Savings",
            "CA",
            "Avon/PC",
            "Others",
            "Total Deductions",
            "Total Net Pay",
            "Note",
        ],
        rows,
    )


@app.route("/new-payroll", methods=["POST"])
@login_required
def new_payroll():
    selected_category = request.form.get("category", "PM Shift")
    if selected_category not in CATEGORIES:
        selected_category = "PM Shift"

    with get_db() as conn:
        cur = conn.cursor()
        cycle = get_active_cycle(cur)
        cur.execute(
            """
            INSERT INTO payroll_reset_batches (cycle_id, category, note)
            VALUES (?, ?, ?)
            """,
            (cycle["cycle_id"], selected_category, f"New payroll reset — {selected_category}"),
        )
        batch_id = cur.lastrowid
        # Save snapshot first so each category has its own payroll history records.
        cur.execute(
            """
            INSERT INTO payroll_snapshots (
                teacher_id, cycle_id, category, cut_off_date, teacher_name, ttc_name, shift_info,
                bc_penalties, qc, loan, canteen, ttc_savings, ca, avon_pc, others,
                total_earnings, total_deductions, net_pay, snapshot_note, reset_batch_id
            )
            SELECT p.teacher_id, p.cycle_id, t.category, p.cut_off_date, (t.first_name || ' ' || t.last_name), t.ttc_name, t.shift_info,
                   p.bc_penalties, p.qc, p.loan, p.canteen, p.ttc_savings, p.ca, p.avon_pc, p.others,
                   p.total_earnings, p.total_deductions, p.net_pay, ?, ?
            FROM payrolls p
            JOIN teachers t ON t.teacher_id = p.teacher_id
            WHERE p.cycle_id = ? AND t.category = ?
            """,
            (f"Reset issued for {selected_category}", batch_id, cycle["cycle_id"], selected_category),
        )
        snapshot_count = cur.rowcount
        if cur.rowcount == 0:
            cur.execute("DELETE FROM payroll_reset_batches WHERE batch_id = ?", (batch_id,))
        cur.execute(
            """
            UPDATE payrolls
            SET num_book_class=0, lock_system=0, no_book_assured=0, num_ot=0, class_refund=0,
                total_book_class=0, rate=0, incentives=0, nd=0, trainings=0, duties=0, total_earnings=0,
                bc_penalties=0, qc=0, loan=0, canteen=0, ttc_savings=0, ca=0, avon_pc=0, others=0,
                total_deductions=0, net_pay=0, cut_off_date=?
            WHERE cycle_id = ? AND teacher_id IN (
                SELECT teacher_id FROM teachers WHERE category = ?
            )
            """,
            (effective_payroll_cut_off_date(cycle), cycle["cycle_id"], selected_category),
        )
        cur.execute("SELECT teacher_id FROM teachers WHERE category = ?", (selected_category,))
        teachers = cur.fetchall()
        teacher_count = len(teachers)
        for teacher in teachers:
            insert_history_row(
                cur,
                action=f"New payroll reset for {selected_category}",
                teacher_id=teacher["teacher_id"],
                cycle_id=cycle["cycle_id"],
                category=selected_category,
            )
    flash(
        (
            "PAYROLL_RESET|"
            + selected_category
            + "|"
            + str(teacher_count)
            + "|"
            + str(snapshot_count)
            + "|"
            + str(effective_payroll_cut_off_date(cycle))
        ),
        "success",
    )
    return redirect(url_for("dashboard_by_category", category_slug=CATEGORY_TO_SLUG.get(selected_category, "pm-shift")))


if __name__ == "__main__":
    app.run(
        host=os.getenv("APP_HOST", "0.0.0.0"),
        port=int(os.getenv("APP_PORT", "5000")),
        debug=os.getenv("FLASK_DEBUG", "0") == "1",
    )
