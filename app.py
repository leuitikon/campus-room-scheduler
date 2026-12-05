# ==============================================================================
# STANDARD PYTHON LIBRARY AND THIRD-PARTY IMPORTS
# ==============================================================================
import os
import csv                      # Reading spreadsheets in .csv format
import io                       # In-memory file handling (BytesIO / StringIO) without disk clutter
import json                     # Converting between Python lists/dicts and JSON text stored in SQLite
import re                       # Regular expressions (used to extract room numbers and sanitize text)
import sqlite3                  # Native Python driver for SQLite database communication
import unicodedata              # Removing diacritics/accents (e.g., 'São' -> 'Sao')
from datetime import date, datetime, timedelta  # Date handling, current timestamps, and +7 day offsets
from functools import wraps     # Preserves function metadata when creating decorators (@login_required)

# Core components of the Flask web framework
from flask import (
    Flask, Response, jsonify, render_template,
    request, redirect, url_for, flash, session
)

# OpenPyXL library for creating, styling, and reading Excel spreadsheets (.xlsx)
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# GLOBAL APPLICATION SETTINGS
# ==============================================================================
app = Flask(__name__)  # Instantiate the Flask web application
app.secret_key = os.getenv("SECRET_KEY", "dev_local_secret_key")  # Cryptographically signs session cookies and flash() messages
DB_NAME = "rooms.db"   # SQLite physical database file name

# Fixed lists used in both filters and validations
AVAILABLE_BLOCKS = ["Blue Block", "Red Block", "Beige Block"]
AVAILABLE_FLOORS = ["Ground Floor", "1st Floor", "2nd Floor"]

# Mapping of indices returned by date.weekday() (0 = Monday ... 6 = Sunday)
WEEKDAY_NAMES = [
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
    "Sunday"
]

# Master schedule dictionary: each key (e.g., 'morning_3') stores shift metadata
SCHEDULE_OPTIONS = {
    "morning_3": {
        "shift": "Morning",
        "classes": "3 classes",
        "start_time": "08:00",
        "interval": "08:00 - 10:30",
        "label": "Morning — 3 classes (08:00 - 10:30)"
    },
    "morning_4": {
        "shift": "Morning",
        "classes": "4 classes",
        "start_time": "08:00",
        "interval": "08:00 - 11:15",
        "label": "Morning — 4 classes (08:00 - 11:15)"
    },
    "afternoon_3": {
        "shift": "Afternoon",
        "classes": "3 classes",
        "start_time": "13:30",
        "interval": "13:30 - 16:00",
        "label": "Afternoon — 3 classes (13:30 - 16:00)"
    },
    "afternoon_4": {
        "shift": "Afternoon",
        "classes": "4 classes",
        "start_time": "13:30",
        "interval": "13:30 - 16:45",
        "label": "Afternoon — 4 classes (13:30 - 16:45)"
    },
    "evening_3": {
        "shift": "Evening",
        "classes": "3 classes",
        "start_time": "19:00",
        "interval": "19:00 - 22:00",
        "label": "Evening — 3 classes (19:00 - 22:00)"
    },
    "evening_4": {
        "shift": "Evening",
        "classes": "4 classes",
        "start_time": "19:00",
        "interval": "19:00 - 22:45",
        "label": "Evening — 4 classes (19:00 - 22:45)"
    }
}


# ==============================================================================
# HELPER FUNCTIONS (DATABASE, TEXT, DATES, AND EXCEL)
# ==============================================================================

def get_db():
    """Opens a SQLite connection and configures row_factory to access columns by name (e.g., row['name'])."""
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    return conn


def normalize_text(text):
    """Standardizes strings for smart search: strips accents, spaces, and symbols ('VS Code' -> 'vscode')."""
    if not text:
        return ""
    # Decomposes accented characters (NFD) and discards nonspacing marks ('Mn')
    no_accents = "".join(
        c for c in unicodedata.normalize("NFD", str(text))
        if unicodedata.category(c) != "Mn"
    )
    # Keeps only lowercase letters 'a'-'z' and digits '0'-'9'
    return re.sub(r"[^a-z0-9]", "", no_accents.lower())


def normalize_import_block(raw_block):
    """Converts spreadsheet variations ('Blue', 'BLUE BLOCK') to the system's official block name."""
    norm = normalize_text(raw_block)
    if "blue" in norm:
        return "Blue Block"
    if "red" in norm:
        return "Red Block"
    if "beige" in norm:
        return "Beige Block"
    return None


def get_floor(room_name):
    """Extracts the first number found in the room name via Regex and determines its floor."""
    match = re.search(r"\b(\d+)\b", room_name)  # Finds an isolated block of digits (e.g., '102' in 'Lab 102')
    if not match:
        return None

    number = int(match.group(1))
    if 1 <= number <= 99:
        return "Ground Floor"
    if 100 <= number <= 199:
        return "1st Floor"
    if 200 <= number <= 299:
        return "2nd Floor"
    return None


def parse_iso_date(date_str):
    """Parses a 'YYYY-MM-DD' string into a date object; defaults to today if invalid or empty."""
    try:
        return datetime.strptime(date_str, "%Y-%m-%d").date()
    except (ValueError, TypeError):
        return date.today()


def format_date_us(date_obj):
    """Formats a date object into 'MM/DD/YYYY'."""
    return date_obj.strftime("%m/%d/%Y")


def now_formatted():
    """Returns current date and time formatted for audit logs and notifications."""
    return datetime.now().strftime("%m/%d/%Y at %H:%M")


def has_schedule_passed(date_obj, schedule_code):
    """Prevents retroactive bookings: checks if the date is in the past or today's start time has passed."""
    now = datetime.now()
    if date_obj < now.date():
        return True   # Any past date has already expired
    if date_obj > now.date():
        return False  # Any future date is still open

    info = SCHEDULE_OPTIONS.get(schedule_code)
    if not info:
        return True

    # Builds an exact datetime combining the selected date + shift start_time (e.g., 19:00)
    time_str = info.get("start_time") or info["interval"].split("-")[0].strip()
    hour, minute = map(int, time_str.split(":"))
    shift_start = datetime(date_obj.year, date_obj.month, date_obj.day, hour, minute)
    return now >= shift_start


def get_week_days_from_date(ref_date):
    """Finds the Monday of 'ref_date's week and generates the Monday-to-Saturday list (6 days)."""
    monday = ref_date - timedelta(days=ref_date.weekday())
    days = []
    for i in range(6):
        d = monday + timedelta(days=i)
        days.append({
            "index": i,
            "name": WEEKDAY_NAMES[i],
            "short_name": WEEKDAY_NAMES[i][:3],
            "iso": d.isoformat(),
            "short_date": d.strftime("%m/%d")
        })
    return days


def init_db():
    """Initializes the SQLite database schema, applies safe migrations, and seeds initial data if empty."""
    with get_db() as conn:
        # Accounts table (professors and administrators)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password TEXT NOT NULL,
                name TEXT NOT NULL,
                role TEXT NOT NULL CHECK(role IN ('admin', 'professor'))
            )
        """)
        # Rooms and labs table ('resources' stores a JSON array)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS rooms (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                block TEXT NOT NULL DEFAULT 'Blue Block',
                capacity INTEGER NOT NULL,
                pc_specs TEXT NOT NULL,
                wifi TEXT NOT NULL,
                resources TEXT NOT NULL,
                under_maintenance INTEGER NOT NULL DEFAULT 0,
                maintenance_reason TEXT NOT NULL DEFAULT '',
                UNIQUE(name, block)
            )
        """)

        # Automatic migration: ensures compatibility if the DB predates maintenance mode
        room_columns = [row["name"] for row in conn.execute("PRAGMA table_info(rooms)").fetchall()]
        if "under_maintenance" not in room_columns:
            conn.execute("ALTER TABLE rooms ADD COLUMN under_maintenance INTEGER NOT NULL DEFAULT 0")
        if "maintenance_reason" not in room_columns:
            conn.execute("ALTER TABLE rooms ADD COLUMN maintenance_reason TEXT NOT NULL DEFAULT ''")

        # Bookings table linked to room and professor ID
        conn.execute("""
            CREATE TABLE IF NOT EXISTS bookings (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                room_id INTEGER NOT NULL,
                date TEXT NOT NULL,
                shift TEXT NOT NULL,
                schedule_code TEXT NOT NULL,
                schedule_label TEXT NOT NULL,
                professor_id TEXT NOT NULL,
                professor_name TEXT NOT NULL,
                subject TEXT NOT NULL,
                FOREIGN KEY (room_id) REFERENCES rooms (id)
            )
        """)
        # IT support tickets and software installation requests table
        conn.execute("""
            CREATE TABLE IF NOT EXISTS it_tickets (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                room_id INTEGER NOT NULL,
                ticket_type TEXT NOT NULL,
                title TEXT NOT NULL,
                description TEXT NOT NULL,
                professor_id TEXT NOT NULL,
                professor_name TEXT NOT NULL,
                created_at TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'Pending',
                FOREIGN KEY (room_id) REFERENCES rooms (id)
            )
        """)
        # Notifications table ('read_by' stores a JSON array of usernames who have read the alert)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS notifications (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                recipient_username TEXT NOT NULL,
                notif_type TEXT NOT NULL,
                title TEXT NOT NULL,
                message TEXT NOT NULL,
                created_at TEXT NOT NULL,
                read_by TEXT NOT NULL DEFAULT '[]'
            )
        """)
        # Audit trail table for administrative and security actions
        conn.execute("""
            CREATE TABLE IF NOT EXISTS audit_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                timestamp TEXT NOT NULL,
                actor_username TEXT NOT NULL,
                actor_name TEXT NOT NULL,
                category TEXT NOT NULL,
                action TEXT NOT NULL,
                details TEXT NOT NULL
            )
        """)

        # Initial users seed (runs only on first database creation)
        if conn.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0:
            initial_users = [
                ("admin", "admin123", "Academic Coordination / IT", "admin"),
                ("12345", "prof123", "Prof. Carlos Mendes", "professor"),
                ("67890", "prof123", "Prof. Ana Souza", "professor"),
            ]
            conn.executemany(
                "INSERT INTO users (username, password, name, role) VALUES (?, ?, ?, ?)",
                initial_users
            )

        # Initial rooms seed distributed across Ground Floor, 1st Floor, and 2nd Floor
        if conn.execute("SELECT COUNT(*) FROM rooms").fetchone()[0] == 0:
            initial_rooms = [
                ("Room 2", "Red Block", 45, "No computers (Lecture Room)", "Good (Wi-Fi 5GHz)",
                 ["4K Projector", "Air Conditioning", "Whiteboard"]),
                ("Lab 3", "Blue Block", 35, "High (Core i7 / 16GB RAM / SSD)", "Excellent (Wired + Wi-Fi)",
                 ["Excel", "MySQL", "VS Code", "PyCharm"]),
                ("Room 4", "Beige Block", 50, "No computers (Lecture Room)", "Fair",
                 ["Projector", "Sound System", "Whiteboard"]),
                ("Room 101", "Red Block", 40, "Basic (Core i3 / 8GB RAM)", "Excellent (5GHz)",
                 ["Excel", "Projector", "Whiteboard"]),
                ("Lab 102", "Blue Block", 35, "High (Core i7 / 16GB RAM / SSD)", "Excellent (Wired + Wi-Fi)",
                 ["Excel", "MySQL", "VS Code", "PyCharm", "Docker"]),
                ("Room 103", "Beige Block", 35, "Basic (Core i5 / 8GB RAM)", "Excellent (5GHz)",
                 ["Excel", "Power BI", "Projector"]),
                ("Lab 201", "Blue Block", 30, "Ultra (Ryzen 7 / 32GB RAM / GPU)", "Excellent (Wired + Wi-Fi)",
                 ["VS Code", "PyCharm", "AutoCAD", "Blender", "MySQL"]),
                ("Room 202", "Red Block", 45, "No computers (Lecture Room)", "Good (Wi-Fi 5GHz)",
                 ["4K Projector", "Air Conditioning", "Sound System"]),
                ("Lab 203", "Beige Block", 40, "High (Core i7 12th Gen / 16GB DDR5)", "Excellent (5GHz)",
                 ["Excel", "Power BI", "MySQL", "PyCharm", "VS Code"])
            ]
            for name, block, cap, pc, wifi, resource_list in initial_rooms:
                conn.execute(
                    "INSERT INTO rooms (name, block, capacity, pc_specs, wifi, resources) VALUES (?, ?, ?, ?, ?, ?)",
                    (name, block, cap, pc, wifi, json.dumps(resource_list, ensure_ascii=False))
                )


def log_notification(conn, recipient_username, notif_type, title, message):
    """Inserts a new message into the Notification Center."""
    conn.execute(
        """INSERT INTO notifications (recipient_username, notif_type, title, message, created_at, read_by)
           VALUES (?, ?, ?, ?, ?, '[]')""",
        (recipient_username, notif_type, title, message, now_formatted())
    )


def log_audit(conn, category, action, details, actor_username=None, actor_name=None):
    """Records who performed what action and when in the audit_logs table."""
    final_username = actor_username or session.get("username", "system")
    final_name = actor_name or session.get("name", "System")
    conn.execute(
        """INSERT INTO audit_logs (timestamp, actor_username, actor_name, category, action, details)
           VALUES (?, ?, ?, ?, ?, ?)""",
        (now_formatted(), final_username, final_name, category, action, details)
    )


def load_user_notifications(conn, username):
    """Fetches the user's latest 60 notifications and counts how many remain unread."""
    rows = conn.execute("""
        SELECT * FROM notifications
        WHERE recipient_username = ? OR recipient_username = 'ALL'
        ORDER BY id DESC
        LIMIT 60
    """, (username,)).fetchall()

    notif_list = []
    unread_count = 0
    unread_restrictions = 0

    for row in rows:
        read_by = json.loads(row["read_by"] or "[]")  # Converts JSON text from DB into a Python list
        is_read = username in read_by
        if not is_read:
            unread_count += 1
            if row["notif_type"] == "maintenance":
                unread_restrictions += 1

        notif_list.append({
            "id": row["id"],
            "recipient_username": row["recipient_username"],
            "notif_type": row["notif_type"],
            "title": row["title"],
            "message": row["message"],
            "created_at": row["created_at"],
            "is_read": is_read
        })

    return notif_list, unread_count, unread_restrictions


def read_spreadsheet_rows(file_storage):
    """Reads .xlsx (openpyxl) or .csv (csv.reader) uploads and returns (normalized_headers, data_rows)."""
    filename = (file_storage.filename or "").lower()
    content = file_storage.read()  # Reads raw bytes uploaded via HTML form

    if not content:
        raise ValueError("The uploaded file is empty.")

    raw_rows = []

    if filename.endswith(".xlsx"):
        wb = load_workbook(io.BytesIO(content), data_only=True)  # Opens Excel workbook directly from RAM
        ws = wb.active
        for row in ws.iter_rows(values_only=True):
            values = [str(cell).strip() if cell is not None else "" for cell in row]
            if any(values):  # Skips completely blank rows
                raw_rows.append(values)
    elif filename.endswith(".csv"):
        try:
            text = content.decode("utf-8-sig")  # UTF-8 with BOM support (modern Excel standard)
        except UnicodeDecodeError:
            text = content.decode("latin-1")    # Fallback for legacy ANSI/Windows files

        # Automatically detects whether the CSV uses semicolons or commas
        first_line = text.splitlines()[0] if text.splitlines() else ""
        delimiter = ";" if first_line.count(";") >= first_line.count(",") else ","
        reader = csv.reader(io.StringIO(text), delimiter=delimiter)
        for row in reader:
            values = [str(cell).strip() for cell in row]
            if any(values):
                raw_rows.append(values)
    else:
        raise ValueError("Invalid format. Please upload an .xlsx (Excel) or .csv file.")

    if len(raw_rows) < 2:
        raise ValueError("The spreadsheet must contain a header row and at least 1 data row.")

    headers = [normalize_text(col) for col in raw_rows[0]]
    data = raw_rows[1:]
    return headers, data


def populate_excel_sheet(ws, banner_title, headers, rows):
    """Applies visual styling, frozen panes, auto-filters, and auto column widths to an Excel worksheet."""
    num_cols = len(headers)
    last_col_letter = get_column_letter(num_cols)

    # Visual styles (hex colors, fonts, and borders)
    fill_title = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    font_title = Font(name="Calibri", size=12, bold=True, color="FFFFFF")

    fill_header = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    font_data = Font(name="Calibri", size=10, color="1E293B")

    thin_border = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)

    # Row 1: Full-width merged banner
    ws.merge_cells(f"A1:{last_col_letter}1")
    title_cell = ws["A1"]
    title_cell.value = banner_title
    title_cell.fill = fill_title
    title_cell.font = font_title
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    # Row 2: Table headers
    ws.row_dimensions[2].height = 24
    for col_idx, header_text in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col_idx, value=header_text)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = cell_border

    # Rows 3+: Data rows with alternating zebra shading
    for row_offset, row_data in enumerate(rows):
        row_num = 3 + row_offset
        ws.row_dimensions[row_num].height = 22
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_num, column=col_idx, value=value)
            cell.font = font_data
            cell.border = cell_border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if row_offset % 2 == 1:
                cell.fill = fill_zebra

    ws.freeze_panes = "A3"  # Freezes header rows when scrolling vertically
    last_row = max(2, len(rows) + 2)
    ws.auto_filter.ref = f"A2:{last_col_letter}{last_row}"  # Enables Excel column filter dropdowns

    # Adjusts each column width based on longest cell value (min 14, max 50)
    for col_idx, header_text in enumerate(headers, start=1):
        max_len = len(str(header_text))
        for row_data in rows:
            val_str = str(row_data[col_idx - 1]) if row_data[col_idx - 1] is not None else ""
            if len(val_str) > max_len:
                max_len = len(val_str)
        width = min(max(max_len + 4, 14), 50)
        ws.column_dimensions[get_column_letter(col_idx)].width = width


# ==============================================================================
# SECURITY DECORATORS (AUTHENTICATION & AUTHORIZATION MIDDLEWARE)
# ==============================================================================

def login_required(f):
    """Blocks unauthenticated access: redirects to /login if 'user_id' is missing from session."""
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user_id" not in session:
            flash("Please log in to access the system.", "error")
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated


def admin_required(f):
    """Blocks professors from administrative routes: requires role == 'admin'."""
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        if session.get("role") != "admin":
            flash("Restricted access: only administrators can access this area.", "error")
            return redirect(url_for("index"))
        return f(*args, **kwargs)
    return decorated


# ==============================================================================
# AUTHENTICATION, PASSWORD, AND NOTIFICATION ROUTES
# ==============================================================================

@app.route("/login", methods=["GET", "POST"])
def login():
    """GET displays the login screen; POST validates credentials and stores user data in session."""
    if request.method == "POST":
        username_input = request.form.get("username", "").strip()
        password_input = request.form.get("password", "").strip()

        with get_db() as conn:
            user = conn.execute(
                "SELECT * FROM users WHERE username = ? AND password = ?",
                (username_input, password_input)
            ).fetchone()

        if user:
            # Stores authenticated user metadata in signed session cookie
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            session["name"] = user["name"]
            session["role"] = user["role"]

            if user["role"] == "admin":
                return redirect(url_for("admin_panel"))
            return redirect(url_for("index"))

        flash("Invalid ID/Username or password.", "error")

    return render_template("login.html")


@app.route("/logout")
def logout():
    """Clears the active session and redirects to the login page."""
    session.clear()
    return redirect(url_for("login"))


@app.route("/change_password", methods=["POST"])
@login_required
def change_password():
    """Allows any authenticated user to update their password after verifying their current password."""
    current_password = request.form.get("current_password", "").strip()
    new_password = request.form.get("new_password", "").strip()
    confirm_password = request.form.get("confirm_password", "").strip()
    source = request.form.get("source", "index")

    destination = url_for("admin_panel") if source == "admin" and session.get("role") == "admin" else url_for("index")

    if not all([current_password, new_password, confirm_password]):
        flash("Please fill in all fields to change your password.", "error")
        return redirect(destination)

    if new_password != confirm_password:
        flash("New password and confirmation do not match.", "error")
        return redirect(destination)

    if len(new_password) < 4:
        flash("The new password must be at least 4 characters long.", "error")
        return redirect(destination)

    if new_password == current_password:
        flash("The new password must be different from your current password.", "error")
        return redirect(destination)

    with get_db() as conn:
        user = conn.execute("SELECT * FROM users WHERE id = ?", (session["user_id"],)).fetchone()
        if not user or user["password"] != current_password:
            flash("Current password is incorrect.", "error")
            return redirect(destination)

        conn.execute("UPDATE users SET password = ? WHERE id = ?", (new_password, session["user_id"]))
        log_audit(
            conn,
            "Security",
            "Password Changed",
            f"User '{user['name']}' (ID/Username: {user['username']}) changed their own password."
        )

    flash("Your password has been updated successfully!", "success")
    return redirect(destination)


@app.route("/notifications/mark_read/<int:notif_id>", methods=["POST"])
@login_required
def mark_notification_read(notif_id):
    """AJAX endpoint: appends the current username to the JSON 'read_by' list without reloading the page."""
    username = session["username"]
    with get_db() as conn:
        row = conn.execute("SELECT read_by FROM notifications WHERE id = ?", (notif_id,)).fetchone()
        if row:
            read_by = json.loads(row["read_by"] or "[]")
            if username not in read_by:
                read_by.append(username)
                conn.execute(
                    "UPDATE notifications SET read_by = ? WHERE id = ?",
                    (json.dumps(read_by), notif_id)
                )
    return jsonify({"ok": True})


@app.route("/notifications/mark_all_read", methods=["POST"])
@login_required
def mark_all_notifications_read():
    """AJAX endpoint: marks all notifications visible to the user as read in a single batch."""
    username = session["username"]
    with get_db() as conn:
        rows = conn.execute("""
            SELECT id, read_by FROM notifications
            WHERE recipient_username = ? OR recipient_username = 'ALL'
        """, (username,)).fetchall()
        for row in rows:
            read_by = json.loads(row["read_by"] or "[]")
            if username not in read_by:
                read_by.append(username)
                conn.execute(
                    "UPDATE notifications SET read_by = ? WHERE id = ?",
                    (json.dumps(read_by), row["id"])
                )
    return jsonify({"ok": True})


# ==============================================================================
# MAIN PROFESSOR ROUTES (SEARCH, BOOKING, AND IT TICKETS)
# ==============================================================================

@app.route("/", methods=["GET"])
@login_required
def index():
    """Main portal: reads URL query filters, queries the database, and renders room cards."""
    raw_date = request.args.get("date", date.today().isoformat())
    date_obj = parse_iso_date(raw_date)

    # Recalculates target date within the same week if a weekday chip was clicked
    weekday_param = request.args.get("weekday", "").strip()
    if weekday_param.isdigit() and 0 <= int(weekday_param) <= 5:
        current_monday = date_obj - timedelta(days=date_obj.weekday())
        date_obj = current_monday + timedelta(days=int(weekday_param))

    date_filter = date_obj.isoformat()
    week_days_list = get_week_days_from_date(date_obj)
    current_weekday_name = WEEKDAY_NAMES[date_obj.weekday()]
    # List of schedule codes that have already expired for this date (disables <option> tags in HTML)
    expired_schedules = [code for code in SCHEDULE_OPTIONS if has_schedule_passed(date_obj, code)]

    # Collects all filter parameters from the top filter bar
    weekly_view = request.args.get("weekly_view") == "1"
    block_filter = request.args.get("block", "").strip()
    floor_filter = request.args.get("floor", "").strip()
    room_filter = request.args.get("room", "").strip()
    raw_resource_filter = request.args.get("resource", "").strip()
    min_capacity = request.args.get("capacity", type=int) or 0
    only_available = request.args.get("available") == "1"
    only_booked = request.args.get("booked") == "1"

    # Supports searching multiple comma-separated software items (e.g., "vscode, mysql")
    search_terms = [normalize_text(t) for t in raw_resource_filter.split(",") if normalize_text(t)]

    with get_db() as conn:
        room_rows = conn.execute("SELECT * FROM rooms ORDER BY name, block").fetchall()
        booking_rows = conn.execute(
            "SELECT * FROM bookings WHERE date = ? ORDER BY id",
            (date_filter,)
        ).fetchall()

        # Fetches personal history for the logged-in professor's modals
        my_bookings_rows = conn.execute("""
            SELECT b.*, r.name AS room_name, r.block AS room_block
            FROM bookings b
            JOIN rooms r ON r.id = b.room_id
            WHERE b.professor_id = ?
            ORDER BY b.date ASC, b.id ASC
        """, (session["username"],)).fetchall()

        my_tickets_rows = conn.execute("""
            SELECT t.*, r.name AS room_name, r.block AS room_block
            FROM it_tickets t
            JOIN rooms r ON r.id = t.room_id
            WHERE t.professor_id = ?
            ORDER BY t.id DESC
        """, (session["username"],)).fetchall()

        notifications, unread_count, unread_restrictions = load_user_notifications(conn, session["username"])

        # Fetches all bookings from Monday to Saturday at once when Weekly View is active
        weekly_bookings_map = {}
        if weekly_view:
            week_isos = [d["iso"] for d in week_days_list]
            placeholders = ",".join("?" for _ in week_isos)
            week_bookings = conn.execute(
                f"SELECT * FROM bookings WHERE date IN ({placeholders}) ORDER BY id",
                week_isos
            ).fetchall()
            for b in week_bookings:
                weekly_bookings_map.setdefault((b["room_id"], b["date"]), []).append(dict(b))

    # Formats personal bookings for display in the modal
    my_bookings = []
    for mb in my_bookings_rows:
        d_mb = parse_iso_date(mb["date"])
        my_bookings.append({
            "id": mb["id"],
            "room_name": mb["room_name"],
            "room_block": mb["room_block"],
            "date_iso": mb["date"],
            "date_us": format_date_us(d_mb),
            "weekday": WEEKDAY_NAMES[d_mb.weekday()],
            "schedule_label": mb["schedule_label"],
            "subject": mb["subject"]
        })

    # Groups daily bookings by room_id for O(1) lookup
    bookings_by_room = {}
    for b in booking_rows:
        bookings_by_room.setdefault(b["room_id"], []).append(dict(b))

    # Sorts rooms numerically (Room 2 comes before Room 101, avoiding naive alphabetical order)
    sorted_rooms = sorted(
        room_rows,
        key=lambda r: (int(re.search(r"\d+", r["name"]).group()) if re.search(r"\d+", r["name"]) else 9999, r["name"])
    )
    room_catalog = [
        {
            "name": r["name"],
            "block": r["block"],
            "floor": get_floor(r["name"]) or "Ground Floor"
        }
        for r in sorted_rooms
    ]

    filtered_rooms = []
    all_resources_set = set()

    # Daily KPIs (3 possible shifts per room: Morning, Afternoon, Evening)
    total_available_shifts = len(room_rows) * 3
    total_booked_shifts = len(booking_rows)

    for r in sorted_rooms:
        resources = json.loads(r["resources"])
        all_resources_set.update(resources)
        normalized_resources = [normalize_text(item) for item in resources]
        room_floor = get_floor(r["name"]) or "Ground Floor"
        under_maintenance = bool(r["under_maintenance"])
        maintenance_reason = r["maintenance_reason"] or ""

        room_bookings = bookings_by_room.get(r["id"], [])
        occupied_shifts = [b["shift"] for b in room_bookings]

        # Sets the status badge text in the top-right corner of each card
        if under_maintenance:
            booking_status = "Under Maintenance"
        elif not room_bookings:
            booking_status = "No bookings scheduled"
        elif len(room_bookings) == 1:
            b0 = room_bookings[0]
            sched_info = SCHEDULE_OPTIONS.get(b0["schedule_code"])
            summary = f"{sched_info['shift']} ({sched_info['interval']})" if sched_info else b0["schedule_label"]
            booking_status = f"{summary} booked"
        else:
            parts = []
            for b in room_bookings:
                sched_info = SCHEDULE_OPTIONS.get(b["schedule_code"])
                parts.append(f"{sched_info['shift']} ({sched_info['interval']})" if sched_info else b["shift"])
            booking_status = f"{', '.join(parts)} booked"

        # Applies each user-selected filter
        if block_filter and r["block"] != block_filter:
            continue
        if floor_filter and room_floor != floor_filter:
            continue
        if room_filter and r["name"] != room_filter:
            continue
        if r["capacity"] < min_capacity:
            continue
        if search_terms:
            # Requires ALL searched terms to match at least one resource in the room
            matches_all = all(
                any(term in res_norm for res_norm in normalized_resources)
                for term in search_terms
            )
            if not matches_all:
                continue
        if only_available and (len(room_bookings) > 0 or under_maintenance):
            continue
        if only_booked and len(room_bookings) == 0:
            continue

        room_weekly_schedule = []
        if weekly_view:
            for d_info in week_days_list:
                day_bookings = weekly_bookings_map.get((r["id"], d_info["iso"]), [])
                room_weekly_schedule.append({
                    "day_iso": d_info["iso"],
                    "bookings": day_bookings
                })

        filtered_rooms.append({
            "id": r["id"],
            "name": r["name"],
            "block": r["block"],
            "floor": room_floor,
            "capacity": r["capacity"],
            "pc_specs": r["pc_specs"],
            "wifi": r["wifi"],
            "resources": resources,
            "under_maintenance": under_maintenance,
            "maintenance_reason": maintenance_reason,
            "bookings": room_bookings,
            "occupied_shifts": occupied_shifts,
            "booking_status": booking_status,
            "weekly_schedule": room_weekly_schedule
        })

    occupancy_rate = round((total_booked_shifts / total_available_shifts) * 100, 1) if total_available_shifts else 0
    available_rooms_today = sum(
        1 for r in room_rows
        if len(bookings_by_room.get(r["id"], [])) == 0 and not bool(r["under_maintenance"])
    )

    return render_template(
        "index.html",
        rooms=filtered_rooms,
        blocks=AVAILABLE_BLOCKS,
        floors=AVAILABLE_FLOORS,
        room_catalog=room_catalog,
        schedule_options=SCHEDULE_OPTIONS,
        expired_schedules=expired_schedules,
        all_resources=sorted(all_resources_set, key=str.lower),
        date_filter=date_filter,
        date_filter_us=format_date_us(date_obj),
        current_weekday_name=current_weekday_name,
        week_days_list=week_days_list,
        weekly_view=weekly_view,
        block_filter=block_filter,
        floor_filter=floor_filter,
        room_filter=room_filter,
        resource_filter=raw_resource_filter,
        min_capacity=min_capacity if min_capacity > 0 else "",
        only_available=only_available,
        only_booked=only_booked,
        total_rooms=len(room_rows),
        occupancy_rate=occupancy_rate,
        available_rooms_today=available_rooms_today,
        my_bookings=my_bookings,
        my_tickets=my_tickets_rows,
        notifications=notifications,
        unread_count=unread_count,
        unread_restrictions=unread_restrictions
    )


@app.route("/booking_availability/<int:room_id>")
@login_required
def booking_availability(room_id):
    """Returns the booked shifts for a room on the requested date."""
    date_str = request.args.get("date", "")
    try:
        selected_date = datetime.strptime(date_str, "%Y-%m-%d").date()
    except ValueError:
        return jsonify({"error": "A valid date is required."}), 400

    if selected_date.isoformat() != date_str:
        return jsonify({"error": "A valid date is required."}), 400

    with get_db() as conn:
        room = conn.execute("SELECT id FROM rooms WHERE id = ?", (room_id,)).fetchone()
        if not room:
            return jsonify({"error": "Room not found."}), 404

        rows = conn.execute(
            "SELECT DISTINCT shift FROM bookings WHERE room_id = ? AND date = ?",
            (room_id, date_str)
        ).fetchall()

    return jsonify({"occupied_shifts": [row["shift"] for row in rows]})


@app.route("/book", methods=["POST"])
@login_required
def book_room():
    """Validates business rules (maintenance, expired schedule, shift conflict) and creates the booking."""
    room_id = request.form.get("room_id", type=int)
    date_str = request.form.get("booking_date") or request.form.get("date")
    schedule_code = request.form.get("schedule_code", "").strip()
    subject = request.form.get("subject", "").strip()
    repeat_next_week = request.form.get("repeat_next_week") == "1"

    professor_id = session["username"]
    professor_name = session["name"]

    if not all([room_id, date_str, schedule_code, subject]) or schedule_code not in SCHEDULE_OPTIONS:
        err_msg = "Please select a valid schedule and enter the course/subject name."
        with get_db() as conn:
            log_notification(conn, professor_id, "booking_error", "❌ Booking Failed", err_msg)
        flash(err_msg, "error")
        return redirect(url_for("index", date=date_str))

    with get_db() as conn:
        room_info = conn.execute("SELECT * FROM rooms WHERE id = ?", (room_id,)).fetchone()
        if not room_info:
            err_msg = "Room not found."
            log_notification(conn, professor_id, "booking_error", "❌ Booking Failed", err_msg)
            flash(err_msg, "error")
            return redirect(url_for("index", date=date_str))

        room_location = f"{room_info['name']} ({room_info['block']})"

        # Guard 1: Room restricted under maintenance
        if room_info["under_maintenance"]:
            err_msg = f"Booking blocked: {room_location} is restricted for maintenance by IT ({room_info['maintenance_reason']})."
            log_notification(conn, professor_id, "booking_error", f"❌ Booking Declined — {room_location}", err_msg)
            flash(err_msg, "error")
            return redirect(url_for("index", date=date_str))

        chosen_option = SCHEDULE_OPTIONS[schedule_code]
        shift = chosen_option["shift"]
        schedule_label = chosen_option["label"]

        base_date = parse_iso_date(date_str)
        target_dates = [base_date]
        if repeat_next_week:
            target_dates.append(base_date + timedelta(days=7))  # Adds +7 days if recurring

        # Pre-validation loop: only commits if ALL requested dates are free and valid
        for target_date in target_dates:
            # Guard 2: Schedule has already passed
            if has_schedule_passed(target_date, schedule_code):
                day_name = WEEKDAY_NAMES[target_date.weekday()]
                err_msg = (
                    f"Schedule expired: you can no longer book the {shift} shift "
                    f"({chosen_option['interval']}) for {day_name} ({format_date_us(target_date)}), as the start time has already passed."
                )
                log_notification(conn, professor_id, "booking_error", f"❌ Schedule Expired — {room_location}", err_msg)
                flash(err_msg, "error")
                return redirect(url_for("index", date=date_str))

            # Guard 3: Shift conflict on the same date
            d_iso = target_date.isoformat()
            conflict = conn.execute(
                "SELECT * FROM bookings WHERE room_id = ? AND date = ? AND shift = ?",
                (room_id, d_iso, shift)
            ).fetchone()

            if conflict:
                day_name = WEEKDAY_NAMES[target_date.weekday()]
                prof_detail = conflict["professor_name"]
                if session.get("role") == "admin":
                    prof_detail += f" (ID {conflict['professor_id']})"

                err_msg = (
                    f"Conflict in {room_location} on {day_name} ({format_date_us(target_date)})! "
                    f"The {shift} shift is already booked ({conflict['schedule_label']}) by {prof_detail}."
                )
                log_notification(conn, professor_id, "booking_error", f"❌ Booking Conflict — {room_location}", err_msg)
                flash(err_msg, "error")
                return redirect(url_for("index", date=date_str))

        # All checks passed: insert bookings into database
        for target_date in target_dates:
            conn.execute(
                """INSERT INTO bookings (room_id, date, shift, schedule_code, schedule_label, professor_id, professor_name, subject)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (room_id, target_date.isoformat(), shift, schedule_code, schedule_label, professor_id, professor_name, subject)
            )

        if repeat_next_week:
            d1_txt = f"{WEEKDAY_NAMES[target_dates[0].weekday()]} ({format_date_us(target_dates[0])})"
            d2_txt = f"{WEEKDAY_NAMES[target_dates[1].weekday()]} ({format_date_us(target_dates[1])})"
            ok_msg = f"2-week recurring booking confirmed in {room_location} for {d1_txt} and {d2_txt} | {schedule_label} — Subject '{subject}'."
        else:
            d1_txt = f"{WEEKDAY_NAMES[target_dates[0].weekday()]} ({format_date_us(target_dates[0])})"
            ok_msg = f"Booking confirmed in {room_location} for {d1_txt} | {schedule_label} — Subject '{subject}'."

        log_notification(conn, professor_id, "booking_success", f"✅ Booking Confirmed — {room_location}", ok_msg)
        flash(ok_msg, "success")

    return redirect(url_for("index", date=date_str))


@app.route("/cancel_booking/<int:booking_id>", methods=["POST"])
@login_required
def cancel_booking(booking_id):
    """Deletes a booking (permitted only for the booking owner or an administrator)."""
    return_date = request.form.get("date", date.today().isoformat())
    source = request.form.get("source", "index")

    with get_db() as conn:
        booking = conn.execute("""
            SELECT b.*, r.name AS room_name, r.block AS room_block
            FROM bookings b
            JOIN rooms r ON r.id = b.room_id
            WHERE b.id = ?
        """, (booking_id,)).fetchone()
        if booking:
            if session["role"] == "admin" or booking["professor_id"] == session["username"]:
                conn.execute("DELETE FROM bookings WHERE id = ?", (booking_id,))
                d_us = format_date_us(parse_iso_date(booking["date"]))
                is_third_party = booking["professor_id"] != session["username"]

                if is_third_party:
                    # Notify the professor and audit when an admin cancels someone else's booking
                    log_notification(
                        conn,
                        booking["professor_id"],
                        "admin_notice",
                        f"ℹ️ Booking Canceled by Coordination — {booking['room_name']}",
                        f"Your booking in {booking['room_name']} ({booking['room_block']}) for {d_us} ({booking['schedule_label']}) was canceled by administration."
                    )
                    log_audit(
                        conn,
                        "Bookings",
                        "Third-Party Booking Cancellation",
                        f"Canceled booking by {booking['professor_name']} (ID {booking['professor_id']}) in {booking['room_name']} ({booking['room_block']}) on {d_us} ({booking['schedule_label']})."
                    )
                else:
                    log_audit(
                        conn,
                        "Bookings",
                        "Own Booking Cancellation",
                        f"Canceled own booking in {booking['room_name']} ({booking['room_block']}) on {d_us} ({booking['schedule_label']})."
                    )
                flash("Booking canceled successfully.", "success")
            else:
                flash("You do not have permission to cancel another professor's booking.", "error")

    if source == "admin":
        return redirect(url_for("admin_panel", date=return_date))
    return redirect(url_for("index", date=return_date))


@app.route("/request_it", methods=["POST"])
@login_required
def request_it():
    """Submits an IT technical issue or software installation request linked to the selected room."""
    room_id = request.form.get("room_id", type=int)
    ticket_type = request.form.get("ticket_type", "").strip()
    title = request.form.get("title", "").strip()
    description = request.form.get("description", "").strip()
    return_date = request.form.get("return_date", date.today().isoformat())

    if not all([room_id, ticket_type, title, description]):
        flash("Please fill in all fields for the IT support request.", "error")
        return redirect(url_for("index", date=return_date))

    with get_db() as conn:
        room = conn.execute("SELECT name, block FROM rooms WHERE id = ?", (room_id,)).fetchone()
        conn.execute(
            """INSERT INTO it_tickets (room_id, ticket_type, title, description, professor_id, professor_name, created_at, status)
               VALUES (?, ?, ?, ?, ?, ?, ?, 'Pending')""",
            (room_id, ticket_type, title, description, session["username"], session["name"], format_date_us(date.today()))
        )

    location_name = f"{room['name']} — {room['block']}" if room else "Room"
    flash(f"Request sent to IT ({location_name}: {title}). Track it under 'My IT Tickets'!", "success")
    return redirect(url_for("index", date=return_date))


# ==============================================================================
# ADMINISTRATIVE PANEL ROUTES (ANALYTICS, BULK IMPORT, AUDIT, EXCEL, AND CRUD)
# ==============================================================================

@app.route("/admin", methods=["GET"])
@admin_required
def admin_panel():
    """Loads all management data, computes utilization/idleness analytics, and displays audit logs."""
    date_filter = request.args.get("date", date.today().isoformat())

    # Specific filters for the Analytics section
    analysis_shift = request.args.get("analysis_shift", "").strip()
    analysis_block = request.args.get("analysis_block", "").strip()
    analysis_floor = request.args.get("analysis_floor", "").strip()

    with get_db() as conn:
        room_rows = conn.execute("SELECT * FROM rooms ORDER BY name, block").fetchall()
        user_rows = conn.execute("SELECT id, username, name, role FROM users ORDER BY role, name").fetchall()
        daily_bookings_rows = conn.execute("""
            SELECT b.*, r.name AS room_name, r.block AS room_block
            FROM bookings b
            JOIN rooms r ON r.id = b.room_id
            WHERE b.date = ?
            ORDER BY r.name, r.block, b.id
        """, (date_filter,)).fetchall()

        all_bookings_rows = conn.execute("""
            SELECT b.*, r.name AS room_name, r.block AS room_block
            FROM bookings b
            JOIN rooms r ON r.id = b.room_id
        """).fetchall()

        ticket_rows = conn.execute("""
            SELECT t.*, r.name AS room_name, r.block AS room_block, r.under_maintenance AS room_under_maintenance
            FROM it_tickets t
            JOIN rooms r ON r.id = t.room_id
            ORDER BY CASE WHEN t.status = 'Pending' THEN 0 ELSE 1 END, t.id DESC
        """).fetchall()

        admin_notifications, admin_unread_count, _ = load_user_notifications(conn, session["username"])
        sent_alerts = conn.execute("""
            SELECT * FROM notifications
            WHERE notif_type IN ('admin_notice', 'maintenance')
            ORDER BY id DESC
            LIMIT 15
        """).fetchall()

        audit_logs = conn.execute("""
            SELECT * FROM audit_logs
            ORDER BY id DESC
            LIMIT 80
        """).fetchall()

    rooms = []
    for r in room_rows:
        rooms.append({
            "id": r["id"],
            "name": r["name"],
            "block": r["block"],
            "floor": get_floor(r["name"]) or "Ground Floor",
            "capacity": r["capacity"],
            "pc_specs": r["pc_specs"],
            "wifi": r["wifi"],
            "resources": json.loads(r["resources"]),
            "under_maintenance": bool(r["under_maintenance"]),
            "maintenance_reason": r["maintenance_reason"] or ""
        })

    # Global counters by shift and by block
    shift_counts = {"Morning": 0, "Afternoon": 0, "Evening": 0}
    block_counts = {b: 0 for b in AVAILABLE_BLOCKS}
    block_shift_counts = {(b, s): 0 for b in AVAILABLE_BLOCKS for s in ["Morning", "Afternoon", "Evening"]}

    for b in all_bookings_rows:
        if b["shift"] in shift_counts:
            shift_counts[b["shift"]] += 1
        if b["room_block"] in block_counts:
            block_counts[b["room_block"]] += 1
        bs_key = (b["room_block"], b["shift"])
        if bs_key in block_shift_counts:
            block_shift_counts[bs_key] += 1

    # Filters room and booking scope according to Analytics selectors
    scoped_rooms = [
        r for r in rooms
        if (not analysis_block or r["block"] == analysis_block)
        and (not analysis_floor or r["floor"] == analysis_floor)
    ]
    scoped_room_ids = {r["id"] for r in scoped_rooms}

    scoped_bookings = [
        b for b in all_bookings_rows
        if b["room_id"] in scoped_room_ids
        and (not analysis_shift or b["shift"] == analysis_shift)
    ]

    scoped_count_by_room = {r["id"]: 0 for r in scoped_rooms}
    for b in scoped_bookings:
        scoped_count_by_room[b["room_id"]] += 1

    total_scoped_bookings = len(scoped_bookings)
    total_scoped_rooms = len(scoped_rooms)

    # Builds usage ranking and selection share percentage for each room
    scoped_ranking = []
    for r in scoped_rooms:
        count = scoped_count_by_room[r["id"]]
        selection_pct = round((count / total_scoped_bookings) * 100, 1) if total_scoped_bookings > 0 else 0.0
        scoped_ranking.append({
            **r,
            "booking_count": count,
            "selection_pct": selection_pct
        })

    scoped_ranking.sort(key=lambda x: (-x["booking_count"], x["name"]))

    used_rooms = [r for r in scoped_ranking if r["booking_count"] > 0]
    unused_rooms = [r for r in scoped_ranking if r["booking_count"] == 0]

    max_bookings = used_rooms[0]["booking_count"] if used_rooms else 0
    min_positive_bookings = used_rooms[-1]["booking_count"] if used_rooms else 0

    for item in scoped_ranking:
        if item["booking_count"] == 0:
            item["category"] = "Unused (0%)"
            item["category_slug"] = "zero"
        elif item["booking_count"] == max_bookings:
            item["category"] = "Most Booked"
            item["category_slug"] = "top"
        elif item["booking_count"] == min_positive_bookings:
            item["category"] = "Least Booked"
            item["category_slug"] = "low"
        else:
            item["category"] = "Moderate Usage"
            item["category_slug"] = "mid"

    most_booked_rooms = [r for r in used_rooms if r["booking_count"] == max_bookings]
    least_booked_rooms = (
        [r for r in used_rooms if r["booking_count"] < max_bookings]
        if len(used_rooms) > len(most_booked_rooms)
        else []
    )
    least_booked_rooms.sort(key=lambda x: (x["booking_count"], x["name"]))

    used_rooms_pct = round((len(used_rooms) / total_scoped_rooms) * 100, 1) if total_scoped_rooms > 0 else 0.0
    idle_rooms_pct = round((len(unused_rooms) / total_scoped_rooms) * 100, 1) if total_scoped_rooms > 0 else 0.0

    filter_desc_parts = [
        f"Shift: {analysis_shift}" if analysis_shift else "All Shifts",
        analysis_block if analysis_block else "All Blocks",
        analysis_floor if analysis_floor else "All Floors"
    ]
    analysis_filter_desc = " • ".join(filter_desc_parts)

    least_used_shift = min(shift_counts.items(), key=lambda x: x[1])
    least_used_combo = min(block_shift_counts.items(), key=lambda x: x[1])

    analytics = {
        "total_all_bookings": len(all_bookings_rows),
        "total_scoped_bookings": total_scoped_bookings,
        "total_scoped_rooms": total_scoped_rooms,
        "used_rooms_count": len(used_rooms),
        "unused_rooms_count": len(unused_rooms),
        "used_rooms_pct": used_rooms_pct,
        "idle_rooms_pct": idle_rooms_pct,
        "most_booked_rooms": most_booked_rooms,
        "least_booked_rooms": least_booked_rooms,
        "unused_rooms": unused_rooms,
        "scoped_ranking": scoped_ranking,
        "analysis_filter_desc": analysis_filter_desc,
        "shift_counts": shift_counts,
        "block_counts": block_counts,
        "least_used_shift": least_used_shift,
        "least_used_combo": least_used_combo
    }

    professors_list = [u for u in user_rows if u["role"] == "professor"]

    return render_template(
        "admin.html",
        rooms=rooms,
        users=user_rows,
        professors=professors_list,
        blocks=AVAILABLE_BLOCKS,
        floors=AVAILABLE_FLOORS,
        bookings=daily_bookings_rows,
        date_filter=date_filter,
        analysis_shift=analysis_shift,
        analysis_block=analysis_block,
        analysis_floor=analysis_floor,
        it_tickets=ticket_rows,
        analytics=analytics,
        notifications=admin_notifications,
        unread_count=admin_unread_count,
        sent_alerts=sent_alerts,
        audit_logs=audit_logs
    )


@app.route("/admin/import_template/<template_type>", methods=["GET"])
@admin_required
def download_import_template(template_type):
    """Dynamically generates a downloadable .xlsx import template in memory."""
    wb = Workbook()
    ws = wb.active

    if template_type == "users":
        ws.title = "Users Template"
        headers = ["name", "username", "password", "role"]
        examples = [
            ["Prof. Robert Taylor", "202601", "prof123", "professor"],
            ["Prof. Emily Clark", "202602", "prof123", "professor"],
        ]
        filename = "import_template_users.xlsx"
    elif template_type == "rooms":
        ws.title = "Rooms Template"
        headers = ["name", "block", "capacity", "pc_specs", "wifi", "resources"]
        examples = [
            ["Lab 104", "Blue Block", 35, "High (Core i7 / 16GB RAM / SSD)", "Excellent (Wired + Wi-Fi)", "VS Code, PyCharm, MySQL, Docker"],
            ["Room 205", "Red Block", 45, "No computers (Lecture Room)", "Good (Wi-Fi 5GHz)", "4K Projector, Air Conditioning, Whiteboard"],
        ]
        filename = "import_template_rooms.xlsx"
    else:
        flash("Invalid template type.", "error")
        return redirect(url_for("admin_panel"))

    fill_header = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = fill_header
        cell.font = font_header

    for row_data in examples:
        ws.append(row_data)

    for col_idx, header_text in enumerate(headers, start=1):
        max_len = max([len(header_text)] + [len(str(r[col_idx - 1])) for r in examples])
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 5, 45)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return Response(
        output.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )


@app.route("/admin/bulk_import", methods=["POST"])
@admin_required
def bulk_import():
    """Processes batch uploads of users or rooms, skips duplicates, and logs an audit entry."""
    import_type = request.form.get("import_type", "").strip()
    uploaded_file = request.files.get("file")

    if not uploaded_file or not uploaded_file.filename:
        flash("Please select an .xlsx or .csv file to import.", "error")
        return redirect(url_for("admin_panel"))

    try:
        headers, data = read_spreadsheet_rows(uploaded_file)
    except Exception as exc:
        flash(f"Error reading spreadsheet: {exc}", "error")
        return redirect(url_for("admin_panel"))

    inserted = 0
    duplicates = 0
    errors = []

    with get_db() as conn:
        if import_type == "users":
            # Maps column indices while accepting common header synonyms
            idx_name = next((i for i, c in enumerate(headers) if c in ("name", "professor", "user", "fullname")), None)
            idx_user = next((i for i, c in enumerate(headers) if c in ("username", "login", "id", "registration")), None)
            idx_pass = next((i for i, c in enumerate(headers) if c in ("password", "pass", "senha")), None)
            idx_role = next((i for i, c in enumerate(headers) if c in ("role", "type", "profile")), None)

            if idx_name is None or idx_user is None or idx_pass is None:
                flash("Invalid user headers. Required columns: name, username (or id), password.", "error")
                return redirect(url_for("admin_panel"))

            for row_num, row in enumerate(data, start=2):
                name = row[idx_name].strip() if idx_name < len(row) else ""
                username_u = row[idx_user].strip() if idx_user < len(row) else ""
                password_u = row[idx_pass].strip() if idx_pass < len(row) else ""
                role_raw = normalize_text(row[idx_role]) if (idx_role is not None and idx_role < len(row)) else "professor"
                role_u = "admin" if role_raw in ("admin", "administrator") else "professor"

                if not all([name, username_u, password_u]):
                    errors.append(f"Row {row_num}: blank name, username, or password.")
                    continue

                try:
                    conn.execute(
                        "INSERT INTO users (username, password, name, role) VALUES (?, ?, ?, ?)",
                        (username_u, password_u, name, role_u)
                    )
                    inserted += 1
                except sqlite3.IntegrityError:
                    # UNIQUE(username) violated: skip duplicate without aborting the batch
                    duplicates += 1

            log_audit(
                conn,
                "Bulk Import",
                "User Batch Import",
                f"File '{uploaded_file.filename}': {inserted} added, {duplicates} duplicate(s) skipped, {len(errors)} error(s)."
            )

        elif import_type == "rooms":
            idx_name = next((i for i, c in enumerate(headers) if c in ("name", "room", "roomname")), None)
            idx_block = next((i for i, c in enumerate(headers) if c in ("block", "building")), None)
            idx_cap = next((i for i, c in enumerate(headers) if c in ("capacity", "seats")), None)
            idx_hw = next((i for i, c in enumerate(headers) if c in ("pcspecs", "hardware", "computers")), None)
            idx_wifi = next((i for i, c in enumerate(headers) if c in ("wifi", "network", "internet")), None)
            idx_res = next((i for i, c in enumerate(headers) if c in ("resources", "software", "equipment")), None)

            if None in (idx_name, idx_block, idx_cap, idx_hw, idx_wifi):
                flash("Invalid room headers. Required columns: name, block, capacity, pc_specs (or hardware), wifi.", "error")
                return redirect(url_for("admin_panel"))

            for row_num, row in enumerate(data, start=2):
                name_r = row[idx_name].strip() if idx_name < len(row) else ""
                raw_block = row[idx_block].strip() if idx_block < len(row) else ""
                raw_cap = row[idx_cap].strip() if idx_cap < len(row) else ""
                hw_r = row[idx_hw].strip() if idx_hw < len(row) else ""
                wifi_r = row[idx_wifi].strip() if idx_wifi < len(row) else ""
                raw_res = row[idx_res].strip() if (idx_res is not None and idx_res < len(row)) else ""

                block_r = normalize_import_block(raw_block)
                floor_r = get_floor(name_r)

                if not all([name_r, block_r, raw_cap, hw_r, wifi_r]):
                    errors.append(f"Row {row_num}: missing required fields or invalid block ('{raw_block}').")
                    continue

                if not floor_r:
                    errors.append(f"Row {row_num}: invalid numbering in '{name_r}' (use 1-99, 100-199, or 200-299).")
                    continue

                try:
                    cap_int = int(float(raw_cap))
                    if cap_int <= 0:
                        raise ValueError()
                except ValueError:
                    errors.append(f"Row {row_num}: invalid capacity ('{raw_cap}').")
                    continue

                resource_list = [r.strip() for r in re.split(r"[,;]", raw_res) if r.strip()]

                try:
                    conn.execute(
                        "INSERT INTO rooms (name, block, capacity, pc_specs, wifi, resources) VALUES (?, ?, ?, ?, ?, ?)",
                        (name_r, block_r, cap_int, hw_r, wifi_r, json.dumps(resource_list, ensure_ascii=False))
                    )
                    inserted += 1
                except sqlite3.IntegrityError:
                    duplicates += 1

            log_audit(
                conn,
                "Bulk Import",
                "Room Batch Import",
                f"File '{uploaded_file.filename}': {inserted} added, {duplicates} duplicate(s) skipped, {len(errors)} error(s)."
            )
        else:
            flash("Invalid import type.", "error")
            return redirect(url_for("admin_panel"))

    summary = f"Import complete: {inserted} record(s) added"
    if duplicates:
        summary += f" • {duplicates} duplicate(s) skipped"
    if errors:
        error_details = " | ".join(errors[:3])
        if len(errors) > 3:
            error_details += f" (+{len(errors) - 3} more error(s))"
        flash(f"{summary} • {len(errors)} row(s) with errors: {error_details}", "error" if inserted == 0 else "success")
    else:
        flash(f"{summary} successfully!", "success")

    return redirect(url_for("admin_panel"))


@app.route("/admin/send_alert", methods=["POST"])
@admin_required
def send_alert():
    """Sends broadcast ('ALL') or individual announcements via the Notification Center."""
    recipient = request.form.get("recipient", "ALL").strip()
    title = request.form.get("title", "").strip()
    message = request.form.get("message", "").strip()

    if not title or not message:
        flash("Please enter both a title and a message for the alert.", "error")
        return redirect(url_for("admin_panel"))

    target_txt = "all professors" if recipient == "ALL" else f"ID {recipient}"

    with get_db() as conn:
        log_notification(conn, recipient, "admin_notice", f"📢 {title}", message)
        log_audit(
            conn,
            "Communication",
            "Announcement / Alert Sent",
            f"Sent alert '{title}' to {target_txt}."
        )

    flash(f"Alert sent successfully to {target_txt}!", "success")
    return redirect(url_for("admin_panel"))


@app.route("/admin/export_report", methods=["GET"])
@admin_required
def export_report():
    """Generates a 4-sheet Excel report: Usage/Idleness, Bookings, IT Tickets, and Audit Logs."""
    with get_db() as conn:
        room_rows = conn.execute("SELECT * FROM rooms ORDER BY name, block").fetchall()
        booking_rows = conn.execute("""
            SELECT b.*, r.name AS room_name, r.block AS room_block
            FROM bookings b
            JOIN rooms r ON r.id = b.room_id
            ORDER BY b.date ASC, r.name ASC
        """).fetchall()
        ticket_rows = conn.execute("""
            SELECT t.*, r.name AS room_name, r.block AS room_block
            FROM it_tickets t
            JOIN rooms r ON r.id = t.room_id
            ORDER BY t.id DESC
        """).fetchall()
        log_rows = conn.execute("SELECT * FROM audit_logs ORDER BY id DESC").fetchall()

    count_by_room = {r["id"]: 0 for r in room_rows}
    for b in booking_rows:
        if b["room_id"] in count_by_room:
            count_by_room[b["room_id"]] += 1

    total_all = len(booking_rows)
    wb = Workbook()

    # Sheet 1: Usage & Idleness
    ws_usage = wb.active
    ws_usage.title = "Usage & Idleness Metrics"
    headers_usage = ["Room", "Block", "Floor", "Capacity", "Status", "Total Bookings", "Share %", "Hardware", "Wi-Fi"]
    rows_usage = []
    sorted_rooms = sorted(room_rows, key=lambda r: (-count_by_room.get(r["id"], 0), r["name"]))
    for r in sorted_rooms:
        count = count_by_room.get(r["id"], 0)
        pct = f"{round((count / total_all) * 100, 1)}%" if total_all > 0 else "0.0%"
        status_txt = f"Under Maintenance ({r['maintenance_reason']})" if r["under_maintenance"] else "Active"
        rows_usage.append([
            r["name"],
            r["block"],
            get_floor(r["name"]) or "Ground Floor",
            r["capacity"],
            status_txt,
            count,
            pct,
            r["pc_specs"],
            r["wifi"]
        ])
    populate_excel_sheet(ws_usage, "OVERALL ROOM USAGE & IDLENESS REPORT", headers_usage, rows_usage)

    # Sheet 2: Complete Booking History
    ws_bookings = wb.create_sheet(title="Complete Booking History")
    headers_bookings = ["Date", "Weekday", "Room", "Block", "Shift", "Schedule", "Professor", "ID", "Subject"]
    rows_bookings = []
    for b in booking_rows:
        d_obj = parse_iso_date(b["date"])
        rows_bookings.append([
            format_date_us(d_obj),
            WEEKDAY_NAMES[d_obj.weekday()],
            b["room_name"],
            b["room_block"],
            b["shift"],
            b["schedule_label"],
            b["professor_name"],
            b["professor_id"],
            b["subject"]
        ])
    populate_excel_sheet(ws_bookings, "COMPLETE ROOM BOOKING HISTORY", headers_bookings, rows_bookings)

    # Sheet 3: IT Support Tickets
    ws_it = wb.create_sheet(title="IT Support Tickets")
    headers_it = ["Date", "Room", "Block", "Type", "Request / Issue", "Details", "Professor", "ID", "Status"]
    rows_it = []
    for t in ticket_rows:
        rows_it.append([
            t["created_at"],
            t["room_name"],
            t["room_block"],
            t["ticket_type"],
            t["title"],
            t["description"],
            t["professor_name"],
            t["professor_id"],
            t["status"]
        ])
    populate_excel_sheet(ws_it, "IT SUPPORT TICKETS & SOFTWARE REQUESTS", headers_it, rows_it)

    # Sheet 4: Audit Logs
    ws_logs = wb.create_sheet(title="System Audit Logs")
    headers_logs = ["Timestamp", "Actor", "ID / Username", "Category", "Action", "Details"]
    rows_logs = [
        [l["timestamp"], l["actor_name"], l["actor_username"], l["category"], l["action"], l["details"]]
        for l in log_rows
    ]
    populate_excel_sheet(ws_logs, "SYSTEM AUDIT TRAIL LOGS", headers_logs, rows_logs)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    filename = f"rooms_report_{date.today().isoformat()}.xlsx"

    return Response(
        output.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )


@app.route("/admin/room_maintenance/<int:room_id>", methods=["POST"])
@admin_required
def room_maintenance(room_id):
    """Restricts or releases a room and automatically notifies professors with upcoming bookings there."""
    action = request.form.get("action", "restrict")
    reason = request.form.get("maintenance_reason", "").strip()

    with get_db() as conn:
        room = conn.execute("SELECT name, block FROM rooms WHERE id = ?", (room_id,)).fetchone()
        if not room:
            flash("Room not found.", "error")
            return redirect(url_for("admin_panel"))

        affected_bookings = conn.execute(
            "SELECT * FROM bookings WHERE room_id = ? AND date >= ? ORDER BY date ASC",
            (room_id, date.today().isoformat())
        ).fetchall()

        if action == "release":
            conn.execute(
                "UPDATE rooms SET under_maintenance = 0, maintenance_reason = '' WHERE id = ?",
                (room_id,)
            )
            notified_profs = set()
            for b in affected_bookings:
                prof_id = b["professor_id"]
                if prof_id not in notified_profs:
                    notified_profs.add(prof_id)
                    log_notification(
                        conn,
                        prof_id,
                        "admin_notice",
                        f"✅ Room Released: {room['name']} ({room['block']})",
                        f"Maintenance in {room['name']} ({room['block']}) is complete and the room is available again for your classes."
                    )
            log_audit(
                conn,
                "Maintenance / IT",
                "Room Released",
                f"Room '{room['name']} ({room['block']})' released for general use."
            )
            flash(f"'{room['name']} — {room['block']}' released for bookings!", "success")
        else:
            final_reason = reason or "Technical maintenance / hardware upgrade by IT"
            conn.execute(
                "UPDATE rooms SET under_maintenance = 1, maintenance_reason = ? WHERE id = ?",
                (final_reason, room_id)
            )
            for b in affected_bookings:
                d_us = format_date_us(parse_iso_date(b["date"]))
                log_notification(
                    conn,
                    b["professor_id"],
                    "maintenance",
                    f"⚠️ Room Restricted: {room['name']} ({room['block']})",
                    (
                        f"{room['name']} ({room['block']}), where you scheduled '{b['subject']}' "
                        f"on {d_us} ({b['schedule_label']}), has been restricted. Reason: {final_reason}."
                    )
                )
            log_audit(
                conn,
                "Maintenance / IT",
                "Room Restricted",
                f"Room '{room['name']} ({room['block']})' restricted. Reason: {final_reason}. Future bookings affected: {len(affected_bookings)}."
            )

            extra_notice = f" ({len(affected_bookings)} affected booking(s) notified to professors)" if affected_bookings else ""
            flash(f"'{room['name']} — {room['block']}' marked as Under Maintenance{extra_notice}.", "success")

    return redirect(url_for("admin_panel"))


@app.route("/admin/new_user", methods=["POST"])
@admin_required
def new_user():
    """Manually registers a new professor or administrator."""
    name = request.form.get("name", "").strip()
    username = request.form.get("username", "").strip()
    password = request.form.get("password", "").strip()
    role = request.form.get("role", "professor").strip()

    if role not in ("professor", "admin"):
        role = "professor"

    if not all([name, username, password]):
        flash("Please fill in Full Name, ID/Username, and Password to register the user.", "error")
        return redirect(url_for("admin_panel"))

    try:
        with get_db() as conn:
            conn.execute(
                "INSERT INTO users (username, password, name, role) VALUES (?, ?, ?, ?)",
                (username, password, name, role)
            )
            log_audit(
                conn,
                "Users",
                "User Created",
                f"Created user '{name}' (ID/Username: {username}, Role: {role})."
            )
        role_label = "Administrator" if role == "admin" else "Professor"
        flash(f"{role_label} '{name}' (ID/Username: {username}) registered successfully!", "success")
    except sqlite3.IntegrityError:
        flash(f"A user with ID/username '{username}' already exists.", "error")

    return redirect(url_for("admin_panel"))


@app.route("/admin/delete_user/<int:user_id>", methods=["POST"])
@admin_required
def delete_user(user_id):
    """Deletes a user while protecting the root 'admin' account and the active session."""
    with get_db() as conn:
        user = conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
        if not user:
            return redirect(url_for("admin_panel"))

        if user["username"] == "admin" or user["id"] == session.get("user_id"):
            flash("Cannot remove the root administrator or the currently logged-in user.", "error")
            return redirect(url_for("admin_panel"))

        conn.execute("DELETE FROM users WHERE id = ?", (user_id,))
        log_audit(
            conn,
            "Users",
            "User Deleted",
            f"Removed user '{user['name']}' (ID/Username: {user['username']}, Role: {user['role']})."
        )
        flash(f"User '{user['name']}' removed.", "success")

    return redirect(url_for("admin_panel"))


@app.route("/admin/ticket_status/<int:ticket_id>", methods=["POST"])
@admin_required
def update_it_ticket(ticket_id):
    """Marks an IT ticket as 'Resolved' (notifying the professor) or deletes it."""
    action = request.form.get("action", "resolve")
    with get_db() as conn:
        ticket = conn.execute("""
            SELECT t.*, r.name AS room_name, r.block AS room_block
            FROM it_tickets t
            JOIN rooms r ON r.id = t.room_id
            WHERE t.id = ?
        """, (ticket_id,)).fetchone()

        if action == "delete":
            conn.execute("DELETE FROM it_tickets WHERE id = ?", (ticket_id,))
            if ticket:
                log_audit(
                    conn,
                    "Maintenance / IT",
                    "IT Ticket Deleted",
                    f"Removed ticket #{ticket_id} ('{ticket['title']}') for {ticket['room_name']}."
                )
            flash("Ticket removed.", "success")
        else:
            conn.execute("UPDATE it_tickets SET status = 'Resolved' WHERE id = ?", (ticket_id,))
            if ticket:
                log_notification(
                    conn,
                    ticket["professor_id"],
                    "admin_notice",
                    f"🛠️ IT Ticket Resolved — {ticket['room_name']}",
                    f"Your request '{ticket['title']}' for {ticket['room_name']} ({ticket['room_block']}) has been completed by the IT team."
                )
                log_audit(
                    conn,
                    "Maintenance / IT",
                    "IT Ticket Resolved",
                    f"Marked ticket #{ticket_id} ('{ticket['title']}') in {ticket['room_name']} as resolved."
                )
            flash("Ticket marked as Resolved!", "success")
    return redirect(url_for("admin_panel"))


@app.route("/admin/new_room", methods=["POST"])
@admin_required
def new_room():
    """Creates a new room after validating room numbering (1-99, 100-199, 200-299)."""
    name = request.form.get("name", "").strip()
    block = request.form.get("block", "").strip()
    capacity = request.form.get("capacity", type=int)
    pc_specs = request.form.get("pc_specs", "").strip()
    wifi = request.form.get("wifi", "").strip()
    resources_text = request.form.get("resources", "").strip()

    resource_list = [item.strip() for item in resources_text.split(",") if item.strip()]

    if not all([name, block, capacity, pc_specs, wifi]):
        flash("Please fill in all required fields for the new room.", "error")
        return redirect(url_for("admin_panel"))

    floor = get_floor(name)
    if not floor:
        flash("Invalid room number! Use 1-99 for Ground Floor (e.g., Room 2), 100-199 for 1st Floor (e.g., Room 101), or 200-299 for 2nd Floor (e.g., Lab 201).", "error")
        return redirect(url_for("admin_panel"))

    try:
        with get_db() as conn:
            conn.execute(
                "INSERT INTO rooms (name, block, capacity, pc_specs, wifi, resources) VALUES (?, ?, ?, ?, ?, ?)",
                (name, block, capacity, pc_specs, wifi, json.dumps(resource_list, ensure_ascii=False))
            )
            log_audit(
                conn,
                "Rooms",
                "Room Created",
                f"Created room '{name} — {block}' ({floor}, capacity {capacity})."
            )
        flash(f"'{name} — {block} ({floor})' registered successfully!", "success")
    except sqlite3.IntegrityError:
        flash(f"'{name}' is already registered in '{block}'.", "error")

    return redirect(url_for("admin_panel"))


@app.route("/admin/edit_room/<int:room_id>", methods=["POST"])
@admin_required
def edit_room(room_id):
    """Updates structural details of an existing room."""
    name = request.form.get("name", "").strip()
    block = request.form.get("block", "").strip()
    capacity = request.form.get("capacity", type=int)
    pc_specs = request.form.get("pc_specs", "").strip()
    wifi = request.form.get("wifi", "").strip()

    floor = get_floor(name)
    if not floor:
        flash("Invalid room number! Use 1-99 (Ground Floor), 100-199 (1st Floor), or 200-299 (2nd Floor).", "error")
        return redirect(url_for("admin_panel"))

    if name and block and capacity and pc_specs and wifi:
        try:
            with get_db() as conn:
                conn.execute(
                    "UPDATE rooms SET name = ?, block = ?, capacity = ?, pc_specs = ?, wifi = ? WHERE id = ?",
                    (name, block, capacity, pc_specs, wifi, room_id)
                )
                log_audit(
                    conn,
                    "Rooms",
                    "Room Updated",
                    f"Updated room ID #{room_id} to '{name} — {block}' (cap. {capacity})."
                )
            flash(f"'{name} — {block} ({floor})' updated!", "success")
        except sqlite3.IntegrityError:
            flash(f"Another room named '{name}' already exists in '{block}'.", "error")

    return redirect(url_for("admin_panel"))


@app.route("/admin/delete_room/<int:room_id>", methods=["POST"])
@admin_required
def delete_room(room_id):
    """Deletes a room and purges linked bookings and tickets to prevent orphaned records."""
    with get_db() as conn:
        room = conn.execute("SELECT name, block FROM rooms WHERE id = ?", (room_id,)).fetchone()
        conn.execute("DELETE FROM bookings WHERE room_id = ?", (room_id,))
        conn.execute("DELETE FROM it_tickets WHERE room_id = ?", (room_id,))
        conn.execute("DELETE FROM rooms WHERE id = ?", (room_id,))
        if room:
            log_audit(
                conn,
                "Rooms",
                "Room Deleted",
                f"Deleted room '{room['name']} — {room['block']}' and all associated bookings."
            )
    flash("Room and its bookings were removed.", "success")
    return redirect(url_for("admin_panel"))


@app.route("/admin/add_resource/<int:room_id>", methods=["POST"])
@admin_required
def add_resource(room_id):
    """Reads the JSON software list for a room, appends the new item, and saves it back as JSON."""
    new_item = request.form.get("new_item", "").strip()
    if new_item:
        with get_db() as conn:
            row = conn.execute("SELECT name, block, resources FROM rooms WHERE id = ?", (room_id,)).fetchone()
            if row:
                resources = json.loads(row["resources"])
                if new_item not in resources:
                    resources.append(new_item)
                    conn.execute(
                        "UPDATE rooms SET resources = ? WHERE id = ?",
                        (json.dumps(resources, ensure_ascii=False), room_id)
                    )
                    log_audit(
                        conn,
                        "Rooms",
                        "Software/Resource Added",
                        f"Added '{new_item}' to {row['name']} ({row['block']})."
                    )
                    flash(f"'{new_item}' added!", "success")
    return redirect(url_for("admin_panel"))


@app.route("/admin/remove_resource/<int:room_id>", methods=["POST"])
@admin_required
def remove_resource(room_id):
    """Removes a specific software item from a room's JSON resource list."""
    item_to_remove = request.form.get("item", "").strip()
    with get_db() as conn:
        row = conn.execute("SELECT name, block, resources FROM rooms WHERE id = ?", (room_id,)).fetchone()
        if row:
            resources = json.loads(row["resources"])
            if item_to_remove in resources:
                resources.remove(item_to_remove)
                conn.execute(
                    "UPDATE rooms SET resources = ? WHERE id = ?",
                    (json.dumps(resources, ensure_ascii=False), room_id)
                )
                log_audit(
                    conn,
                    "Rooms",
                    "Software/Resource Removed",
                    f"Removed '{item_to_remove}' from {row['name']} ({row['block']})."
                )
                flash(f"'{item_to_remove}' removed from room.", "success")
    return redirect(url_for("admin_panel"))


# ==============================================================================
# APPLICATION ENTRY POINT
# ==============================================================================
if __name__ == "__main__":
    init_db()
    debug_mode = os.getenv("FLASK_DEBUG", "True").lower() == "true"
    app.run(debug=debug_mode)