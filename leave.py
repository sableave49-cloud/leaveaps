import sys
import os
import re
import shutil
import json
import sqlite3
import hashlib
import configparser
import os
import sqlite3
from PyQt5.Qsci import QsciScintilla, QsciLexerJSON
import random
from tempfile import NamedTemporaryFile
from PyQt5.QtGui import QPixmap, QDesktopServices
from PyQt5.QtCore import Qt, QUrl
from PyQt5.QtWidgets import (
    QWidget, QDialog, QVBoxLayout, QHBoxLayout, QLabel, QMessageBox,
    QFileDialog, QPushButton
)
import subprocess
import sys

from PIL import Image

from typing import Dict, List, Union
from datetime import date, datetime, timedelta
from calendar import monthrange
import random
from PyQt5.QtCore import Qt, QDate, pyqtSignal, QObject, QRect, QTimer, QEvent
from PyQt5.QtGui import QTextCharFormat, QColor, QBrush, QFont, QPainter
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QLabel, QPushButton, QLineEdit, QTextEdit,
    QSpinBox, QDateEdit, QComboBox, QVBoxLayout, QFormLayout, QTabWidget,
    QTableWidget, QTableWidgetItem, QCalendarWidget, QListWidget, QListWidgetItem,
    QMessageBox, QInputDialog, QHeaderView, QAbstractItemView, QScrollArea, 
    QSizePolicy, QHBoxLayout, QDialogButtonBox, QDialog, QCheckBox, QDoubleSpinBox,QGroupBox, QRadioButton,QFileDialog,QButtonGroup
)
import os
from PyQt5.QtWidgets import QLabel, QDialog, QVBoxLayout
from PyQt5.QtGui import QPixmap
from PyQt5.QtCore import Qt

import sqlite3
import random
from datetime import datetime

from PyQt5.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QComboBox, QTextEdit,
    QPushButton, QFileDialog, QMessageBox, QDialog, QInputDialog
)
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtCore import QUrl
import tempfile
import os
import webbrowser
from PIL import Image
import sys
import os
import webbrowser
from pathlib import Path
import tempfile
import subprocess
from PyQt5.QtCore import QSettings
from shutil import copyfile
import xlwings as xw
def hash_password(pw): return hashlib.sha256(pw.encode()).hexdigest()
ROW_META_ROLE = Qt.UserRole + 1  # For storing holiday metadata
def open_file(path):
    """Open a file with the default app (Windows/macOS/Linux)"""
    path = str(Path(path).resolve())  # Convert to absolute path
    if sys.platform == "win32":
        os.startfile(path)
    elif sys.platform == "darwin":
        subprocess.run(["open", path])
    else:  # Linux, BSD, etc.
        subprocess.run(["xdg-open", path])

# Safe path handling
BASE_DIR = Path(__file__).parent if __file__ else Path.cwd()
DB_PATH = BASE_DIR / "leave_data.sqlite"
TEMPLATE_PATH = BASE_DIR / "templates" / "Leave_Application_Form.xlsx"

# Safe PDF/image preview
def open_attachment(blob, is_pdf, parent=None):
    """Preview a PDF/image (works on all OSes)"""
    suffix = ".pdf" if is_pdf else ".png"
    with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tmp:
        tmp.write(blob)
        tmp_path = tmp.name
    webbrowser.open(f"file://{tmp_path}")  # Opens in default viewer
    # Optional: Clean up later
    try:
        os.unlink(tmp_path)
    except:
        pass

def get_dict_diff(old: dict, new: dict) -> dict:
    diff = {}
    for k in new:
        old_val = old.get(k)
        new_val = new[k]
        if str(old_val) != str(new_val):
            diff[k] = [str(old_val), str(new_val)]
    return diff
def log_action(action, performed_by, target_user=None, target_request_id=None, change_summary="", full_diff=None, conn=None):
    if isinstance(full_diff, dict):
        full_diff = json.dumps(full_diff, ensure_ascii=False)

    if conn is None:
        with sqlite3.connect(DB_PATH, timeout=10) as new_conn:
            c = new_conn.cursor()
            c.execute("""
                INSERT INTO LeaveAudit (action, performed_by, target_user, target_request_id, change_summary, full_diff)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (action, performed_by, target_user, target_request_id, change_summary, full_diff))
            new_conn.commit()
    else:
        c = conn.cursor()
        c.execute("""
            INSERT INTO LeaveAudit (action, performed_by, target_user, target_request_id, change_summary, full_diff)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (action, performed_by, target_user, target_request_id, change_summary, full_diff))

def calculate_entitlement(leave_type: str, years_worked: int) -> float:
    lt = leave_type.lower()
    if lt in ["sick leave", "mc"]:
        return 18 if years_worked >= 5 else 12
    elif lt in ["hospital leave", "hospital"]:
        return 60
    elif lt in ["cultivation leave", "修行假"]:
        return 7
    elif lt in ["compassionate leave"]:
        return 14
    elif lt in ["annual leave", "emergency leave"]:
        if years_worked > 10:
            return 19
        elif years_worked > 5:
            return 18
        else:
            return 12
    return 0.0
import webbrowser
from openpyxl import load_workbook
from datetime import datetime
import os
import shutil

def export_leave_to_excel(leave_id):
    import sqlite3
    from re import sub
    from openpyxl.utils import get_column_letter

    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        c = conn.cursor()

        c.execute("SELECT * FROM LeaveRequests WHERE id = ?", (leave_id,))
        leave = c.fetchone()
        if not leave:
            raise ValueError("Leave not found")

        c.execute("SELECT * FROM Users WHERE id = ?", (leave["user_id"],))
        user = c.fetchone()
        if not user:
            raise ValueError("User not found")

    # === Clean Notes ===
    clean_notes = sub(r"\[\d{8}\]\s*", "", leave["notes"] or "")

    # === Leave Type Detection ===
    leave_type = leave["leave_type"]
    type_map = {
        "Annual Leave": 1,
        "Emergency Leave": 2,
        "Working on Off/PH/OT": 3,
        "Medical Leave": 4,
        "Others": 5,
        "修行假": 6,
    }

    mark_col = type_map.get(leave_type, 0)

    # === Calculations ===
    is_basic = leave_type in ["Annual Leave", "Emergency Leave", "Working on Off/PH/OT"]
    cf = int(user["cf_leave"]) if is_basic else 0
    rep = int(user["ReplacementLeave"]) if is_basic else 0
    ent = int(user["TotalLeave"]) if is_basic else 0
    num_days = int(leave["num_days"])

    if leave_type == "Medical Leave":
        current_bal = int(user["SickLeave"])
    elif leave_type == "Cultivation Leave":
        current_bal = int(user["cultivationLeave"])
    elif leave_type == "Hospital Leave":
        current_bal = int(user["hospital_leave"])
    elif leave_type == "MC":
        current_bal = int(user["compassionateLeave"])
    else:
        current_bal = int(user["TotalLeave"])

    bal = cf + rep + ent + num_days if is_basic else current_bal + num_days
    total_leave = cf + rep + ent if is_basic else current_bal

    # === Start Filling ===
    shutil.copyfile(TEMPLATE_PATH, OUTPUT_PATH)
    wb = load_workbook(OUTPUT_PATH)
    ws = wb.active

    ws["D13"] = user["username"] or "-"
    ws["L13"] = f"Tel: {user['phone']}" if user["phone"] else "Tel: -"
    ws["D15"] = user["address"] or "-"
    ws["E31"] = clean_notes
    ws["E33"] = leave["start_date"]
    ws["M31"] = str(num_days)
    ws["E35"] = str(num_days)
    ws["B40"] = leave["timestamp"].split()[0]
    ws["B46"] = datetime.now().strftime("%Y-%m-%d")
    ws["M19"] = str(ent)
    ws["M21"] = str(cf)
    ws["M29"] = str(bal)
    ws["M33"] = str(total_leave)

    # Leave type X mark
    for i in range(1, 7):
        col = f"[t{i}]"
        for row in ws.iter_rows():
            for cell in row:
                if cell.value == col:
                    cell.value = "X" if i == mark_col else ""

    wb.save(OUTPUT_PATH)

    # Optional: Open Excel file
    import subprocess
    try:
        if os.name == "nt":
            os.startfile(OUTPUT_PATH)
        else:
            subprocess.run(["xdg-open", OUTPUT_PATH])   
    except Exception as e:
        print("Cannot open Excel file automatically:", e)


import os
import sys
import json
import configparser

def create_default_config(path="config.ini"):
    if not os.path.exists(path):
        config = configparser.ConfigParser()
        config["database"] = {"path": "leave_data.sqlite"}
        config["files"] = {
            "holidays_json": "holidays.json",
            "output_excel": os.path.join("output", "Filled_Leave_Form.xlsx"),
            "template_path": os.path.join("templates", "Leave_Application_Form.xlsx"),
            "output_path": os.path.join("output", "Filled_Form.xlsx"),
            "icon_path": os.path.join("assets", "Shah-Alam-Buddhist-Society-150x150.png")
        }
        with open(path, "w", encoding="utf-8") as f:
            config.write(f)
        print(f"Created default {path} ✨")

def ensure_config_files():
    create_default_holidays()
    create_default_config()

# --- Constants ---
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_PATH = os.path.join(BASE_DIR, 'config.ini')
config = configparser.ConfigParser()
config.read(CONFIG_PATH)

# Get all paths from config with fallbacks
DB_PATH = config.get('database', 'path', fallback=os.path.join(BASE_DIR, 'leave_data.sqlite'))
HOLIDAYS_JSON = config.get('files', 'holidays_json', fallback=os.path.join(BASE_DIR, 'holidays.json'))
ICON_PATH = config.get('files', 'icon_path', fallback=os.path.join(BASE_DIR, 'assets', 'Shah-Alam-Buddhist-Society-150x150.png'))
OUTPUT_EXCEL = config.get('files', 'output_excel', fallback=os.path.join(BASE_DIR, 'output', 'Filled_Leave_Form.xlsx'))
TEMPLATE_PATH = config.get('files', 'template_path', fallback=os.path.join(BASE_DIR, 'templates', 'Leave_Application_Form.xlsx'))
OUTPUT_PATH = config.get('files', 'output_path', fallback=os.path.join(BASE_DIR, 'output', 'Filled_Form.xlsx'))

def create_default_holidays():
    """Now uses the configured HOLIDAYS_JSON path"""
    if not os.path.exists(HOLIDAYS_JSON):
        os.makedirs(os.path.dirname(HOLIDAYS_JSON), exist_ok=True)
        holidays = {
            "2025": {
                "2025-01-01": "New Year's Day"
            },
            "defaults": {}
        }
        with open(HOLIDAYS_JSON, "w", encoding="utf-8") as f:
            json.dump(holidays, f, indent=4)
        print(f"Created default holidays at {HOLIDAYS_JSON} 💖")

def load_holiday_json():
    print(f"Attempting to load from: {HOLIDAYS_JSON}")
    if not os.path.exists(HOLIDAYS_JSON):
        print("File doesn't exist, creating default structure")
        create_default_holidays()
        return {"2025": {}, "defaults": {}}
    
    try:
        with open(HOLIDAYS_JSON, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print(f"Error loading JSON: {e}")
        return {"2025": {}, "defaults": {}}

# Ensure required directories exist
os.makedirs(os.path.join(BASE_DIR, 'output'), exist_ok=True)
os.makedirs(os.path.join(BASE_DIR, 'templates'), exist_ok=True)
os.makedirs(os.path.join(BASE_DIR, 'assets'), exist_ok=True)

# Initialize configuration
ensure_config_files()
    
# Run on import or on app start
if __name__ == "__main__":
    ensure_config_files()

# --- Constants ---
# === App Paths & Constants ===
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_PATH = os.path.join(BASE_DIR, 'config.ini')
HOLIDAYS_JSON = os.path.join(BASE_DIR, "holidays.json")

# === Database Configuration ===
config = configparser.ConfigParser()
config.read(CONFIG_PATH)
DB_PATH = config.get('database', 'path', fallback=os.path.join(BASE_DIR, 'leave_data.sqlite'))

import sqlite3
# Put this somewhere common (top of file or a utils module)
def normalize_leave_type(label: str) -> str:
    """
    Make a UI label comparable: lowercase and strip everything
    after the first Chinese char (or keep English prefix).
    Examples:
      'Annual Leave 年假' -> 'annual leave'
      'MC 病假' -> 'mc'
      'Working on Off/PH/OT 加班/节假日工作' -> 'working on off/ph/ot'
    """
    if not label:
        return ""
    s = label.strip()
    # cut at first CJK char
    for i, ch in enumerate(s):
        if '\u4e00' <= ch <= '\u9fff':
            s = s[:i]
            break
    return s.strip().lower()

# Canonical DB strings you want to store
UI_TO_DB = {
    "annual leave": "Annual Leave",
    "emergency leave": "Emergency Leave",
    "sick leave": "Sick Leave",
    "compassionate leave": "Compassionate Leave",
    "working on off/ph/ot": "Working on Off/PH/OT",
    "hospital leave": "Hospital Leave",
    "maternity leave": "Maternity Leave",
    "cultivation leave": "Cultivation Leave",  # keep as-is
}

def apply_annual_leave_updates():
    today = date.today()

    with sqlite3.connect(DB_PATH) as conn:
        c = conn.cursor()

        # === Init LeaveUpdateLog if needed ===
        c.execute("SELECT last_updated, march_processed FROM LeaveUpdateLog")
        row = c.fetchone()
        if row:
            last_updated = date.fromisoformat(row[0])
            march_transfer_done = bool(row[1])
        else:
            last_updated = date(2000, 1, 1)
            march_transfer_done = False
            c.execute("INSERT INTO LeaveUpdateLog (last_updated, march_processed) VALUES (?, 0)",
                      (last_updated.isoformat(),))

        # === Skip if already updated this month ===
        if last_updated.year == today.year and last_updated.month == today.month:
            print("Leave already updated this month.")
            return

        # === Check yearly reset & March expiry ===
        is_new_year = today.year != last_updated.year
        crossed_march = today.month > 3 and not march_transfer_done

        holidays_data = load_holiday_json()
        current_year = str(today.year)
        month_holidays = {
            datetime.strptime(date_str, "%Y-%m-%d").date()
            for date_str in holidays_data.get(current_year, {})
            if datetime.strptime(date_str, "%Y-%m-%d").month == today.month
        }

        start_month = date(today.year, today.month, 1)
        days_in_month = monthrange(today.year, today.month)[1]

        # === Loop users ===
        c.execute("SELECT id, username, years_worked, TotalLeave, cf_leave FROM Users")
        users = c.fetchall()

        for user_id, username, years_worked, current_total, cf_old in users:
            expired = {}

            # === Reset in new year ===
            if is_new_year:
                c.execute("""
                    SELECT TotalLeave, SickLeave, cultivationLeave,
                           compassionateLeave, hospital_leave,
                           ReplacementLeave, pregnantLeave
                    FROM Users WHERE id = ?
                """, (user_id,))
                t, s, x, comp, hosp, rep, preg = c.fetchone()

                expired = {
                    "TotalLeave": t,
                    "SickLeave": s,
                    "cultivationLeave": x,
                    "compassionateLeave": comp,
                    "hospital_leave": hosp,
                    "ReplacementLeave": rep,
                    "pregnantLeave": preg
                }

                # Reset & top-up logic
                sick_leave = 18 if years_worked > 5 else 14
                cf_new = min(current_total, 5)
                c.execute("""
                    UPDATE Users SET
                        cf_leave = ?, TotalLeave = 0, SickLeave = ?,
                        hospital_leave = 60, cultivationLeave = 7,
                        compassionateLeave = 14, ReplacementLeave = 0, pregnantLeave = 98,
                        years_worked = years_worked + 1
                    WHERE id = ?
                """, (cf_new, sick_leave, user_id))
                current_total = 0
                conn.commit()
                # Audit log
                log_action(
                    action="Yearly Reset",
                    performed_by="System",
                    target_user=user_id,
                    change_summary=f"Expired: {expired}, CF set to {cf_new}, SickLeave set to {sick_leave}",
                    full_diff=expired,
                    conn=conn
                )

            # === Snapshot before March CF clears ===
            if crossed_march:
                expired["cf_leave"] = cf_old
                c.execute("UPDATE Users SET cf_leave = 0 WHERE id = ?", (user_id,))
                conn.commit()
                # Audit log
                log_action(
                    action="March Expiry",
                    performed_by="System",
                    target_user=user_id,
                    change_summary=f"CF leave {cf_old} expired and set to 0",
                    full_diff={"cf_leave": cf_old},
                    conn=conn
                )

            # === Insert into LeaveSnapshots if any expired ===
            if expired:
                cols = ', '.join(['user_id'] + list(expired.keys()))
                placeholders = ', '.join(['?'] * (1 + len(expired)))
                values = [user_id] + list(expired.values())
                c.execute(f"""
                    INSERT INTO LeaveSnapshots ({cols})
                    VALUES ({placeholders})
                """, values)

            # === Monthly Top-up ===
            if years_worked > 10:
                add_total = 1.58334
            elif years_worked > 5:
                add_total = 1.5
            else:
                add_total = 1.0

            new_total = round(current_total + add_total, 2)
            c.execute("UPDATE Users SET TotalLeave = ? WHERE id = ?", (new_total, user_id))
            conn.commit()
            log_action(
                action="Monthly Top-up",
                performed_by="System",
                target_user=user_id,
                change_summary=f"Added {add_total} days. New TotalLeave: {new_total}",
                full_diff={"add_days": add_total, "new_TotalLeave": new_total},
                conn=conn
            )

            # === Bonus for OFF-day holiday ===
            for offset in range(days_in_month):
                day = start_month + timedelta(days=offset)
                if day in month_holidays:
                    rest_days = [r.lower() for r in get_alternating_rest_days(username, day)]
                    if day.strftime("%A").lower() in rest_days:
                        c.execute("UPDATE Users SET TotalLeave = TotalLeave + 1 WHERE id = ?", (user_id,))
                        conn.commit()
                        log_action(
                            action="Bonus Off-Day",
                            performed_by="System",
                            target_user=user_id,
                            change_summary=f"+1 day for holiday on off day ({day})",
                            full_diff={"bonus_day": str(day)},
                            conn=conn
                        )

        # === Finalize log ===
        c.execute("UPDATE LeaveUpdateLog SET last_updated = ?, march_processed = ?",
                  (today.isoformat(), 1 if crossed_march else march_transfer_done))
        conn.commit()




# --- Utility Functions ---
def _deduct_from_column(c, user_id: int, column: str, need: float, sources: list[tuple[str, float]], label: str) -> float:
    c.execute(f"SELECT {column} FROM Users WHERE id = ?", (user_id,))
    available = float(c.fetchone()[0] or 0.0)
    if available <= 0 or need <= 0:
        return need
    use = min(available, need)
    c.execute(f"UPDATE Users SET {column} = {column} - ? WHERE id = ?", (use, user_id))
    sources.append((label, use))
    return need - use

def deduct_annual_leave(c, user_id: int, num_days: float, ref_date: date | None = None) -> str:
    """
    Seasonal priority:
      - Jan–Jun  : cf_leave -> ReplacementLeave -> TotalLeave
      - Jul–Dec  : ReplacementLeave -> cf_leave -> TotalLeave
    Returns a string like: "CF:1.0, Replacement:0.5, Annual:2.0"
    """
    if ref_date is None:
        ref_date = date.today()
    month = ref_date.month
    use_cf_first = month <= 3

    sources: list[tuple[str, float]] = []

    if use_cf_first:
        need = _deduct_from_column(c, user_id, "cf_leave", num_days, sources, "CF")
        need = _deduct_from_column(c, user_id, "ReplacementLeave", need, sources, "Replacement")
        need = _deduct_from_column(c, user_id, "TotalLeave", need, sources, "Annual")
    else:
        need = _deduct_from_column(c, user_id, "ReplacementLeave", num_days, sources, "Replacement")
        need = _deduct_from_column(c, user_id, "cf_leave", need, sources, "CF")
        need = _deduct_from_column(c, user_id, "TotalLeave", need, sources, "Annual")

    if need > 1e-9:
        # Not enough balance – you probably want to rollback / show error before calling this.
        raise ValueError(f"Insufficient annual/emergency leave balance. Short by {need:.2f} day(s).")

    return ", ".join(f"{src}:{amt:.1f}" for src, amt in sources)

def refund_annual_leave(c, user_id: int, leave_source: str):
    """

    """
    if not leave_source:
        return
    parts = [p.strip() for p in leave_source.split(",") if p.strip()]
    for part in parts:
        if ":" not in part:
            continue
        src, amt = part.split(":")
        amt = float(amt)
        if src == "CF":
            c.execute("UPDATE Users SET cf_leave = cf_leave + ? WHERE id = ?", (amt, user_id))
        elif src == "Replacement":
            c.execute("UPDATE Users SET ReplacementLeave = ReplacementLeave + ? WHERE id = ?", (amt, user_id))
        elif src == "Annual":
            c.execute("UPDATE Users SET TotalLeave = TotalLeave + ? WHERE id = ?", (amt, user_id))
def verify_login(login_name: str, password: str) -> dict | None:
    """Authenticate user with login_name and password, return a full user dict."""
    pwd_hash = hashlib.sha256(password.encode()).hexdigest()

    with sqlite3.connect(DB_PATH) as conn:
        c = conn.cursor()

        # Try to login
        c.execute("""
            SELECT
                id, username, login_name, password_hash, role,
                address, phone, rest_days_odd, rest_days_even,
                TotalLeave, SickLeave, cultivationLeave,
                hospital_leave, compassionateLeave, years_worked,
                cf_leave, expired
            FROM Users
            WHERE login_name = ?
        """, (login_name,))
        row = c.fetchone()

        if row and pwd_hash == row[3]:
            return {
                'id': row[0],
                'username': row[1] or '',
                'login_name': row[2] or '',
                'role': row[4] or 'user',
                'address': row[5] or '',
                'phone': row[6] or '',
                'rest_days_odd': row[7] or '',
                'rest_days_even': row[8] or '',
                'TotalLeave': row[9] or 0.0,
                'SickLeave': row[10] or 0,
                'cultivationLeave': row[11] or 0.0,
                'hospital_leave': row[12] or 0,
                'compassionateLeave': row[13] or 0,
                'years_worked': row[14] or 0,
                'cf_leave': row[15] or 0.0,
                'expired': row[16] or 0.0,
            }

        # Ensure default admin exists (do this once)
        c.execute("SELECT 1 FROM Users WHERE username = 'admin' OR login_name = 'admin'")
        if not c.fetchone():
            password_hash = hashlib.sha256('admin'.encode()).hexdigest()
            c.execute("""
                INSERT INTO Users (username, login_name, password_hash, role)
                VALUES (?, ?, ?, ?)
            """, ('admin', 'admin', password_hash, 'admin'))
            
            conn.commit()
            print("Default admin user created with username 'admin' and password 'admin'")
            return {
                'id': row[0],
                'username': row[1] or '',
                'login_name': row[2] or '',
                'role': row[4] or 'user',
                'address': row[5] or '',
                'phone': row[6] or '',
                'rest_days_odd': row[7] or '',
                'rest_days_even': row[8] or '',
                'TotalLeave': row[9] or 0.0,
                'SickLeave': row[10] or 0,
                'cultivationLeave': row[11] or 0.0,
                'hospital_leave': row[12] or 0,
                'compassionateLeave': row[13] or 0,
                'years_worked': row[14] or 0,
                'cf_leave': row[15] or 0.0,
                'expired': row[16] or 0.0,
            }
    return None



def get_alternating_rest_days(username: str, target_date: date) -> list[str]:
    """Return rest days (like ['Saturday', 'Sunday']) for the user based on odd/even weeks."""
    with sqlite3.connect(DB_PATH) as conn:
        c = conn.cursor()
        c.execute("SELECT rest_days_odd, rest_days_even FROM Users WHERE username = ?", (username,))
        row = c.fetchone()


    if not row:
        print(f"[DEBUG] No rest days found for {username}")
        return []

    rest_days_odd, rest_days_even = row or ("", "")
    week_num = target_date.isocalendar()[1]
    rest_days = rest_days_odd if week_num % 2 == 1 else rest_days_even
    return [r.strip().lower() for r in (rest_days or "").split(",") if r.strip()]


def init_db():
    """Initialize database tables if they don't exist."""
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute('''
            CREATE TABLE IF NOT EXISTS Users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT CHECK(role IN ('user','admin')) NOT NULL DEFAULT 'user',
                address TEXT,
                phone TEXT,
                rest_days_odd TEXT,
                rest_days_even TEXT,
                TotalLeave INTEGER DEFAULT 0,
                login_name TEXT
            )
        ''')
        conn.execute('''
            CREATE TABLE IF NOT EXISTS LeaveRequests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                leave_type TEXT NOT NULL,
                start_date TEXT NOT NULL,
                num_days INTEGER NOT NULL,
                notes TEXT,
                status TEXT DEFAULT 'Pending',
                timestamp DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY(user_id) REFERENCES Users(id)
            )
        ''')
        conn.execute('''
            CREATE TABLE IF NOT EXISTS LeaveUpdateLog (
                last_updated TEXT
            )
        ''')


# === Main Application Windows ===

from datetime import datetime  # make sure this is at the top
class MyLeaveTab(QWidget):
    def __init__(self, user, shared_signal):
        super().__init__()
        self.user = user
        self.shared_signal = shared_signal
        self.shared_signal.leave_deleted.connect(self.load_user_leaves)

        # === Main Layout ===
        layout = QVBoxLayout()
        layout.setContentsMargins(15, 15, 15, 15)

        # === Table Setup ===
        self.headers = [
            "ID", "Leave Type", "Date", "Bal", "Taken", "Status", "Notes",
            "Replacement", "Ent", "C/F", "Earned", "Expired", "Proof"
        ]

        self.request_table = QTableWidget()
        self.request_table.setColumnCount(len(self.headers))
        self.request_table.setHorizontalHeaderLabels(self.headers)
        self.request_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.request_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.request_table.setAlternatingRowColors(True)
        self.request_table.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.request_table.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.request_table.setSortingEnabled(True)

        self.request_table.setStyleSheet("""
            QTableWidget::item { padding: 4px; }
            QTableWidget { gridline-color: #ccc; }
        """)
        font = self.request_table.font()
        font.setPointSize(14)
        self.request_table.setFont(font)
        self.request_table.verticalHeader().setDefaultSectionSize(28)

        header = self.request_table.horizontalHeader()

        # Fit most columns to content
        fit_columns = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]  # All except Notes (6) and Proof (12)
        for col in fit_columns:
            header.setSectionResizeMode(col, QHeaderView.ResizeToContents)

        # Let "Notes" stretch and take up remaining free space
        notes_col = self.headers.index("Notes")
        header.setSectionResizeMode(notes_col, QHeaderView.Stretch)

        # Make "Proof" a fixed small size (icon/pdf clip), e.g. 80px wide
        proof_col = self.headers.index("Proof")
        header.setSectionResizeMode(proof_col, QHeaderView.Fixed)
        self.request_table.setColumnWidth(proof_col, 80)



        layout.addWidget(self.request_table)

        # === Delete Button ===
# Create horizontal layout for buttons
        button_layout = QHBoxLayout()

        self.print_btn = QPushButton("Export to Excel")
        self.print_btn.clicked.connect(self.print_selected_leave)
        button_layout.addWidget(self.print_btn, alignment=Qt.AlignLeft)

        self.report_btn = QPushButton("Generate Monthly Report")
        self.report_btn.clicked.connect(self.prompt_monthly_report)
        button_layout.addWidget(self.report_btn, alignment=Qt.AlignCenter)

        self.delete_button = QPushButton("Delete Selected Pending Request 删除选中")
        self.delete_button.clicked.connect(self.delete_selected)
        button_layout.addWidget(self.delete_button, alignment=Qt.AlignRight)

        # Add the horizontal button layout to the main layout
        layout.addLayout(button_layout)


        self.setLayout(layout)
        self.load_user_leaves()
    def highlight_notes_with_codes(self, table, notes_column_name="Notes"):
        from collections import defaultdict

        pattern = re.compile(r"\[(\d{8})\]")
        code_to_rows = defaultdict(list)

        # Find index of the notes column
        headers = [
            table.horizontalHeaderItem(i).text().strip().lower()
            for i in range(table.columnCount())
        ]
        try:
            col_index = headers.index(notes_column_name.strip().lower())
        except ValueError:
            print("❌ Notes column not found.")
            return

        # Collect rows grouped by 6-digit code
        for row in range(table.rowCount()):
            item = table.item(row, col_index)
            if item:
                match = pattern.search(item.text())
                if match:
                    code = match.group(1)
                    code_to_rows[code].append(row)

        # Apply alternating background color only to the Notes cells
        colors = [QColor("#ffd59e"), QColor("#b0b0b0")]
        for i, (code, rows) in enumerate(code_to_rows.items()):
            color = colors[i % len(colors)]
            for row in rows:
                note_cell = table.item(row, col_index)
                if note_cell:
                    note_cell.setBackground(color)

    def prompt_monthly_report(self):
        from PyQt5.QtWidgets import QInputDialog

        # Prompt for year
        print("Prompting for year...")
        year, ok1 = QInputDialog.getInt(self, "Report Year", "Enter year:", QDate.currentDate().year(), 2000, 2100)
        print("Year selected:", year, "OK:", ok1)
        if not ok1:
            return

        print("Prompting for month...")
        month, ok2 = QInputDialog.getInt(self, "Report Month", "Enter month (1-12):", QDate.currentDate().month(), 1, 12)
        if not ok2:
            return

        self.generate_monthly_report(year, month)
    def generate_monthly_report(self, year: int, month: int):
        from openpyxl import load_workbook
        from pathlib import Path

        # Paths
        base_dir = Path(__file__).resolve().parent
        template_path = base_dir / "MonthlyTemplate.xlsx"
        base_output_name = f"MonthlyReport_{year}-{month:02d}"
        output_template = base_dir / f"{base_output_name}.xlsx"

        if not template_path.exists():
            QMessageBox.warning(self, "Missing Template", f"Template not found:\n{template_path}")
            return

        # --- Load user & leave data ---
        user_id = self.user['id']
        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()

            c.execute("""
                SELECT years_worked, TotalLeave, cf_leave, 
                    ReplacementLeave, SickLeave, cultivationLeave, 
                    compassionateLeave, hospital_leave
                FROM Users WHERE id = ?
            """, (user_id,))
            u = c.fetchone()
            if not u:
                QMessageBox.warning(self, "Error", "User not found in DB.")
                return

            years_worked, total_leave, cf_leave, \
            rep_leave, sick, xiuxing, compassion, hospital = u
            current_total = total_leave + cf_leave + rep_leave

            # Leave rows for the month
            c.execute("""
                SELECT id, start_date, leave_type, num_days, status, notes, replacement_leave, bal, timestamp
                FROM LeaveRequests
                WHERE user_id = ?
                AND strftime('%Y', start_date) = ?
                AND strftime('%m', start_date) = ?
                AND status = 'Approved'
                ORDER BY start_date ASC
            """, (user_id, str(year), f"{month:02d}"))

            rows = c.fetchall()

        # --- Generate reports in chunks of 28 ---
        CHUNK_SIZE = 28
        total_chunks = (len(rows) + CHUNK_SIZE - 1) // CHUNK_SIZE

        for chunk_index in range(total_chunks):
            chunk_rows = rows[chunk_index * CHUNK_SIZE:(chunk_index + 1) * CHUNK_SIZE]

            # Load fresh template
            wb = load_workbook(template_path)
            ws = wb.active

            # Set title
            ws["A1"] = f"Monthly Report : {year}-{month:02d}"

            filled_placeholders = set()

            for i, row in enumerate(chunk_rows, start=1):
                leave_id, start_date, leave_type, num_days, status, notes, rep, bal, ts = row
                if bal is None or 0.0:
                    bal = self.calculate_bal(leave_type, years_worked, num_days)
                expired = self.calculate_expired(leave_type)
                ent = self.calculate_entitlement(leave_type, years_worked, current_total)
                earn = self.calculate_earned(leave_type, years_worked, current_total)

                # Replace placeholders
                replacements = {
                    f"[leave{i}]": leave_type,
                    f"[date{i}]": start_date,
                    f"[bal{i}]": f"{bal:.2f}",
                    f"[no{i}]": f"{num_days:.2f}",
                    f"[not{i}]": notes or "-",
                    f"[rep{i}]": rep or "-",
                    f"[ent{i}]": f"{ent:.2f}",
                    f"[cf{i}]": f"{cf_leave:.2f}" if leave_type.lower() in ["emergency leave", "annual leave"] else "-",
                    f"[earn{i}]": f"{earn:.2f}",
                    f"[exp{i}]": f"{expired:.2f}"
                }

                filled_placeholders.update(replacements.keys())

                for row in ws.iter_rows():
                    for cell in row:
                        if cell.value in replacements:
                            cell.value = replacements[cell.value]

            # --- Remove unused placeholders ---
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("[") and cell.value.endswith("]"):
                        if cell.value not in filled_placeholders:
                            cell.value = ""

            # Save file
            suffix = "" if chunk_index == 0 else f"_{chunk_index + 1}"
            output_path = base_dir / f"{base_output_name}{suffix}.xlsx"
            wb.save(output_path)
            if sys.platform.startswith("win"):
                os.startfile(str(output_path))
            elif sys.platform.startswith("darwin"):  # macOS
                subprocess.run(["open", str(output_path)])
            else:  # Assume Linux or other Unix
                subprocess.run(["xdg-open", str(output_path)])
        QMessageBox.information(self, "Done", f"Monthly report saved to {total_chunks} file(s).")
        
    def calculate_bal(self, leave_type: str, user_id: int, subtract_days: float = 0.0) -> float:
        """
        Return the current balance for the leave_type from Users.<column>.
        Optionally subtract `subtract_days` (e.g. show the balance *after* taking this request).

        For leave types that use "TotalLeave", we sum:
            TotalLeave + cf_leave + ReplacementLeave
        """
        norm = normalize_leave_type(leave_type)

        col_map = {
            "sick leave": "SickLeave",
            "annual leave": "TotalLeave",
            "emergency leave": "TotalLeave",
            "compassionate leave": "compassionateLeave",
            "hospital leave": "hospital_leave",
            "maternity leave": "pregnantLeave",
            "cultivation leave": "cultivationLeave",
            "working on off/ph/ot": "TotalLeave",
        }

        column = col_map.get(norm)
        if not column:
            return 0.0

        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()

            if column == "TotalLeave":
                # Combined calculation
                c.execute("""
                    SELECT 
                        COALESCE(TotalLeave, 0) + COALESCE(cf_leave, 0) + COALESCE(ReplacementLeave, 0)
                    FROM Users
                    WHERE id = ?
                """, (user_id,))
            else:
                c.execute(f"SELECT COALESCE({column}, 0) FROM Users WHERE id = ?", (user_id,))

            row = c.fetchone()
            current_balance = float(row[0] or 0.0) if row else 0.0

        bal = current_balance - float(subtract_days or 0.0)
        return round(bal, 2)



                
    def calculate_expired(self, leave_type: str) -> float:
        leave_type_norm = leave_type.lower().strip()

        try:
            with sqlite3.connect(DB_PATH) as conn:
                c = conn.cursor()

                if leave_type_norm in ("annual leave", "emergency leave"):
                    # Annual/Emergency → combined value from snapshot
                    c.execute("""
                        SELECT TotalLeave, ReplacementLeave, cf_leave
                        FROM LeaveSnapshots
                        WHERE user_id = ?
                        ORDER BY id DESC
                        LIMIT 1
                    """, (self.user['id'],))
                    row = c.fetchone()
                    if row:
                        total_leave, replacement_leave, cf_leave = [
                            float(v) if v is not None else 0.0 for v in row
                        ]
                        return total_leave + replacement_leave + cf_leave
                    return 0.0
                else:
                    # Single column lookup for other leave types
                    db_col = UI_TO_DB.get(leave_type_norm)
                    if not db_col:
                        return 0.0  # Unknown or unsupported leave type

                    c.execute(f"""
                        SELECT {db_col}
                        FROM LeaveSnapshots
                        WHERE user_id = ?
                        ORDER BY id DESC
                        LIMIT 1
                    """, (self.user['id'],))
                    row = c.fetchone()
                    return float(row[0]) if row and row[0] is not None else 0.0

        except Exception as e:
            print(f"Error retrieving snapshot: {e}")
            return 0.0



        

    def print_selected_leave(self):
        selected_row = self.request_table.currentRow()
        if selected_row < 0:
            QMessageBox.warning(self, "Warning", "Please select a leave request to export.")
            return
        try:
            item = self.request_table.item(selected_row, 0)  # ID column
            leave_id = int(item.text())
            export_leave_to_excel(leave_id)
            QMessageBox.information(self, "Exported", "Leave form exported as excel successfully.")
        except Exception as e:
            import traceback
            print(traceback.format_exc())
            QMessageBox.critical(self, "Error", f"Could not export as excel;:\n{e}")

    def load_user_leaves(self):
        from PyQt5.QtGui import QPixmap, QIcon
        from PyQt5.QtCore import Qt

        self.request_table.setRowCount(0)

        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()

            # Fetch balances
            c.execute("""
                SELECT years_worked, TotalLeave, cf_leave, expired, 
                    ReplacementLeave, SickLeave, cultivationLeave, compassionateLeave, hospital_leave
                FROM Users WHERE id = ?
            """, (self.user['id'],))
            row = c.fetchone() or (0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0)
            (years_worked, total_leave, cf_leave, expired,
            replacement_leave, sick_leave, xiuxing_leave, compassionateLeave, hospital_leave) = row

            current_total = total_leave + replacement_leave + cf_leave

            # Fetch leave records including attachment
            c.execute("""
                SELECT id, start_date, leave_type, num_days, status, notes, replacement_leave, attachment_image
                FROM LeaveRequests
                WHERE user_id = ?
                ORDER BY timestamp ASC
            """, (self.user['id'],))
            data = c.fetchall()

        self.request_table.setRowCount(len(data))

        for row_idx, (leave_id, start_date, leave_type, num_days, status, notes, replacement, attachment_image) in enumerate(data):
            # Calculate balances
            balance = self.calculate_bal(leave_type, self.user['id'], num_days)
            entitlement = self.calculate_entitlement(leave_type, years_worked, current_total)
            earned = self.calculate_earned(leave_type, years_worked, current_total)

            # Fill normal columns
            row_data = [
                str(leave_id),
                leave_type,
                start_date,
                f"{balance:.2f}",
                f"{num_days:.2f}",
                status,
                notes or "",
                replacement or "",
                f"{entitlement:.2f}",
                f"{cf_leave:.2f}" if leave_type in ["Emergency Leave", "Working on Off Day", "Annual Leave"] else "",
                f"{earned:.2f}",
                f"{expired:.2f}"
            ]

            for col_idx, value in enumerate(row_data):
                item = QTableWidgetItem(str(value))
                item.setTextAlignment(Qt.AlignCenter)
                self.request_table.setItem(row_idx, col_idx, item)

            proof_col = len(row_data)

            if attachment_image:
                if isinstance(attachment_image, str):
                    import base64
                    try:
                        attachment_image = base64.b64decode(attachment_image)
                    except Exception:
                        attachment_image = attachment_image.encode("latin1")

                # === Detect PDF vs Image ===
                if attachment_image[:4] == b"%PDF":
                    label = QLabel("📎")
                    label.setAlignment(Qt.AlignCenter)
                    label.setCursor(Qt.PointingHandCursor)

                    def open_pdf(blob=attachment_image):
                        import tempfile, webbrowser
                        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
                            tmp.write(blob)
                            tmp_path = tmp.name
                        webbrowser.open(tmp_path)

                    label.mousePressEvent = lambda event, fn=open_pdf: fn()
                    self.request_table.setCellWidget(row_idx, proof_col, label)

                else:
                    pixmap = QPixmap()
                    if pixmap.loadFromData(attachment_image):
                        thumbnail = pixmap.scaled(40, 40, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                        icon = QIcon(thumbnail)
                        img_item = QTableWidgetItem()
                        img_item.setIcon(icon)
                        img_item.setData(Qt.UserRole, pixmap)  # store full pixmap
                        img_item.setTextAlignment(Qt.AlignCenter)
                        self.request_table.setItem(row_idx, proof_col, img_item)
                    else:
                        self.request_table.setItem(row_idx, proof_col, QTableWidgetItem("Invalid Proof"))
            else:
                self.request_table.setItem(row_idx, proof_col, QTableWidgetItem("No Proof"))
            # Row coloring based on status
            if status == "Approved":
                bg = QColor("#D4F8E8")
            elif status == "Rejected":
                bg = QColor("#FAD4D4")
            else:
                bg = QColor("#FFFACD")

            for col_idx in range(proof_col + 1):
                item = self.request_table.item(row_idx, col_idx)
                if not item:
                    # If the cell has only a widget (e.g. PDF 📎), insert an empty item to color the row
                    item = QTableWidgetItem()
                    self.request_table.setItem(row_idx, col_idx, item)
                item.setBackground(bg)

        self.request_table.viewport().update()
        self.highlight_notes_with_codes(self.request_table)

        # Connect double click to open image
        self.request_table.cellDoubleClicked.connect(self.open_full_image)

    def open_full_image(self, row, column):
        item = self.request_table.item(row, column)
        if not item:
            return
        pixmap = item.data(Qt.UserRole)
        if isinstance(pixmap, QPixmap):
            from PyQt5.QtWidgets import QLabel, QDialog, QVBoxLayout
            dlg = QDialog(self)
            dlg.setWindowTitle("Proof Image")
            lbl = QLabel()
            lbl.setPixmap(pixmap.scaledToWidth(600, Qt.SmoothTransformation))
            layout = QVBoxLayout(dlg)
            layout.addWidget(lbl)
            dlg.exec_()




    def _normalize_leave_key(self, leave_type: str) -> str:
        return (leave_type or "").strip().lower()

    def _type_to_column(self, key: str) -> str:
        mapping = {
            "annual leave": "TotalLeave",
            "emergency leave": "TotalLeave",
            "totalleave": "TotalLeave",
            "mc": "SickLeave",
            "medical leave": "SickLeave",
            "sick leave": "SickLeave",
            "修行假": "cultivationLeave",
            "cultivationLeave": "cultivationLeave",
            "compassionate leave": "compassionateLeave",
            "bingjialeave": "compassionateLeave",
            "hospital leave": "hospital_leave",
            "replacementleave": "ReplacementLeave",
            "replacement": "ReplacementLeave",
            "cfleave": "cf_leave",
            "carry forward": "cf_leave",
            "carryforward": "cf_leave",
        }
        return mapping.get(key, "")

    def _get_user_column(self, col_name: str) -> float:
        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()
            c.execute(f"SELECT {col_name} FROM Users WHERE id = ?", (self.user['id'],))
            val = c.fetchone()
            return float(val[0]) if val and val[0] is not None else 0.0

    def calculate_entitlement(self, leave_type: str, years_worked: int, current_total: float = 0.0) -> float:
        lt = leave_type.lower()
        if lt in ["sick leave", "mc"]:
            return 18 if years_worked >= 5 else 12
        elif lt in ["hospital leave", "hospital"]:
            return 60
        elif lt in ["cultivationLeave", "Cultivation Leave"]:
            return 7
        elif lt in ["Compassionate leave"]:
            return 14
        elif lt in ["annual leave", "emergency leave"]:
            if years_worked > 10:
                return 19
            elif years_worked > 5:
                return 18
            else:
                return 12
        return 0.0

    def calculate_earned(self, leave_type: str, years_worked: int, current_total: float = 0.0) -> float:
        lt = leave_type.lower()
        if lt in ["annual leave", "emergency leave"]:
            entitlement = self.calculate_entitlement(leave_type, years_worked, current_total)
            current_month = datetime.now().month
            return round((current_month / 12) * entitlement, 2)
        return 0

    def delete_selected(self):
        selected = self.request_table.currentRow()
        if selected < 0:
            QMessageBox.warning(self, "No Selection 无选择", "Please select a row. 请选择一行。")
            return
        self.load_user_leaves()


        status = self.request_table.item(selected, 5).text()
        if status != "Pending":
            QMessageBox.information(self, "Cannot Delete 无法删除", "Only pending requests can be deleted. 只能删除待处理申请。")
            return

        leave_id = int(self.request_table.item(selected, 0).text())
        leave_type = self.request_table.item(selected, 1).text()
        num_days = self.request_table.item(selected, 4).text()

        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("""
            DELETE FROM LeaveRequests WHERE id = ? AND user_id = ?
        """, (leave_id, self.user['id']))
        conn.commit()
        conn.close()

        QMessageBox.information(self, "Deleted 已删除", "Leave request deleted. 请假申请已删除。")
        self.load_user_leaves()
        self.shared_signal.emit_all()





            
class SharedSignalEmitter(QObject):
    leave_updated = pyqtSignal()
    profile_updated = pyqtSignal()
    calendar_updated = pyqtSignal()
    leave_deleted = pyqtSignal()
    user_updated = pyqtSignal()

    def emit_all(self):
        import traceback
        print("emit_all called from:")
        traceback.print_stack()
        self.user_updated.emit()
        print("📢 Emitting all UI update signals")
        self.leave_updated.emit()
        self.profile_updated.emit()
        self.calendar_updated.emit()
        self.leave_deleted.emit()

class CalendarTab(QWidget):
    def __init__(self, user, shared_signal):
        super().__init__()
        self.shared_signal = shared_signal


        self.shared_signal.calendar_updated.connect(self.refresh_all)

        self.holidays_data = load_holiday_json()

        layout = QVBoxLayout(self)

        # --- user picker ---
        self.user_dropdown = QComboBox()
        self.user_dropdown.currentIndexChanged.connect(self.update_calendar)
        layout.addWidget(self.user_dropdown)

        # --- calendar widget ---
        self.calendar = CustomCalendar()
        self.calendar.currentPageChanged.connect(self.update_calendar)
        layout.addWidget(self.calendar)

        # map username -> id (so we can keep track on refresh)
        self.users = {}

        self.load_users()       # initial fill
        self.update_calendar()  # initial paint

    # -------------------------------------------------
    # Public refresh entry-point (signal target)
    # -------------------------------------------------
    def refresh_all(self):
        """
        Called whenever shared_signal.calendar_updated fires.
        We reload users (preserving selection if possible) and repaint the calendar.
        """
        # remember current selection
        old_username = self.user_dropdown.currentText()
        old_year = self.calendar.yearShown()
        old_month = self.calendar.monthShown()

        self.load_users(old_username=old_username)
        # restore year/month if possible
        self.calendar.setCurrentPage(old_year, old_month)
        self.update_calendar()

    # -------------------------------------------------
    # Users
    # -------------------------------------------------
    def load_users(self, old_username: str = None):
        """(Re)load the dropdown with users; try to keep the previously selected name."""
        self.user_dropdown.blockSignals(True)
        self.user_dropdown.clear()
        self.users.clear()

        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()
            c.execute("SELECT username, id FROM Users ORDER BY username")
            rows = c.fetchall()

        for username, user_id in rows:
            self.user_dropdown.addItem(username)
            self.users[username] = user_id

        # try to restore previous selection
        if old_username and old_username in self.users:
            idx = self.user_dropdown.findText(old_username)
            if idx >= 0:
                self.user_dropdown.setCurrentIndex(idx)
        elif self.user_dropdown.count() > 0:
            self.user_dropdown.setCurrentIndex(0)

        self.user_dropdown.blockSignals(False)

    # -------------------------------------------------
    # Painting
    # -------------------------------------------------
    def update_calendar(self):
        username = self.user_dropdown.currentText()
        if not username:
            return

        year = self.calendar.yearShown()
        self.holidays_data = load_holiday_json()

        self.apply_calendar_labels(username, self.holidays_data, year)
        self.calendar.updateCells()

    def apply_calendar_labels(self, username, holiday_dict, selected_year):
        """
        Same logic you already had, but wrapped here.
        If you already replaced this with the “no text, just colors” version,
        keep that; otherwise this works as-is.
        """
        from datetime import datetime, timedelta, date as Date, timedelta as Delta

        self.calendar.extra_labels.clear()
        self.calendar.holiday_dates.clear()
        self.calendar.off_days.clear()
        self.calendar.setVerticalHeaderFormat(QCalendarWidget.NoVerticalHeader)

        label_map = {}
        year_str = str(selected_year)

        # --- Holidays
        all_holidays = dict(holiday_dict.get(year_str, {}))
        all_holidays.update({
            f"{year_str}-{md}": name
            for md, name in holiday_dict.get("defaults", {}).items()
        })
        for date_str in all_holidays:
            try:
                d = datetime.strptime(date_str, "%Y-%m-%d").date()
                if d.year == selected_year:
                    qd = QDate(d.year, d.month, d.day)
                    self.calendar.holiday_dates.add(qd)
            except Exception as e:
                print(f"[DEBUG] Holiday parse error {date_str}: {e}")

        # --- Approved leaves
        approved_leaves = []
        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()
            c.execute("""
                SELECT lr.start_date, lr.num_days, lr.leave_type 
                FROM LeaveRequests lr
                JOIN Users u ON lr.user_id = u.id
                WHERE u.username = ? AND lr.status = "Approved"
            """, (username,))
            approved_leaves = c.fetchall()

        for start, num_days, leave_type in approved_leaves:
            try:
                start_date = datetime.strptime(start, "%Y-%m-%d").date()
                remaining = float(num_days)
                day_offset = 0
                while remaining > 0:
                    d = start_date + timedelta(days=day_offset)
                    span_amount = min(1.0, remaining)
                    if d.year == selected_year:
                        qd = QDate(d.year, d.month, d.day)
                        label = f"{leave_type} ({span_amount:.1f}d)"
                        if qd in label_map:
                            label_map[qd] += " / " + label
                        else:
                            label_map[qd] = label
                    remaining -= span_amount
                    day_offset += 1
            except Exception as e:
                print(f"[DEBUG] Leave parse error {start}: {e}")

        # --- OFF days
        for i in range(366):
            try:
                d = Date(selected_year, 1, 1) + Delta(days=i)
                if d.year != selected_year:
                    continue
                day_name = d.strftime("%A").lower()
                rest_days = [r.lower() for r in get_alternating_rest_days(username, d)]
                if day_name in rest_days:
                    qd = QDate(d.year, d.month, d.day)
                    self.calendar.off_days.add(qd)
            except Exception as e:
                print(f"[DEBUG] OFF-day check error: {e}")

        # --- Push labels into calendar (if your CustomCalendar uses them)
        for qd, text in label_map.items():
            self.calendar.extra_labels[qd] = text

        self.calendar.update()




class CustomCalendar(QCalendarWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.extra_labels = {}     # QDate -> str
        self.holiday_dates = set() # QDate
        self.off_days = set()      # QDate

    def paintCell(self, painter, rect, date):
        painter.save()
        super().paintCell(painter, rect, date)
            # Custom font setup
        font = QFont()
        font.setPointSize(7)
        font.setBold(True)

        # Grid padding setup
        margin = 2
        grid_w = rect.width() // 2
        grid_h = rect.height() // 2
            # 🟩 OFF day background
            
        if date in self.off_days:
            off_color = QColor("#D0F5C8")
            off_color.setAlpha(120)
            painter.setBrush(QBrush(off_color))  # light green
            painter.setPen(Qt.NoPen)
            painter.drawRect(rect)

        # 🌸 HOLIDAY background
        if date in self.holiday_dates:
            holiday_color = QColor("#FFE6F0")
            holiday_color.setAlpha(120)
            painter.setBrush(QBrush(holiday_color))
            painter.setPen(Qt.NoPen)
            painter.drawRect(rect)

        painter.restore()



        if date in self.extra_labels:
            painter.save()
            painter.setFont(font)
            painter.setPen(QColor("blue"))
            label_text = self.extra_labels[date].split(" / ")[0]
            painter.drawText(
                QRect(rect.left() + margin, rect.top() + margin, rect.width() - 2 * margin, grid_h - margin),
                Qt.AlignCenter | Qt.AlignTop,
                label_text
            )
            painter.restore()

        # Bottom-left: OFF
        if date in self.off_days:
            painter.save()
            painter.setFont(font)
            painter.setPen(QColor("#228B22"))  # forest green
            painter.drawText(
                QRect(rect.left() + margin, rect.top() + grid_h + margin, grid_w - margin, grid_h - margin),
                Qt.AlignLeft | Qt.AlignBottom,
                "OFF"
            )
            painter.restore()

        # Bottom-right: HOLIDAY
        if date in self.holiday_dates:
            painter.save()
            painter.setFont(font)
            painter.setPen(QColor("#D63384"))  # raspberry pink
            painter.drawText(
                QRect(rect.left() + grid_w, rect.top() + grid_h, grid_w - margin, grid_h - margin),
                Qt.AlignRight | Qt.AlignBottom,
                "HOLIDAY"
            )
            painter.restore()


                
    
class LoginWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.setWindowTitle("Leave App - Login")
        layout = QVBoxLayout()
        
        self.login_name_input = QLineEdit()
        self.login_name_input.setPlaceholderText("Login ID (e.g. lengz) 登录ID")

        self.password_input = QLineEdit()
        self.password_input.setPlaceholderText("Password 密码")
        self.password_input.setEchoMode(QLineEdit.Password)

        login_btn = QPushButton("Login 登录")
        login_btn.clicked.connect(self.attempt_login)

        layout.addWidget(QLabel("Login to your account 登录账户"))
        layout.addWidget(self.login_name_input)
        layout.addWidget(self.password_input)
        layout.addWidget(login_btn)
        self.login_name_input.returnPressed.connect(self.password_input.setFocus)
        self.password_input.returnPressed.connect(login_btn.click)

        self.setLayout(layout)

    def attempt_login(self):
        user = verify_login(self.login_name_input.text(), self.password_input.text())
        if user:
            self.main = MainWindow(user)
            self.main.showMaximized()
            self.main.show()
            self.close()
        else:
            QMessageBox.warning(self, "Login Failed", "Invalid login ID or password.")

            

    


class MainWindow(QMainWindow):
    def get_leave_update_prompt(self, user_id):
        apply_annual_leave_updates()

        with sqlite3.connect(DB_PATH) as conn:
            conn.row_factory = sqlite3.Row
            c = conn.cursor()

            # Get user's last seen update
            c.execute("SELECT upd FROM Users WHERE id = ?", (user_id,))
            last_seen = c.fetchone()["upd"]

            # Get system-wide last update
            c.execute("SELECT last_updated FROM LeaveUpdateLog")
            log_row = c.fetchone()
            log_date = log_row["last_updated"] if log_row else None

            # If user hasn't seen the latest update, show them a summary
            if not last_seen or not log_date or last_seen < log_date:
                c.execute("""
                    SELECT TotalLeave, cf_leave, SickLeave, hospital_leave,
                        cultivationLeave, compassionateLeave, ReplacementLeave, pregnantLeave
                    FROM Users WHERE id = ?
                """, (user_id,))
                u = c.fetchone()

                summary = [
                    f"🆕 New Annual Leave: {u['TotalLeave']}",
                    f"📦 Carry Forward: {u['cf_leave']}",
                    f"🩺 Sick Leave: {u['SickLeave']}",
                    f"🏥 Hospital: {u['hospital_leave']}",
                    f"🧘 Cultivation: {u['cultivationLeave']}",
                    f"🧸 Compassionate: {u['compassionateLeave']}",
                    f"♻️ Replacement Leave: {u['ReplacementLeave']}",
                    f"🤰 Pregnant Leave: {u['pregnantLeave']}"
                ]
                return "\n".join(summary)
        return None

    def __init__(self, current_user: dict):
        super().__init__()
        self.current_user = current_user
        self.shared_signal = SharedSignalEmitter()
        summary = self.get_leave_update_prompt(self.current_user['id'])
        if summary:
            QMessageBox.information(self, "📋 Monthly Leave Update", summary)

        self.init_ui()
        try:
            conn = sqlite3.connect(DB_PATH, timeout=5)
            cursor = conn.cursor()
            cursor.execute("UPDATE Users SET upd = ? WHERE id = ?", 
                        (date.today().isoformat(), self.current_user['id']))

            conn.commit()
        finally:
            conn.close()  # Explicitly close connection

    def init_ui(self):
        """Initialize UI components"""
        self.setWindowTitle("Leave Management System")
        self.tab_widget = QTabWidget()
        self.setCentralWidget(self.tab_widget)

        # Add core tabs
        self.tab_widget.addTab(SubmitLeaveTab(self.current_user, self.shared_signal), "Submit Leave 提交请假")
        self.tab_widget.addTab(ProfileTab(self.current_user, self.shared_signal), "My Profile 我的资料")
        self.tab_widget.addTab(MyLeaveTab(self.current_user, self.shared_signal), "My Leave 我的请假")
        self.tab_widget.addTab(CalendarTab(self.current_user, self.shared_signal), "Leave Calendar 请假日历")

        role = self.current_user['role']

        if role in {"it"}:
            # Full admin access
            self.tab_widget.addTab(AdminApprovalTab(self.current_user, self.shared_signal), "Approve Leave")
            self.tab_widget.addTab(AdminUserCreationTab(self.current_user,self.shared_signal), "Create/Edit User")
            self.tab_widget.addTab(AdminEditTab(self.current_user, self.shared_signal), "Edit Leaves")
            self.tab_widget.addTab(HolidayEditorTab(self.current_user, self.shared_signal), "Holiday Editor 节假日编辑器")
            self.tab_widget.addTab(AdminLeaveAuditTab(), "Audit Log")

        elif role == "superadmin" or role.lower().startswith("admin"):
            # Limited admin access: only Approve Leave
            self.tab_widget.addTab(AdminApprovalTab(self.current_user, self.shared_signal), "Approve Leave")




class ReplacementLeaveDialog(QDialog):
    def __init__(self, leave_date_str, step_index=1, max_days=1.0, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Select Replacement Leaves")
        self.resize(600, 400)
        self.leave_date_str = leave_date_str
        self.step_index = step_index

        self.max_days = float(max_days)  # Allow fractional replacement days
        self.selected_dates = {}  # { "2025-07-23": 1.0, ... }

        # --- Main Layout ---
        main_layout = QHBoxLayout(self)

        # Calendar
        self.calendar = QCalendarWidget()
        self.calendar.selectionChanged.connect(self.toggle_date)
        self.calendar.setSelectedDate(QDate.fromString(leave_date_str, "yyyy-MM-dd"))
        main_layout.addWidget(self.calendar, 2)

        # Right side (Table + Total)
        right_layout = QVBoxLayout()

        self.table = QTableWidget(0, 2)
        self.table.setHorizontalHeaderLabels(["Date", "Duration"])
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.table.setEditTriggers(QAbstractItemView.AllEditTriggers)  # Fully editable
        self.table.itemChanged.connect(self.validate_total)
        right_layout.addWidget(self.table, 4)

        self.total_label = QLabel(f"Total Selected: 0.0 / {self.max_days:.2f} days")
        right_layout.addWidget(self.total_label)

        # Buttons
        btn_layout = QHBoxLayout()
        clear_btn = QPushButton("Clear All")
        clear_btn.clicked.connect(self.clear_all_dates)
        btn_layout.addWidget(clear_btn)

        cancel_btn = QPushButton("Cancel")
        cancel_btn.clicked.connect(self.cancel_and_close)
        btn_layout.addWidget(cancel_btn)

        self.confirm_btn = QPushButton("Confirm")
        self.confirm_btn.clicked.connect(self.accept)
        btn_layout.addWidget(self.confirm_btn)

        right_layout.addLayout(btn_layout)
        main_layout.addLayout(right_layout, 3)
        
    def cancel_and_close(self):
        self.selected_dates.clear()  # Clear selected replacements
        self.reject()  # Close the dialog

    # --- 1. Toggle Dates ---
    def toggle_date(self):
        """Add or remove the clicked date in table and calendar highlight."""
        date = self.calendar.selectedDate()
        date_str = date.toString("yyyy-MM-dd")

        if date_str in self.selected_dates:
            del self.selected_dates[date_str]
            fmt = QTextCharFormat()
            fmt.setFontWeight(QFont.Normal)
            fmt.setBackground(Qt.transparent)
        else:
            if len(self.selected_dates) < int(self.max_days) + 2:  # generous len cap
                self.selected_dates[date_str] = 1.0
            fmt = QTextCharFormat()
            fmt.setFontWeight(QFont.Bold)
            fmt.setBackground(Qt.yellow)

        self.calendar.setDateTextFormat(date, fmt)
        self.refresh_table()

        # Auto-focus last added row
        last_row = self.table.rowCount() - 1
        if last_row >= 0:
            self.table.setCurrentCell(last_row, 1)

    # --- 2. Refresh Table ---
    def refresh_table(self):
        self.table.blockSignals(True)
        self.table.setRowCount(0)
        for row_idx, (date_str, duration) in enumerate(self.selected_dates.items()):
            self.table.insertRow(row_idx)

            # Date cell (read-only)
            date_item = QTableWidgetItem(date_str)
            date_item.setFlags(date_item.flags() & ~Qt.ItemIsEditable)
            self.table.setItem(row_idx, 0, date_item)

            # Duration cell (editable)
            duration_item = QTableWidgetItem(f"{duration:.2f}")
            duration_item.setFlags(duration_item.flags() | Qt.ItemIsEditable)
            self.table.setItem(row_idx, 1, duration_item)
        self.table.blockSignals(False)
        self.validate_total()

    # --- 3. Clear All ---
    def clear_all_dates(self):
        self.selected_dates.clear()
        self.calendar.setDateTextFormat(QDate(), QTextCharFormat())  # reset all
        self.refresh_table()

    # --- 4. Validate Total + Confirm Button Control ---
    def validate_total(self):
        """Ensure total replacement days <= max_days."""
        total = 0.0
        for row in range(self.table.rowCount()):
            try:
                val = float(self.table.item(row, 1).text())
                if val <= 0:
                    raise ValueError
                date_str = self.table.item(row, 0).text()
                self.selected_dates[date_str] = val
                total += val
            except ValueError:
                self.table.item(row, 1).setText("1.0")

        self.total_label.setText(f"Total Selected: {total:.2f} / {self.max_days:.2f} days")
        if total > self.max_days:
            self.total_label.setStyleSheet("color: red; font-weight: bold;")
            self.confirm_btn.setEnabled(False)
        else:
            self.total_label.setStyleSheet("")
            self.confirm_btn.setEnabled(True)

    # --- 5. Data Accessors ---
    def get_selected_replacements(self):
        """Return formatted replacement leave string."""
        return ", ".join(f"{d} ({v:.1f}d)" for d, v in self.selected_dates.items())

    def get_selected_data(self):
        """Return raw dictionary of selected dates and durations."""
        return dict(self.selected_dates)

class ClickableLineEdit(QLineEdit):
    doubleClicked = pyqtSignal()

    def mouseDoubleClickEvent(self, event):
        self.doubleClicked.emit()
        super().mouseDoubleClickEvent(event)
class CustomLeaveDateDia(QDialog):
    def __init__(self, user, parent=None):
        super().__init__(parent)
        self.user = user

        self.setWindowTitle("Select Custom Leave Dates")
        self.resize(800, 600)

        # Data storage
        self.selected_dates = {}  # {QDate: float}

        # === Main Layout ===
        layout = QVBoxLayout(self)

        # === Top Section: Calendar + Controls ===
        top_layout = QHBoxLayout()

        # Use CustomCalendar (same as CalendarTab)
        self.calendar = CustomCalendar()
        self.calendar.setGridVisible(True)
        top_layout.addWidget(self.calendar)

        # Controls
        control_layout = QVBoxLayout()
        self.add_button = QPushButton("Add Selected Date")
        self.add_button.clicked.connect(self.add_selected_date)
        control_layout.addWidget(self.add_button)
        top_layout.addLayout(control_layout)
        layout.addLayout(top_layout)

        # === Middle Section: Table for Selected Dates ===
        self.table = QTableWidget(0, 3)  # Date, Duration, Actions
        self.table.setHorizontalHeaderLabels(["Date", "Duration (days)", ""])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table.verticalHeader().setVisible(False)
        layout.addWidget(self.table)

        # === Bottom Buttons ===
        button_layout = QHBoxLayout()
        self.clear_button = QPushButton("Clear All")
        self.clear_button.clicked.connect(self.clear_all)
        button_layout.addWidget(self.clear_button)
        button_layout.addStretch()
        self.done_button = QPushButton("Done")
        self.done_button.clicked.connect(self.handle_done_clicked)
        button_layout.addWidget(self.done_button)
        layout.addLayout(button_layout)

        # Load decorations
        self.decorate_calendar()

    # ==========================
    # Calendar Decorations
    # ==========================
    def decorate_calendar(self):
        """Apply holidays, off days, and approved leave to CustomCalendar."""
        username = self.user["username"]

        # This year & next year
        current_year = self.calendar.selectedDate().year()
        years_to_load = [current_year, current_year + 1]

        self.calendar.extra_labels.clear()
        self.calendar.holiday_dates.clear()
        self.calendar.off_days.clear()

        holidays_data = load_holiday_json()
        label_map = {}

        # --- Holidays ---
        for year in years_to_load:
            all_holidays = dict(holidays_data.get(str(year), {}))
            all_holidays.update({
                f"{year}-{md}": name
                for md, name in holidays_data.get("defaults", {}).items()
            })
            for date_str in all_holidays:
                try:
                    d = datetime.strptime(date_str, "%Y-%m-%d").date()
                    if d.year == year:
                        qd = QDate(d.year, d.month, d.day)
                        self.calendar.holiday_dates.add(qd)
                except Exception as e:
                    print(f"[DEBUG] Holiday parse error {date_str}: {e}")

        # --- Approved Leaves ---
        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()
            c.execute("""
                SELECT lr.start_date, lr.num_days, lr.leave_type 
                FROM LeaveRequests lr
                JOIN Users u ON lr.user_id = u.id
                WHERE u.username = ? AND lr.status = "Approved"
            """, (username,))
            approved_leaves = c.fetchall()

        blue_bg_format = QTextCharFormat()
        blue_bg_format.setBackground(QBrush(QColor("#C7B8EA")))  # Soft blue highlight

        for start, num_days, leave_type in approved_leaves:
            try:
                start_date = datetime.strptime(start, "%Y-%m-%d").date()
                remaining = float(num_days)
                day_offset = 0
                while remaining > 0:
                    d = start_date + timedelta(days=day_offset)
                    if d.year in years_to_load:
                        qd = QDate(d.year, d.month, d.day)
                        self.calendar.setDateTextFormat(qd, blue_bg_format)
                    remaining -= 1.0
                    day_offset += 1
            except Exception as e:
                print(f"[DEBUG] Leave parse error {start}: {e}")

        # --- OFF Days ---
        for year in years_to_load:
            for i in range(366):
                try:
                    d = date(year, 1, 1) + timedelta(days=i)
                    if d.year != year:
                        continue
                    rest_days = [r.lower() for r in get_alternating_rest_days(username, d)]
                    if d.strftime("%A").lower() in rest_days:
                        qd = QDate(d.year, d.month, d.day)
                        self.calendar.off_days.add(qd)
                except Exception as e:
                    print(f"[DEBUG] OFF-day check error: {e}")

        # Apply labels
        for qd, text in label_map.items():
            self.calendar.extra_labels[qd] = text
        self.calendar.updateCells()


    # ==========================
    # Selection Logic
    # ==========================
    def _covered_dates(self, start: QDate, duration: float) -> set[QDate]:
        import math
        days = max(1, math.ceil(duration - 1e-6))
        return {start.addDays(i) for i in range(days)}

    def add_selected_date(self):
        selected_date = self.calendar.selectedDate()
        taken = set()
        for d, dur in self.selected_dates.items():
            taken |= self._covered_dates(d, dur)

        if selected_date in taken:
            QMessageBox.warning(self, "Overlap", "That day’s already covered by another leave.")
            return

        row = self.table.rowCount()
        self.table.insertRow(row)

        # Date column (uneditable)
        date_item = QTableWidgetItem(selected_date.toString("yyyy-MM-dd (ddd)"))
        date_item.setData(Qt.UserRole, selected_date)
        date_item.setFlags(date_item.flags() ^ Qt.ItemIsEditable)
        self.table.setItem(row, 0, date_item)

        # Duration column (editable)
        duration_item = QTableWidgetItem("1.00")
        duration_item.setFlags(duration_item.flags() | Qt.ItemIsEditable)
        self.table.setItem(row, 1, duration_item)

        # Remove button
        remove_btn = QPushButton("❌")
        remove_btn.clicked.connect(lambda _, r=row: self.remove_row(r))
        self.table.setCellWidget(row, 2, remove_btn)

        self.selected_dates[selected_date] = 1.0

    def remove_row(self, row: int):
        date_item = self.table.item(row, 0)
        if date_item:
            start_date = date_item.data(Qt.UserRole)
            self.selected_dates.pop(start_date, None)
        self.table.removeRow(row)

    def clear_all(self):
        self.selected_dates.clear()
        self.table.setRowCount(0)

    def handle_done_clicked(self):
        new_selected_dates = {}
        for row in range(self.table.rowCount()):
            date_item = self.table.item(row, 0)
            dur_item = self.table.item(row, 1)
            if not date_item or not dur_item:
                continue
            start_date = date_item.data(Qt.UserRole)
            try:
                duration = float(dur_item.text())
                if duration <= 0:
                    raise ValueError
            except ValueError:
                QMessageBox.warning(self, "Invalid Duration", f"Row {row + 1} has an invalid duration.")
                return
            new_selected_dates[start_date] = duration

        if self.has_overlapping_leave(self.user["id"], new_selected_dates):
            QMessageBox.warning(self, "Overlap Detected", "Your leave overlaps with an approved request.")
            return

        # Check overlaps within selected dates
        used_days = {}
        for start_date, dur in new_selected_dates.items():
            for day in self._covered_dates(start_date, dur):
                if day in used_days:
                    QMessageBox.warning(
                        self, "Overlap Detected",
                        f"Leave from {start_date.toString('yyyy-MM-dd')} overlaps with {used_days[day].toString('yyyy-MM-dd')}"
                    )
                    return
                used_days[day] = start_date

        self.selected_dates = new_selected_dates
        self.accept()

    def has_overlapping_leave(self, user_id, selected_dates):
        from datetime import datetime, timedelta
        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()
            c.execute("""
                SELECT start_date, num_days
                FROM LeaveRequests
                WHERE user_id = ? AND status = 'Approved'
            """, (user_id,))
            rows = c.fetchall()

        used_dates = set()
        for start, num_days in rows:
            try:
                d = datetime.strptime(start, "%Y-%m-%d").date()
                for i in range(int(num_days)):
                    used_dates.add(d + timedelta(days=i))
                if num_days % 1:  # handle 0.5 days
                    used_dates.add(d + timedelta(days=int(num_days)))
            except Exception as e:
                print(f"⚠️ Error parsing date: {start}, {num_days} → {e}")
                continue

        for date_qdate in selected_dates:
            date_obj = datetime.strptime(date_qdate.toString("yyyy-MM-dd"), "%Y-%m-%d").date()
            if date_obj in used_dates:
                return True
        return False

    def get_selected_dates(self):
        for row in range(self.table.rowCount()):
            date_item = self.table.item(row, 0)
            duration_item = self.table.item(row, 1)
            if date_item and duration_item:
                qdate = date_item.data(Qt.UserRole)
                try:
                    self.selected_dates[qdate] = float(duration_item.text())
                except ValueError:
                    pass
        return self.selected_dates

    def get_selected_dates_str(self):
        return ", ".join(
            f"{qdate.toString('yyyy-MM-dd')} ({duration}d)"
            for qdate, duration in self.get_selected_dates().items()
        )
            
class SubmitLeaveTab(QWidget):
    def __init__(self, user, shared_signal):
        super().__init__()

        self.blob_data = None
        self.shared_signal = shared_signal
        self.user = user

        # === Leave Type Selection ===
        main_container = QWidget()
        form_layout = QFormLayout(main_container)
        form_layout.setLabelAlignment(Qt.AlignRight)

        # === Leave Type ===
        self.leave_type_input = QComboBox()
        self.leave_type_input.addItem("Select Leave Type")
        self.leave_type_input.addItems([
            "Annual Leave 年假", "Emergency Leave 紧急假", "Sick Leave 病假",
            "Compassionate Leave", "Cultivation Leave 修行假", "Working on Off/PH/OT 加班/节假日工作", 
            "Hospital Leave 医院假", "Maternity Leave 产假",
        ])
        self.leave_type_input.currentIndexChanged.connect(self.enable_form_fields)
        form_layout.addRow("Leave Type 请假类型:", self.leave_type_input)


        self.custom_date_widget = CustomLeaveDateDialog(leave_type="", user=self.user)
        self.custom_date_widget.setMaximumHeight(320)  # Restrict height
        self.custom_date_widget.submitted.connect(self.on_leave_selected)
        form_layout.addRow("Custom Date Picker:", self.custom_date_widget)

        # === Display + Advanced mode button in the SAME row ===
        self.custom_date_display = QLineEdit()
        self.custom_date_display.setReadOnly(True)
        today = QDate.currentDate()
        formatted = f"{today.toString('yyyy-MM-dd')} (1.0d)"
        self.custom_date_display.setText(formatted)
        self.custom_date_button = QPushButton("Advanced Mode...")
        self.custom_date_button.clicked.connect(self.open_custom_leave_dialog)

        date_layout = QHBoxLayout()
        date_layout.addWidget(self.custom_date_display)
        date_layout.addWidget(self.custom_date_button)

        form_layout.addRow("Leave Dates:", date_layout)


        # === Notes ===
        self.notes_input = QLineEdit()
        form_layout.addRow("Reason 原因:", self.notes_input)

        # === Image Proof Upload ===
        self.file_button = QPushButton("Attach Image 证明")
        self.file_button.clicked.connect(self.select_image)
        self.file_preview_layout = QHBoxLayout()

        file_row = QVBoxLayout()
        file_row.addWidget(self.file_button)
        file_row.addLayout(self.file_preview_layout)
        form_layout.addRow("Proof of Leave:", file_row)

        if hasattr(self, 'blob_data') and self.blob_data:
            preview = self.create_image_preview(self.blob_data)
            if preview:
                file_row.addWidget(preview)

        # === Submit Button ===
        self.submit_btn = QPushButton("Submit Leave Request 提交请假申请")
        self.submit_btn.clicked.connect(self.submit_request)
        form_layout.addRow("", self.submit_btn)

        # === Notes/Explanation ===
        explanation = QLabel(
            "💡 Usage Notes:\n"
            "- 8 hours = 1 day. 4 hours = 0.5 day leave. 1 hour = 0.125\n"
            "- PDF, PNG, JPG, JPEG, BMP files for proof ONLY.\n"
            "- Working on Off/PH/OT? SKIP replacement empty to save for next time.\n"
        )
        explanation.setWordWrap(True)
        explanation.setStyleSheet("color: gray; font-size: 13px;")
        form_layout.addRow("", explanation)

        # === Wrap with Centering Layout ===
        outer_layout = QVBoxLayout()
        outer_layout.addStretch()
        outer_layout.addWidget(main_container)
        outer_layout.addStretch()

        self.setLayout(outer_layout)

        # === Hook leave type updates ===
        self.leave_type_input.currentTextChanged.connect(self.update_embedded_leave_type)


        # Disable until type picked
        self.notes_input.setEnabled(False)
        self.submit_btn.setEnabled(False)
    def open_custom_leave_dialog(self):
        dlg = CustomLeaveDateDia(user=self.user, parent=self)
        if dlg.exec_() == QDialog.Accepted:
            # Store and display selected dates
            selected_dates_str = dlg.get_selected_dates_str()
            self.custom_date_display.setText(selected_dates_str)
            
            # If you want the actual data in self.selected_dates for later submission:
            self.selected_dates = dlg.get_selected_dates()

    def on_leave_selected(self):
        selected = self.custom_date_widget.get_selected_dates_str()
        self.custom_date_display.setText(selected)

    def update_embedded_leave_type(self, text):
        norm = normalize_leave_type(text)
        leave_type = UI_TO_DB.get(norm, text)
        self.custom_date_widget.adjust_options_by_type(leave_type)

    def open_custom_leave_dialog(self):
        ui_leave_type = self.leave_type_input.currentText()
        norm = normalize_leave_type(ui_leave_type)
        leave_type = UI_TO_DB.get(norm, ui_leave_type)

        dlg = CustomLeaveDateDia(user=self.user, parent=self)

        if dlg.exec_() == QDialog.Accepted:
            # ✅ Get dates from advanced mode
            adv_dates = dlg.get_selected_dates()

            # ✅ Store them in main widget so submit_request sees them
            self.custom_date_widget.selected_dates = adv_dates.copy()

            # ✅ Update the display string for user feedback
            text = ", ".join(
                f"{qdate.toString('yyyy-MM-dd')} ({dur:.1f}d)"
                for qdate, dur in adv_dates.items()
            )
            self.custom_date_display.setText(text)


    def select_image(self):
        from PyQt5.QtWidgets import QFileDialog
        import os

        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Select File",
            "",
            "All Files (*)"
        )
        if not file_path:
            return

        # Validate file size (e.g., 2MB max)
        size_bytes = os.path.getsize(file_path)
        if size_bytes > 2 * 1024 * 1024:
            QMessageBox.warning(self, "Too Large", "File must be smaller than 2MB.")
            return

        # Read and store
        with open(file_path, "rb") as f:
            self.blob_data = f.read()

        # Clear old preview(s)
        while self.file_preview_layout.count():
            item = self.file_preview_layout.takeAt(0)
            widget = item.widget()
            if widget:
                widget.deleteLater()

        # === Preview handling ===
        ext = os.path.splitext(file_path)[1].lower()
        if ext in (".png", ".jpg", ".jpeg", ".bmp"):
            preview = self.create_image_preview(self.blob_data)
        elif ext == ".pdf":
            preview = QLabel("📄 PDF Selected")
            preview.setAlignment(Qt.AlignCenter)
            preview.setStyleSheet("font-size: 14px; font-weight: bold;")
        else:
            QMessageBox.warning(self, "Invalid Format", "Only images and PDFs are supported.")
            return

        if preview:
            self.file_preview_layout.addWidget(preview)


    def upload_proof(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Upload Proof",
            "",
            "All Files (*)"
        )
        if not file_path:
            return

        try:
            ext = os.path.splitext(file_path)[1].lower()

            if ext not in (".png", ".jpg", ".jpeg", ".pdf"):
                QMessageBox.warning(self, "Invalid Format", "Only PNG, JPG, and PDF files are allowed.")
                return

            if ext in (".png", ".jpg", ".jpeg"):
                # ✅ Validate as image
                try:
                    from PIL import Image
                    Image.open(file_path).verify()
                except Exception:
                    QMessageBox.warning(self, "Corrupt Image", "Selected file is not a valid image.")
                    return

            elif ext == ".pdf":
                # ✅ Basic PDF validation (check %PDF header)
                with open(file_path, "rb") as f:
                    start = f.read(4)
                    if start != b"%PDF":
                        QMessageBox.warning(self, "Invalid PDF", "Selected file is not a valid PDF.")
                        return

            # ✅ Save file content to blob_data
            with open(file_path, "rb") as f:
                self.blob_data = f.read()

            QMessageBox.information(self, "Success", f"File '{os.path.basename(file_path)}' attached as proof.")

        except Exception as e:
            QMessageBox.critical(self, "Error", f"Could not load file:\n{e}")

            
    def create_image_preview(self, blob_data):
        pixmap = QPixmap()
        if not pixmap.loadFromData(blob_data):
            QMessageBox.warning(self, "Invalid Image", "Unable to preview image. It may be corrupt or unsupported.")
            return None  # prevent adding None to layout

        thumbnail = pixmap.scaled(80, 80, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        label = QLabel()
        label.setPixmap(thumbnail)
        label.setCursor(Qt.PointingHandCursor)
        label.setStyleSheet("border: 1px solid gray; margin: 5px;")

        def open_full_image():
            dlg = QDialog(self)
            dlg.setWindowTitle("Proof Preview")
            vbox = QVBoxLayout(dlg)
            full_label = QLabel()
            full_pixmap = pixmap.scaledToWidth(400, Qt.SmoothTransformation)
            full_label.setPixmap(full_pixmap)
            vbox.addWidget(full_label)
            dlg.exec_()

        label.mousePressEvent = lambda e: open_full_image()
        return label

    def open_custom_dates_dialog(self):
        ui_leave_type = self.leave_type_input.currentText()
        norm = normalize_leave_type(ui_leave_type)
        leave_type = UI_TO_DB.get(norm, ui_leave_type)
        dialog = CustomLeaveDateDialog(leave_type, user=self.user)
        if dialog.exec_() == QDialog.Accepted:
            self.selected_custom_dates = dialog.get_selected_dates()

    def get_selected_dates_from_display(self):
        return self.custom_date_widget.selected_dates



    def enable_form_fields(self):
        if self.leave_type_input.currentIndex() == 0:
            # Still on "Select Leave Type"
            self.notes_input.setEnabled(False)
            self.submit_btn.setEnabled(False)
        else:
            self.notes_input.setEnabled(True)
            self.submit_btn.setEnabled(True)

    def submit_request(self):
        import math
        from PyQt5.QtCore import QDate
        import sqlite3

        user_id = self.user['id']
        username = self.user['username']
        ui_leave_type = self.leave_type_input.currentText()
        norm = normalize_leave_type(ui_leave_type)
        leave_type_db = UI_TO_DB.get(norm, ui_leave_type)
        notes = self.notes_input.text().strip()

        # ✅ Always pull from main widget’s selected_dates
        selected_dates = self.custom_date_widget.get_selected_dates()
        print("[DEBUG] Raw selected_dates:", selected_dates)

        # Half-day AM/PM handling
        if len(selected_dates) == 1:
            first_date = next(iter(selected_dates))
            duration = selected_dates[first_date]
            period = None
            if isinstance(duration, tuple):
                duration, period = duration
            if duration == 0.5 and period:
                if not notes.startswith("AM") and not notes.startswith("PM"):
                    notes = f"{period}, {notes}"

        code = f"{random.randint(10000000, 99999999)}"
        notes = f"[{code}] {notes.strip()}"

        # === Expand multi-day blocks into individual days ===
        expanded_dates = []
        for qdate, duration in selected_dates.items():
            period = None
            if isinstance(duration, tuple):
                duration, period = duration
            days = int(duration)
            if duration % 1 != 0:  # half-day
                expanded_dates.append((qdate, duration, period))
            else:
                for i in range(days):
                    expanded_dates.append((qdate.addDays(i), 1.0, None))

        print("[DEBUG] Expanded dates before OFF/PH filtering:",
            [(qdate.toString("yyyy-MM-dd"), d, p) for qdate, d, p in expanded_dates])

        # === OFF/PH Filtering for non-WORKING leave types ===
        if norm != "working on off/ph/ot":
            skip_dates = set()
            current_years = {qdate.year() for qdate, _, _ in expanded_dates}  # handle multiple years
            holiday_dict = load_holiday_json()

            for year in current_years:
                year_str = str(year)

                # Holidays
                all_holidays = dict(holiday_dict.get(year_str, {}))
                all_holidays.update({
                    f"{year_str}-{md}": name
                    for md, name in holiday_dict.get("defaults", {}).items()
                })
                for date_str in all_holidays:
                    try:
                        d = datetime.strptime(date_str, "%Y-%m-%d").date()
                        if d.year == year:
                            skip_dates.add(QDate(d.year, d.month, d.day))
                    except Exception as e:
                        print(f"[DEBUG] Holiday parse error {date_str}: {e}")

                # OFF days
                for i in range(366):
                    try:
                        d = date(year, 1, 1) + timedelta(days=i)
                        if d.year != year:
                            continue
                        rest_days = [r.lower() for r in get_alternating_rest_days(username, d)]
                        if d.strftime("%A").lower() in rest_days:
                            skip_dates.add(QDate(d.year, d.month, d.day))
                    except Exception as e:
                        print(f"[DEBUG] OFF-day check error: {e}")

            print("[DEBUG] OFF/PH skip_dates:",
                [d.toString("yyyy-MM-dd") for d in skip_dates])

            # Apply filtering
            removed = []
            filtered_dates = []
            for qdate, duration, period in expanded_dates:
                if qdate not in skip_dates:
                    filtered_dates.append((qdate, duration, period))
                else:
                    removed.append(qdate.toString("yyyy-MM-dd"))

            if removed:
                QMessageBox.information(
                    self, "Skipped Dates",
                    "Date(s) skipped due to OFF/PH"
                )

            expanded_dates = filtered_dates

        # === Final check ===
        if not expanded_dates:
            QMessageBox.warning(self, "No Valid Dates", "No dates remain after OFF/PH filtering.")
            return

        total_days = float(sum(duration for _, duration, _ in expanded_dates))
        print("[DEBUG] Final total_days after filtering:", total_days)

        # === Replacement Dialog for Working on Off/PH/OT ===
        replacement = None
        if norm == "working on off/ph/ot":
            leave_date_str = expanded_dates[0][0].toString("yyyy-MM-dd")
            dlg = ReplacementLeaveDialog(leave_date_str, max_days=total_days, parent=self)
            if dlg.exec_() == QDialog.Accepted:
                replacement = dlg.get_selected_replacements()
            else:
                QMessageBox.warning(self, "Cancelled", "Leave request cancelled")
                return

        # === Insert into DB ===
        # === Insert into DB ===
        try:
            with sqlite3.connect(DB_PATH) as conn:
                c = conn.cursor()

                # Insert main leave(s)
                for qdate, duration, period in expanded_dates:
                    c.execute("""
                        INSERT INTO LeaveRequests
                            (user_id, leave_type, start_date, num_days, status, notes, replacement_leave, attachment_image)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        user_id,
                        leave_type_db,
                        qdate.toString("yyyy-MM-dd"),
                        duration,
                        "Pending",
                        notes,
                        replacement,
                        self.blob_data if hasattr(self, 'blob_data') else None
                    ))

                # Insert replacement as Annual Leave (if any)
                if replacement:
                    import re
                    repl_pattern = re.compile(r"(\d{4}-\d{2}-\d{2}) \(([\d.]+)d\)")
                    matches = repl_pattern.findall(replacement)

                    # Build QDates for filtering
                    repl_expanded = [(QDate.fromString(d, "yyyy-MM-dd"), float(days)) for d, days in matches]

                    # === Apply OFF/PH Filtering (same as earlier) ===
                    skip_dates = set()
                    current_years = {qdate.year() for qdate, _ in repl_expanded}
                    holiday_dict = load_holiday_json()

                    for year in current_years:
                        year_str = str(year)

                        # Holidays
                        all_holidays = dict(holiday_dict.get(year_str, {}))
                        all_holidays.update({
                            f"{year_str}-{md}": name
                            for md, name in holiday_dict.get("defaults", {}).items()
                        })
                        for date_str in all_holidays:
                            try:
                                d = datetime.strptime(date_str, "%Y-%m-%d").date()
                                if d.year == year:
                                    skip_dates.add(QDate(d.year, d.month, d.day))
                            except Exception as e:
                                print(f"[DEBUG] Holiday parse error {date_str}: {e}")

                        # OFF days
                        for i in range(366):
                            try:
                                d = date(year, 1, 1) + timedelta(days=i)
                                if d.year != year:
                                    continue
                                rest_days = [r.lower() for r in get_alternating_rest_days(username, d)]
                                if d.strftime("%A").lower() in rest_days:
                                    skip_dates.add(QDate(d.year, d.month, d.day))
                            except Exception as e:
                                print(f"[DEBUG] OFF-day check error: {e}")

                    # Final filtered list
                    filtered_replacements = []
                    removed = []
                    for qdate, duration in repl_expanded:
                        if qdate not in skip_dates:
                            filtered_replacements.append((qdate, duration))
                        else:
                            removed.append(qdate.toString("yyyy-MM-dd"))

                    if removed:
                        QMessageBox.information(
                            self, "Skipped Replacements",
                            "These replacement dates fall on OFF/PH and were skipped:\n" + "\n".join(removed)
                        )

                    # Insert valid replacements as Annual Leave
                    for qdate, duration in filtered_replacements:
                        c.execute("""
                            INSERT INTO LeaveRequests
                                (user_id, leave_type, start_date, num_days, status, notes, replacement_leave, attachment_image)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                        """, (
                            user_id,
                            "Annual Leave",   # Always Annual Leave
                            qdate.toString("yyyy-MM-dd"),
                            duration,
                            "Pending",
                            notes,            # same code for grouping
                            None,
                            None
                        ))


                conn.commit()

            QMessageBox.information(self, "Success 成功", "Leave request submitted successfully! 请假申请提交成功！")
            self.shared_signal.emit_all()
            self.blob_data = None
            self.extra_files = []

        except Exception as e:
            QMessageBox.critical(self, "Error 错误", f"Could not submit leave request:\n{e}")








class CustomLeaveDateDialog(QWidget):
    submitted = pyqtSignal(dict)

    def __init__(self, leave_type, user, parent=None):
        super().__init__(parent)
        self.user = user
        self.selected_dates = {}
        self.advanced_mode = False
        self.current_leave_type = leave_type

        self.layout = QVBoxLayout(self)

        # === From-To Simple Input ===
        self.from_date = QDateEdit(calendarPopup=True)
        self.to_date = QDateEdit(calendarPopup=True)
        self.from_date.setDate(QDate.currentDate())
        self.to_date.setDate(QDate.currentDate())

        self.duration_mode = QComboBox()
        self.duration_mode.addItems(["Full Day", "Half Day", "Custom"])

        self.am_radio = QRadioButton("AM")
        self.pm_radio = QRadioButton("PM")
        self.am_pm_group = QButtonGroup()
        self.am_pm_group.addButton(self.am_radio)
        self.am_pm_group.addButton(self.pm_radio)
        self.am_radio.setChecked(True)

        self.am_pm_layout = QHBoxLayout()
        self.am_pm_layout.addWidget(self.am_radio)
        self.am_pm_layout.addWidget(self.pm_radio)
        self.am_pm_widget = QWidget()
        self.am_pm_widget.setLayout(self.am_pm_layout)

        self.duration_input = QLineEdit("1.0")
        self.total_duration_label = QLabel("1.0 days")

        self.default_mode_container = QWidget()
        self.default_mode_layout = QFormLayout(self.default_mode_container)
        self.default_mode_layout.addRow("From Date:", self.from_date)
        self.default_mode_layout.addRow("To Date:", self.to_date)
        self.default_mode_layout.addRow("Duration Mode:", self.duration_mode)
        self.default_mode_layout.addRow("AM / PM:", self.am_pm_widget)
        self.default_mode_layout.addRow("Duration:", self.duration_input)
        self.default_mode_layout.addRow("Total Duration:", self.total_duration_label)
        self.layout.addWidget(self.default_mode_container)

        # === Advanced Calendar Mode ===
        self.calendar = CustomCalendar()
        self.calendar.setGridVisible(True)
        self.calendar.setMinimumDate(QDate.currentDate().addYears(-1))
        self.calendar.setMaximumDate(QDate.currentDate().addYears(1))
        self.calendar.installEventFilter(self)
        self.calendar.clicked.connect(self.select_from_calendar)

        self.adv_table = QTableWidget(0, 2)
        self.adv_table.setHorizontalHeaderLabels(["Date", "Duration"])
        self.adv_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.adv_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)

        self.adv_container = QVBoxLayout()
        self.adv_container.addWidget(self.calendar)
        self.adv_container.addWidget(self.adv_table)
        self.layout.addLayout(self.adv_container)

        self.calendar.hide()
        self.adv_table.hide()

        # === Connections ===
        self.from_date.dateChanged.connect(self.emit_change)
        self.to_date.dateChanged.connect(self.emit_change)
        self.duration_mode.currentIndexChanged.connect(self.update_duration_mode_visibility)
        self.duration_mode.currentIndexChanged.connect(self.emit_change)
        self.am_radio.toggled.connect(self.emit_change)
        self.pm_radio.toggled.connect(self.emit_change)
        self.duration_input.textChanged.connect(self.emit_change)

        self.adjust_options_by_type(leave_type)
        self.update_duration_mode_visibility()
        self.from_date.setDate(QDate.currentDate())
        self.to_date.setDate(QDate.currentDate())
        self.duration_mode.setCurrentText("Full Day")
        self.duration_input.setText("1.0")
        self.emit_change()

    def emit_change(self):
        self.update_duration_mode_visibility()
        self.auto_calculate_duration()
        self.update_total_duration()
        self.submit_range()

    def update_duration_mode_visibility(self):
        mode = self.duration_mode.currentText()
        self.am_pm_widget.setVisible(mode == "Half Day")
        self.duration_input.setEnabled(mode == "Custom")
        self.duration_input.setVisible(True)  # Always visible

    def update_total_duration(self):
        start = self.from_date.date()
        end = self.to_date.date()
        days = start.daysTo(end) + 1
        mode = self.duration_mode.currentText()

        if mode == "Half Day":
            total = days * 0.5
        elif mode == "Custom":
            try:
                total = days * float(self.duration_input.text())
            except ValueError:
                total = 0.0
        else:
            total = days * 1.0

        self.total_duration_label.setText(f"{total:.1f} days")

    def auto_calculate_duration(self):
        mode = self.duration_mode.currentText()
        if mode == "Half Day":
            self.duration_input.setText("0.5")
        elif mode == "Full Day":
            self.duration_input.setText("1.0")
        # Custom is user-entered

    def submit_range(self):
        self.selected_dates.clear()
        start = self.from_date.date()
        end = self.to_date.date()
        mode = self.duration_mode.currentText()

        try:
            dur = float(self.duration_input.text())
        except ValueError:
            return

        current = start
        working_dates = []
        while current <= end:
            if not self.is_off_or_holiday(current):
                working_dates.append(current)
            current = current.addDays(1)

        if mode == "Full Day" and working_dates:
            self.selected_dates[working_dates[0]] = (float(len(working_dates)), None)
        elif mode == "Half Day":
            period = "AM" if self.am_radio.isChecked() else "PM"
            for d in working_dates:
                self.selected_dates[d] = (0.5, period)
        elif mode == "Custom":
            for d in working_dates:
                self.selected_dates[d] = (dur, None)

        self.submitted.emit(self.selected_dates)

    def is_off_or_holiday(self, qdate):
        return (
            hasattr(self.calendar, "holiday_dates") and qdate in self.calendar.holiday_dates
        ) or (
            hasattr(self.calendar, "off_days") and qdate in self.calendar.off_days
        )

    def adjust_options_by_type(self, text):
        self.current_leave_type = text
        norm = normalize_leave_type(text)
        restricted = {"sick leave", "hospital leave", "maternity leave", "compassionate leave"}
        is_restricted = norm in restricted

        if is_restricted:
            self.duration_mode.setCurrentText("Full Day")
            self.duration_mode.model().item(1).setEnabled(False)
            self.duration_mode.model().item(2).setEnabled(False)
        else:
            self.duration_mode.model().item(1).setEnabled(True)
            self.duration_mode.model().item(2).setEnabled(True)

        self.am_pm_widget.setVisible(not is_restricted and self.duration_mode.currentText() == "Half Day")
        self.duration_input.setVisible(True)

    def get_selected_dates(self):
        if self.advanced_mode:
            self.selected_dates.clear()
            for row in range(self.adv_table.rowCount()):
                item = self.adv_table.item(row, 0)
                dur_item = self.adv_table.item(row, 1)
                if item and dur_item:
                    qdate = item.data(Qt.UserRole)
                    try:
                        dur = float(dur_item.text())
                        text = item.text()
                        if "AM" in text:
                            period = "AM"
                        elif "PM" in text:
                            period = "PM"
                        else:
                            period = None
                        self.selected_dates[qdate] = (dur, period)
                    except ValueError:
                        continue
        return self.selected_dates

    def get_selected_dates_str(self):
        return ", ".join(
            f"{qdate.toString('yyyy-MM-dd')} ({duration}d{' ' + period if duration == 0.5 and period else ''})"
            for qdate, (duration, period) in self.get_selected_dates().items()
        )

    def select_from_calendar(self, qdate):
        self.from_date.setDate(qdate)
        self.to_date.setDate(qdate)

    def eventFilter(self, source, event):
        if source == self.calendar and event.type() == QEvent.MouseButtonDblClick:
            self.add_calendar_date(self.calendar.selectedDate())
            return True
        return super().eventFilter(source, event)

    def add_calendar_date(self, qdate):
        dlg = QDialog(self)
        dlg.setWindowTitle("Select Duration")
        vbox = QVBoxLayout()
        btn_full = QPushButton("Full Day (1.0)")
        btn_half_am = QPushButton("Half Day (0.5 AM)")
        btn_half_pm = QPushButton("Half Day (0.5 PM)")
        vbox.addWidget(btn_full)
        vbox.addWidget(btn_half_am)
        vbox.addWidget(btn_half_pm)
        dlg.setLayout(vbox)

        def set_full():
            self.insert_table_row(qdate, 1.0, None)
            dlg.accept()

        def set_half_am():
            self.insert_table_row(qdate, 0.5, "AM")
            dlg.accept()

        def set_half_pm():
            self.insert_table_row(qdate, 0.5, "PM")
            dlg.accept()

        btn_full.clicked.connect(set_full)
        btn_half_am.clicked.connect(set_half_am)
        btn_half_pm.clicked.connect(set_half_pm)
        dlg.exec_()

    def insert_table_row(self, qdate, duration, period=None):
        row = self.adv_table.rowCount()
        self.adv_table.insertRow(row)

        label = qdate.toString("yyyy-MM-dd (ddd)")
        if duration == 0.5 and period:
            label += f" ({period})"
        else:
            label += f" ({duration}d)"

        date_item = QTableWidgetItem(label)
        date_item.setData(Qt.UserRole, qdate)
        dur_item = QTableWidgetItem(str(duration))
        self.adv_table.setItem(row, 0, date_item)
        self.adv_table.setItem(row, 1, dur_item)
        self.selected_dates[qdate] = (duration, period)
        self.submitted.emit(self.selected_dates)



class ProfileTab(QWidget):
    def __init__(self, user, shared_signal):
        super().__init__()
        self.shared_signal = shared_signal
        self.shared_signal.profile_updated.connect(self.refresh_total_leave)
        self.user = user  # Ensure this is a dictionary with required keys

        # === Layout Setup ===
        outer_layout = QVBoxLayout()
        self.setLayout(outer_layout)
        
        form_container = QWidget()
        form_layout = QFormLayout()
        form_container.setLayout(form_layout)
        outer_layout.addWidget(form_container)

        # === Safe User Data Access ===
        # Initialize with empty strings if keys don't exist
        self.name_input = QLineEdit(self.user.get('username', ''))
        self.address_input = QLineEdit(self.user.get('address', ''))
        self.phone_input = QLineEdit(self.user.get('phone', ''))

        # === Leave Balance Display ===
        self.total_leave_label = QLabel()
        self.total_leave_label.setStyleSheet("""
            font-size: 14pt; 
            font-weight: bold;
            margin-bottom: 15px;
        """)
        form_layout.addRow(QLabel("<b>Leave Balances:</b> <b>假期余额：</b>"), self.total_leave_label)
        self.refresh_total_leave()  # Initial load

        # === Profile Fields ===
        form_layout.addRow("Full Name 姓名:", self.name_input)
        form_layout.addRow("Address 地址:", self.address_input)
        form_layout.addRow("Phone 电话:", self.phone_input)

        # === Rest Days Selection ===
        self.setup_rest_days(form_layout)

        # === Save Button ===
        save_btn = QPushButton("💾 Save Profile 保存资料")
        save_btn.clicked.connect(self.save_profile)
        form_layout.addRow(save_btn)
        
    def calculate_next_expiring(self) -> str:
        month = datetime.now().month
        expiry_date = "31/03" if month <= 3 else "31/12"

        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()
            if expiry_date == "31/03":
                # Carry-forward leave expires in March
                c.execute("SELECT cf_leave FROM Users WHERE id = ?", (self.user['id'],))
                row = c.fetchone()
                value = row[0] if row else 0.0
                return f"{expiry_date}: {value:.1f} days C/F Leave"
            else:
                # Replacement leave expires in December
                c.execute("SELECT ReplacementLeave FROM Users WHERE id = ?", (self.user['id'],))
                row = c.fetchone()
                value = row[0] if row else 0.0
                return f"{expiry_date}: {value:.1f} days Replacement Leave"

    def setup_rest_days(self, form_layout):
        """Configure the odd/even week rest day selectors"""
        # Create list widgets
        self.rest_odd_input = QListWidget()
        self.rest_even_input = QListWidget()
        
        # Style lists
        for widget in [self.rest_odd_input, self.rest_even_input]:
            widget.setSelectionMode(QListWidget.MultiSelection)
            widget.setStyleSheet("""
                QListWidget {
                    min-height: 100px;
                    font-size: 12pt;
                }
                QListWidget::item {
                    padding: 5px;
                }
            """)

        # Populate with days
        days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
        for day in days:
            # Odd week
            odd_item = QListWidgetItem(day)
            odd_item.setFlags(odd_item.flags() | Qt.ItemIsUserCheckable)
            odd_item.setCheckState(Qt.Checked if day in self.user.get('rest_days_odd', '').split(",") else Qt.Unchecked)
            self.rest_odd_input.addItem(odd_item)
            
            # Even week
            even_item = QListWidgetItem(day)
            even_item.setFlags(even_item.flags() | Qt.ItemIsUserCheckable)
            even_item.setCheckState(Qt.Checked if day in self.user.get('rest_days_even', '').split(",") else Qt.Unchecked)
            self.rest_even_input.addItem(even_item)

        # Add to layout
        form_layout.addRow("<b>Odd Week Rest Days:</b> <b>单周休息日：</b>", self.rest_odd_input)
        form_layout.addRow("<b>Even Week Rest Days:</b> <b>双周休息日：</b>", self.rest_even_input)
    def refresh_total_leave(self):
        """Update the leave balance display with all leave types."""
        try:
            with sqlite3.connect(DB_PATH) as conn:
                c = conn.cursor()
                c.execute("""
                    SELECT TotalLeave, cf_leave, ReplacementLeave, SickLeave,
                        cultivationLeave, hospital_leave, compassionateLeave,
                        pregnantLeave, years_worked
                    FROM Users WHERE id = ?
                """, (self.user.get('id'),))

                if (row := c.fetchone()):
                    total, cf, replacement, sick, xiuxing, hospital, bingjia, maternity, years = row
                    
                    # Combine total annual leave pool
                    total_annual_pool = total + cf + replacement
                    
                    # Get next expiring leave info
                    next_expiry = self.calculate_next_expiring()

                    text = f"""
                    <table border='0' cellspacing='5'>
                        <tr><td><b>Total Annual Leave:</b></td><td><b>{total_annual_pool:.1f} days</b></td></tr>
                        <tr><td>- Annual Leave (This Year):</td><td>{total:.1f} days</td></tr>
                        <tr><td>- Carry Forward Leave:</td><td>{cf:.1f} days</td></tr>
                        <tr><td>- Replacement Leave:</td><td>{replacement:.1f} days</td></tr>
                        <tr><td><i>Next expiring:</i></td><td><i>{next_expiry}</i></td></tr>
                        <tr><td>Sick Leave (MC):</td><td><b>{sick} days</b></td></tr>
                        <tr><td>Cultivation Leave:</td><td><b>{xiuxing} days</b></td></tr>
                        <tr><td>Hospital Leave:</td><td><b>{hospital} days</b></td></tr>
                        <tr><td>Compassionate Leave:</td><td><b>{bingjia} days</b></td></tr>
                        <tr><td>Maternity Leave:</td><td><b>{maternity} days</b></td></tr>
                        <tr><td>Years Worked:</td><td><b>{years}</b></td></tr>
                    </table>
                    """
                    self.total_leave_label.setText(text)
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Could not refresh leave balances:\n{e}")


    def save_profile(self):
        """Save updated profile to database"""
        try:
            odd_days = ",".join(self.get_checked_days(self.rest_odd_input))
            even_days = ",".join(self.get_checked_days(self.rest_even_input))

            with sqlite3.connect(DB_PATH) as conn:
                c = conn.cursor()
                c.execute("""
                    UPDATE Users SET 
                        username       = ?, 
                        address        = ?, 
                        phone          = ?, 
                        rest_days_odd  = ?, 
                        rest_days_even = ?
                    WHERE id = ?
                """, (
                    self.name_input.text().strip(),
                    self.address_input.text().strip(),
                    self.phone_input.text().strip(),
                    odd_days,
                    even_days,
                    self.user.get('id')
                ))
                conn.commit()

            self.shared_signal.emit_all()
            QMessageBox.information(self, "Success 成功", "Profile saved successfully! 资料保存成功！")
            self.shared_signal.calendar_updated.emit()

        except Exception as e:
            QMessageBox.critical(self, "Error 错误", f"Failed to save profile:\n{e}")


    def get_checked_days(self, list_widget):
        """Get checked days from a QListWidget"""
        return [
            list_widget.item(i).text()
            for i in range(list_widget.count())
            if list_widget.item(i).checkState() == Qt.Checked
        ]


class PaginatedTable(QWidget):
    def __init__(self, headers=None, rows_per_page=20, parent=None):
        super().__init__(parent)
        self.headers = headers or []
        self.rows_per_page = rows_per_page
        self.current_page = 1
        self.all_rows = []

        # --- Table ---
        self.table = QTableWidget()
        self.table.setColumnCount(len(self.headers))
        self.table.setHorizontalHeaderLabels(self.headers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)

        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Interactive)
        header.setStretchLastSection(False)
        self.restore_column_widths()
        self.table.verticalHeader().setDefaultSectionSize(28)
        header.sectionResized.connect(self.save_column_widths)

        # --- Pagination ---
        self.prev_btn = QPushButton("← Previous")
        self.next_btn = QPushButton("Next →")
        self.page_label = QLabel("Page 1")

        self.prev_btn.clicked.connect(self.prev_page)
        self.next_btn.clicked.connect(self.next_page)

        pagination_layout = QHBoxLayout()
        pagination_layout.addWidget(self.prev_btn)
        pagination_layout.addWidget(self.page_label)
        pagination_layout.addWidget(self.next_btn)

        # --- Layout ---
        layout = QVBoxLayout(self)
        layout.addWidget(self.table)
        layout.addLayout(pagination_layout)

    # ===========================
    # Public API
    # ===========================
    def save_column_widths(self):
        settings = QSettings("YourAppName", "LeaveApp")
        for col in range(self.table.columnCount()):
            settings.setValue(f"column_width_{col}", self.table.columnWidth(col))

    def restore_column_widths(self):
        settings = QSettings("YourAppName", "LeaveApp")
        for col in range(self.table.columnCount()):
            width = settings.value(f"column_width_{col}")
            if width is not None:
                self.table.setColumnWidth(col, int(width))

    def load_data(self, rows):
        """Load rows and reset pagination."""
        self.all_rows = rows
        self.current_page = 1
        self._show_page()

    def get_selected_ids(self, column=0):
        """Return a list of selected row IDs from the given column."""
        selected_rows = set(idx.row() for idx in self.table.selectedIndexes())
        ids = []
        for row in selected_rows:
            item = self.table.item(row, column)
            if item:
                try:
                    ids.append(int(item.text()))
                except ValueError:
                    continue
        return ids

    def highlight_similar_codes(self):
        """Highlight rows with the same 6-digit code in the Notes column."""
        from collections import defaultdict
        import re
        from PyQt5.QtGui import QColor

        pattern = re.compile(r"\[(\d{8})\]")
        code_to_rows = defaultdict(list)

        # Find any header containing "notes" (case-insensitive)
        headers_lower = [h.lower().strip() for h in self.headers]
        try:
            column_index = next(i for i, h in enumerate(headers_lower) if "notes" in h)
        except StopIteration:
            return  # No notes column found

        # Group by matching code
        for row in range(self.table.rowCount()):
            item = self.table.item(row, column_index)
            if item:
                match = pattern.search(item.text())
                if match:
                    code = match.group(1)
                    code_to_rows[code].append(row)

        # Alternate color fill
        colors = [QColor("#ffd59e"), QColor("#b0b0b0")]
        for i, rows in enumerate(code_to_rows.values()):
            color = colors[i % 2]
            for row in rows:
                for col in range(self.table.columnCount()):
                    cell = self.table.item(row, col)
                    if cell:
                        cell.setBackground(color)

    # ===========================
    # Pagination
    # ===========================
    def next_page(self):
        if self.current_page * self.rows_per_page < len(self.all_rows):
            self.current_page += 1
            self._show_page()

    def prev_page(self):
        if self.current_page > 1:
            self.current_page -= 1
            self._show_page()

    def _show_page(self):
        start = (self.current_page - 1) * self.rows_per_page
        end = start + self.rows_per_page
        page_rows = self.all_rows[start:end]

        self.table.setRowCount(len(page_rows))
        for row_idx, row_data in enumerate(page_rows):
            for col_idx, value in enumerate(row_data):
                item = QTableWidgetItem(str(value))
                item.setTextAlignment(Qt.AlignCenter)
                self.table.setItem(row_idx, col_idx, item)

        total_pages = max(1, (len(self.all_rows) + self.rows_per_page - 1) // self.rows_per_page)
        self.page_label.setText(f"Page {self.current_page} / {total_pages}")

        # Apply highlighting after table is populated
        self.highlight_similar_codes()


class AdminUserCreationTab(QWidget):
    def __init__(self,user, shared_signals: SharedSignalEmitter):
        super().__init__()
        self.user = user
        self.signals = shared_signals
        self.signals.user_updated.connect(self.load_user_list)
        self.selected_user_id = None

        self.tab_layout = QVBoxLayout(self)

        # User list
        self.user_table = QTableWidget(0, 6)
        self.user_table.setHorizontalHeaderLabels([
            "ID", "Username", "Login Name", "Role", "Phone", "Years Worked"
        ])
        self.user_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.user_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.user_table.itemSelectionChanged.connect(self.populate_form)
        self.tab_layout.addWidget(QLabel("<b>Users</b>"))
        self.tab_layout.addWidget(self.user_table)

        # Form
        self.form = QFormLayout()
        self.username = QLineEdit()
        self.login_name = QLineEdit()
        self.password = QLineEdit()
        self.password.setEchoMode(QLineEdit.Password)
        self.role = QLineEdit()
        self.address = QLineEdit()
        self.phone = QLineEdit()

        self.total_leave = self._spin()
        self.sick_leave = self._spin()
        self.xiuxing_leave = self._spin()
        self.hospital_leave = self._spin()
        self.compassionate_leave = self._spin()
        self.pregnant_leave = self._spin()
        self.replacement_leave = self._spin()


# --------- Rest Days Section ----------
        rest_days_layout = QHBoxLayout()
        rest_days_layout.setSpacing(10)

# Create the list widgets
        self.rest_odd = QListWidget()
        self.rest_even = QListWidget()

        for lw in (self.rest_odd, self.rest_even):
            lw.setFixedHeight(80)
            for day in ["Monday", "Tueday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]:
                item = QListWidgetItem(day)
                item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
                item.setCheckState(Qt.Unchecked)
                lw.addItem(item)

        # Add to layout with labels
        odd_layout = QVBoxLayout()
        odd_layout.addWidget(QLabel("Odd Weeks (单周)"))
        odd_layout.addWidget(self.rest_odd)

        even_layout = QVBoxLayout()
        even_layout.addWidget(QLabel("Even Weeks (双周)"))
        even_layout.addWidget(self.rest_even)

        rest_days_layout.addLayout(odd_layout)
        rest_days_layout.addLayout(even_layout)

        # Add to the form or main layout

        self.form.addRow("Username:", self.username)
        self.form.addRow("Login Name:", self.login_name)
        self.form.addRow("New Password:", self.password)
        self.form.addRow("Role:", self.role)
        self.form.addRow("Address:", self.address)
        self.form.addRow("Phone:", self.phone)
        self.form.addRow("Total Leave:", self.total_leave)
        self.form.addRow("Sick Leave:", self.sick_leave)
        self.form.addRow("Cultivation Leave:", self.xiuxing_leave)
        self.form.addRow("Hospital Leave:", self.hospital_leave)
        self.form.addRow("Compassionate Leave:", self.compassionate_leave)
        self.form.addRow("Pregnant Leave:", self.pregnant_leave)
        self.form.addRow("Replacement Leave:", self.replacement_leave)

        self.tab_layout.addLayout(rest_days_layout)
        btn_row = QHBoxLayout()
        self.save_btn = QPushButton("Save User")
        self.save_btn.clicked.connect(self.save_user)
        self.new_user_btn = QPushButton("New User")
        self.new_user_btn.clicked.connect(self.clear_form)
        btn_row.addWidget(self.save_btn)
        btn_row.addWidget(self.new_user_btn)
        self.form.addRow(btn_row)
        self.tab_layout.addLayout(self.form)
        self.load_user_list()

    def _spin(self):
        sb = QDoubleSpinBox(); sb.setRange(0,999); sb.setSingleStep(0.5)
        return sb

    def load_user_list(self):
        with sqlite3.connect(DB_PATH) as c:
            rows = c.execute("""SELECT id,username,login_name,role,phone,years_worked FROM Users""").fetchall()
        self.user_table.setRowCount(0)
        for r in rows:
            i = self.user_table.rowCount()
            self.user_table.insertRow(i)
            for col,v in enumerate(r):
                it = QTableWidgetItem(str(v))
                if col==0: it.setData(Qt.UserRole, r[0])
                self.user_table.setItem(i, col, it)
    def clear_form(self):
        self.user_table.clearSelection()
        self.selected_user_id = None
        self.username.clear()
        self.login_name.clear()
        self.password.clear()
        self.role.clear()
        self.address.clear()
        self.phone.clear()

        # Pre-fill leave values as requested
        self.total_leave.setValue(1)
        self.sick_leave.setValue(12)
        self.xiuxing_leave.setValue(7)
        self.hospital_leave.setValue(60)
        self.compassionate_leave.setValue(14)
        self.pregnant_leave.setValue(98)
        self.replacement_leave.setValue(0)

        for lw in (self.rest_odd, self.rest_even):
            for i in range(lw.count()):
                lw.item(i).setCheckState(Qt.Unchecked)


    def save_user(self):
        uname = self.username.text().strip()
        login = self.login_name.text().strip()
        pwd = self.password.text().strip()
        role = self.role.text().strip()
        addr = self.address.text().strip()
        phone = self.phone.text().strip()

        leave_fields = {
            "TotalLeave": self.total_leave.value(),
            "SickLeave": self.sick_leave.value(),
            "cultivationLeave": self.xiuxing_leave.value(),
            "hospital_leave": self.hospital_leave.value(),
            "compassionateLeave": self.compassionate_leave.value(),
            "pregnantLeave": self.pregnant_leave.value(),
            "ReplacementLeave": self.replacement_leave.value(),
        }

        rest_odd = ", ".join([item.text() for item in self.rest_odd.selectedItems()])
        rest_even = ", ".join([item.text() for item in self.rest_even.selectedItems()])


        with sqlite3.connect(DB_PATH) as c:
            cur = c.cursor()

            if hasattr(self, "selected_user_id"):
                # --- Existing user: compare with old
                cur.execute("SELECT * FROM Users WHERE id = ?", (self.selected_user_id,))
                row = cur.fetchone()
                if not row:
                    password_hash = hash_password(pwd)
                    cur.execute("""
                        INSERT INTO Users (
                            username, login_name, password_hash, role, address, phone,
                            TotalLeave, SickLeave, cultivationLeave, hospital_leave,
                            compassionateLeave, pregnantLeave, ReplacementLeave,
                            rest_days_odd, rest_days_even
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        uname, login, password_hash, role, addr, phone,
                        leave_fields["TotalLeave"], leave_fields["SickLeave"], leave_fields["cultivationLeave"],
                        leave_fields["hospital_leave"], leave_fields["compassionateLeave"],
                        leave_fields["pregnantLeave"], leave_fields["ReplacementLeave"],
                        rest_odd, rest_even
                    ))
                    c.commit()
                    log_action(
                        action="User Created",
                        performed_by=self.user['username'],
                        target_user=uname,
                        change_summary="Created user",
                        full_diff=leave_fields | {"role": role, "phone": phone, "address": addr}
                    )
                    self.signals.emit_all()
                    self.clear_form()
                    QMessageBox.information(self, "Saved", "User has been saved.")
                    return

                columns = [desc[0] for desc in cur.description]
                old_user_dict = dict(zip(columns, row))

                new_user_dict = old_user_dict.copy()
                new_user_dict.update({
                    "username": uname,
                    "login_name": login,
                    "role": role,
                    "address": addr,
                    "phone": phone,
                    "rest_days_odd": rest_odd,
                    "rest_days_even": rest_even,
                    **leave_fields
                })
                if pwd:
                    new_user_dict["password_hash"] = hash_password(pwd)

                # Perform update
                updates = [
                    "username = ?", "login_name = ?", "role = ?",
                    "address = ?", "phone = ?",
                    "TotalLeave = ?", "SickLeave = ?", "cultivationLeave = ?", "hospital_leave = ?",
                    "compassionateLeave = ?", "pregnantLeave = ?", "ReplacementLeave = ?",
                    "rest_days_odd = ?", "rest_days_even = ?"
                ]
                params = [uname, login, role, addr, phone] + list(leave_fields.values()) + [rest_odd, rest_even]

                if pwd:
                    updates.append("password_hash = ?")
                    params.append(hash_password(pwd))

                params.append(self.selected_user_id)
                cur.execute(f"UPDATE Users SET {', '.join(updates)} WHERE id = ?", params)
                c.commit()
                # Log what changed
                diff = get_dict_diff(old_user_dict, new_user_dict)
                summary = "; ".join(f"{k}: {v[0]} → {v[1]}" for k, v in diff.items())
                log_action(
                    action="User Updated",
                    performed_by=self.user['username'],
                    target_user=uname,
                    change_summary=summary,
                    full_diff=diff
                )

            self.signals.emit_all()
            self.clear_form()
            QMessageBox.information(self, "Saved", "User has been saved.")


    def populate_form(self):
        sel = self.user_table.currentRow()
        if sel<0: return
        uid = int(self.user_table.item(sel,0).text())
        with sqlite3.connect(DB_PATH) as c:
            row = c.execute("""SELECT username,login_name,role,address,phone,
                TotalLeave,SickLeave,cultivationLeave,hospital_leave,compassionateLeave,
                pregnantLeave,ReplacementLeave,
                rest_days_odd,rest_days_even
                FROM Users WHERE id=?""",(uid,)).fetchone()
        if not row: return
        (
            u,ln,rl,ad,ph, tot, sick, xiu,
            hosp, comp, preg, repl,odd, even
        ) = row
        self.selected_user_id = uid
        self.username.setText(u); self.login_name.setText(ln)
        self.role.setText(rl); self.address.setText(ad or "")
        self.phone.setText(ph or "")
        self.total_leave.setValue(tot or 0)
        self.sick_leave.setValue(sick or 0)
        self.xiuxing_leave.setValue(xiu or 0)
        self.hospital_leave.setValue(hosp or 0)
        self.compassionate_leave.setValue(comp or 0)
        self.pregnant_leave.setValue(preg or 0)
        self.replacement_leave.setValue(repl or 0)
        self.password.clear()

        def set_days(widget,strdays):
            days = set((strdays or "").split(","))
            for i in range(widget.count()):
                w = widget.item(i)
                w.setCheckState(Qt.Checked if w.text() in days else Qt.Unchecked)
        set_days(self.rest_odd, odd); set_days(self.rest_even, even)


class AdminEditTab(QWidget):
    def __init__(self, user, shared_signals: SharedSignalEmitter):
        super().__init__()
        self.user = user
        self.signals = shared_signals
        self.signals.leave_updated.connect(self.load_table)

        self.layout = QVBoxLayout(self)
        self.title = QLabel("<b>All Leave Requests (Editable)</b>")
        self.layout.addWidget(self.title)

        self.table = PaginatedTable(rows_per_page=50)
        self.layout.addWidget(self.table)

        save_btn = QPushButton("Save Changes to Database")
        save_btn.clicked.connect(self.save_changes)
        self.layout.addWidget(save_btn)

        self.original_data = {}
        self.image_preview = None  # keep preview alive
        self.load_table()

        # Connect click for images
        self.table.table.cellClicked.connect(self.handle_cell_image_click)

    def load_table(self):
        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()
            c.execute("PRAGMA table_info(LeaveRequests)")
            cols = [col[1] for col in c.fetchall()]

            c.execute("SELECT * FROM LeaveRequests ORDER BY timestamp DESC")
            rows = c.fetchall()

        self.table.headers = cols
        self.table.table.setColumnCount(len(cols))
        self.table.table.setHorizontalHeaderLabels(cols)
        self.table.table.setEditTriggers(QAbstractItemView.AllEditTriggers)
        self.table.load_data(rows)

        # Disable editing for attachment_image column
        if "attachment_image" in cols:
            img_col_index = cols.index("attachment_image")
            for row_idx in range(len(rows)):
                item = self.table.table.item(row_idx, img_col_index)
                if item:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)

        self.original_data = {row[0]: dict(zip(cols, row)) for row in rows}

    def handle_cell_image_click(self, row, col):
        header = self.table.headers[col]
        if header != "attachment_image":
            return  # only trigger for image column

        try:
            row_id = int(self.table.table.item(row, 0).text())
        except (TypeError, ValueError):
            QMessageBox.warning(self, "Error", "Invalid row ID.")
            return

        img_data = self.original_data.get(row_id, {}).get("attachment_image")
        if isinstance(img_data, str):
            try:
                import base64
                img_data = base64.b64decode(img_data)
            except Exception:
                img_data = img_data.encode('latin1')

        # === Prompt user ===
        choice = QMessageBox.question(
            self,
            "Attachment Image",
            "Do you want to view the current image?\nPress No to replace it.",
            QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel,
            QMessageBox.Yes
        )

        # === VIEW ===
        if choice == QMessageBox.Yes:
            if not img_data:
                QMessageBox.information(self, "No Image", "This entry has no attachment image.")
                return

            pixmap = QPixmap()
            if not pixmap.loadFromData(img_data):
                QMessageBox.critical(self, "Error", "Could not load image data.")
                return

            dlg = QDialog(self)
            dlg.setWindowTitle("Attachment Preview")
            layout = QVBoxLayout(dlg)
            label = QLabel()
            label.setPixmap(pixmap.scaled(600, 600, Qt.KeepAspectRatio))
            layout.addWidget(label)
            dlg.exec_()
            return

        # === REPLACE ===
        elif choice == QMessageBox.No:
            file_path, _ = QFileDialog.getOpenFileName(
                self, "Select New File", "",
                "All Files (*)"
            )
            if not file_path:
                return

            ext = os.path.splitext(file_path)[1].lower()
            with open(file_path, "rb") as f:
                new_blob = f.read()

            if ext in (".png", ".jpg", ".jpeg", ".bmp"):
                # ✅ Image handling
                pixmap = QPixmap()
                if not pixmap.loadFromData(new_blob):
                    QMessageBox.critical(self, "Error", "Invalid image file.")
                    return

                thumbnail = pixmap.scaled(40, 40, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                label = QLabel()
                label.setPixmap(thumbnail)

            elif ext == ".pdf":
                # ✅ PDF handling
                if not new_blob.startswith(b"%PDF"):
                    QMessageBox.critical(self, "Error", "Invalid PDF file.")
                    return

                label = QLabel("📄 PDF")
                label.setAlignment(Qt.AlignCenter)

            else:
                QMessageBox.warning(self, "Invalid Format", "Only PNG, JPG, BMP, and PDF files are allowed.")
                return

            # 🔑 Store new file bytes (image or PDF)
            label.new_image_bytes = new_blob
            self.table.table.setCellWidget(row, col, label)

            QMessageBox.information(self, "Updated", "Proof replaced. Remember to click 'Save Changes'.")




    def save_changes(self):
        table = self.table.table
        headers = self.table.headers
        changes_made = []

        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()
            for row in range(table.rowCount()):
                row_data = [
                    table.item(row, col).text() if table.item(row, col) else "" 
                    for col in range(table.columnCount())
                ]
                row_id = int(row_data[0])

                orig_row = self.original_data.get(row_id, {})
                current_row = dict(zip(headers, row_data))

                # --- Handle image separately ---
                if "attachment_image" in headers:
                    img_col = headers.index("attachment_image")
                    img_widget = table.cellWidget(row, img_col)
                    if img_widget and hasattr(img_widget, "new_image_bytes"):
                        current_row["attachment_image"] = img_widget.new_image_bytes
                    else:
                        current_row["attachment_image"] = orig_row.get("attachment_image")

                # --- Detect changes ---
                import base64
                def sanitize(data):
                    return {
                        key: (base64.b64encode(val).decode("utf-8") if isinstance(val, bytes) else val)
                        for key, val in data.items()
                    }

                changed_fields = []
                for key in headers[1:]:
                    old_val = orig_row.get(key, "")
                    new_val = current_row.get(key, "")
                    if isinstance(old_val, bytes) or isinstance(new_val, bytes):
                        if old_val != new_val:
                            changed_fields.append(f"{key}: <binary data changed>")
                    elif str(old_val) != str(new_val):
                        changed_fields.append(f"{key}: '{old_val}' → '{new_val}'")

                # --- Save if changed ---
                if changed_fields:
                    set_clause = ", ".join(f"{col}=?" for col in headers[1:])
                    values = [current_row[col] for col in headers[1:]] + [row_id]
                    query = f"UPDATE LeaveRequests SET {set_clause} WHERE {headers[0]}=?"
                    c.execute(query, values)

                    # Log action
                    c.execute("SELECT username FROM Users WHERE id = ?", (orig_row.get("user_id"),))
                    result = c.fetchone()
                    username = result[0] if result else None
                    conn.commit()
                    log_action(
                        action="Leave Edited",
                        performed_by=self.user['username'],
                        target_user=username,
                        target_request_id=row_id,
                        change_summary="; ".join(changed_fields),
                        full_diff=json.dumps({
                            "before": sanitize(orig_row),
                            "after": sanitize(current_row)
                        }, ensure_ascii=False)
                    )
                    changes_made.append(row_id)

            conn.commit()

        if changes_made:
            QMessageBox.information(self, "Saved", f"Changes saved for {len(changes_made)} request(s).")
        else:
            QMessageBox.information(self, "No Change", "No changes detected.")

        self.signals.emit_all()




class AdminLeaveAuditTab(QWidget):
    def __init__(self):
        super().__init__()
        self.init_db_schema()  # Ensure table exists with full_diff column
        self.init_ui()
        
    def init_db_schema(self):
        """Ensure LeaveAudit table has the full_diff column"""
        with sqlite3.connect(DB_PATH) as conn:
            cursor = conn.cursor()
            
            # Check if full_diff column exists
            cursor.execute("PRAGMA table_info(LeaveAudit)")
            columns = [col[1] for col in cursor.fetchall()]
            
            if 'full_diff' not in columns:
                try:
                    cursor.execute("""
                        ALTER TABLE LeaveAudit 
                        ADD COLUMN full_diff TEXT DEFAULT NULL
                    """)
                    conn.commit()
                except sqlite3.Error as e:
                    print(f"Error adding full_diff column: {e}")

    def init_ui(self):
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("<b>Audit Log 审计日志</b>"))

        # Filters
        filter_layout = QHBoxLayout()
        self.user_filter = QLineEdit()
        self.user_filter.setPlaceholderText("Filter by Performed By...")
        
        self.target_filter = QLineEdit()
        self.target_filter.setPlaceholderText("Filter by Target User...")
        
        self.action_filter = QLineEdit()
        self.action_filter.setPlaceholderText("Filter by Action Details...")

        filter_btn = QPushButton("Apply Filter")
        filter_btn.clicked.connect(self.load_logs)

        for widget in [self.user_filter, self.target_filter, self.action_filter, filter_btn]:
            filter_layout.addWidget(widget)
        layout.addLayout(filter_layout)

        # Table with expanded columns
        headers = ["Action", "Performed By", "Target User", "Summary", "Time", "Details"]
        self.table = PaginatedTable(headers=headers, rows_per_page=20)
        
        # Add custom button column
        self.table.table.setColumnCount(len(headers) + 1)  # +1 for view button
        self.table.table.setHorizontalHeaderLabels(headers + ["View Diff"])
        
        layout.addWidget(self.table)
        
        # Connect double-click to show details
        self.table.table.doubleClicked.connect(self.show_full_diff)
        
        self.load_logs()

    def load_logs(self):
        user = self.user_filter.text().strip()
        target = self.target_filter.text().strip()
        action = self.action_filter.text().strip()

        query = """
            SELECT 
                action, performed_by, target_user, 
                change_summary, timestamp, full_diff, rowid
            FROM LeaveAudit
            WHERE 1=1
        """
        params = []
        if user:
            query += " AND performed_by LIKE ?"
            params.append(f"%{user}%")
        if target:
            query += " AND target_user LIKE ?"
            params.append(f"%{target}%")
        if action:
            query += " AND change_summary LIKE ?"
            params.append(f"%{action}%")

        query += " ORDER BY timestamp DESC"

        with sqlite3.connect(DB_PATH) as conn:
            rows = conn.execute(query, params).fetchall()

        self.table.table.setRowCount(0)
        for row_idx, row in enumerate(rows):
            self.table.table.insertRow(row_idx)
            
            # Add regular columns
            for col_idx in range(5):  # First 5 columns
                item = QTableWidgetItem(str(row[col_idx] or ""))
                self.table.table.setItem(row_idx, col_idx, item)
            
            # Add "View" button for full diff
            btn = QPushButton("View Details")
            btn.setProperty("rowid", row[6])  # Store row ID
            btn.clicked.connect(self.show_diff_dialog)
            self.table.table.setCellWidget(row_idx, 6, btn)
            
            # Store full diff data in hidden column
            diff_item = QTableWidgetItem(row[5] or "")
            diff_item.setData(Qt.UserRole, row[5])  # Store full diff
            self.table.table.setItem(row_idx, 5, diff_item)

    def show_diff_dialog(self):
        """Show full diff in a dialog when button clicked"""
        btn = self.sender()
        if not btn:
            return
            
        rowid = btn.property("rowid")
        if not rowid:
            return
            
        with sqlite3.connect(DB_PATH) as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT full_diff FROM LeaveAudit WHERE rowid = ?
            """, (rowid,))
            result = cursor.fetchone()
            
        if not result:
            return
            
        full_diff = result[0] or "No detailed changes recorded"
        
        # Create dialog
        dialog = QDialog(self)
        dialog.setWindowTitle("Change Details")
        dialog.resize(600, 400)
        
        layout = QVBoxLayout(dialog)
        text_edit = QTextEdit()
        text_edit.setPlainText(full_diff)
        text_edit.setReadOnly(True)
        
        # Add syntax highlighting for JSON diffs
        if full_diff.startswith("{") or full_diff.startswith("["):
            text_edit = QsciScintilla()
            text_edit.setLexer(QsciLexerJSON())
            text_edit.setText(full_diff)
            text_edit.setReadOnly(True)
        
        layout.addWidget(text_edit)
        
        close_btn = QPushButton("Close")
        close_btn.clicked.connect(dialog.accept)
        layout.addWidget(close_btn)
        
        dialog.exec_()

    def show_full_diff(self, index):
        """Show full diff when double-clicking a row"""
        if index.column() != 5:  # Only trigger on Details column
            return
            
        diff_item = self.table.table.item(index.row(), 5)
        if not diff_item:
            return
            
        full_diff = diff_item.data(Qt.UserRole) or "No detailed changes recorded"
        
        # Simple dialog for quick viewing
        QMessageBox.information(
            self, 
            "Change Details", 
            full_diff,
            QMessageBox.Ok
        )


class AdminApprovalTab(QWidget):
    def __init__(self, user, shared_signals: SharedSignalEmitter):
        super().__init__()
        self.user = user
        self.signals = shared_signals
        self.signals.leave_updated.connect(self.load_pending)

        self.layout = QVBoxLayout(self)
        self.layout.addWidget(QLabel("<b>Pending Leave Requests</b>"))

        # Columns for table
        self.headers = [
            "ID", "User", "Type", "Start", "Days",
            "Status", "Replacement", "Submitted", "Notes"
        ]

        # Use PaginatedTable
        self.table = PaginatedTable(headers=self.headers, rows_per_page=30)
        self.table.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.layout.addWidget(self.table)

        # --- Buttons ---
        btns = QHBoxLayout()
        self.approve = QPushButton("Approve")
        self.reject = QPushButton("Reject")
        self.export = QPushButton("Export to Excel")
        btns.addWidget(self.approve)
        btns.addWidget(self.reject)
        btns.addWidget(self.export)
        self.layout.addLayout(btns)
        self.show_all_btn = QPushButton("Show All Requests 显示全部")
        btns.addWidget(self.show_all_btn)
        self.show_all_btn.clicked.connect(self.show_all_leave_requests)
        self.approve.clicked.connect(self._approve_request_by_id)
        self.reject.clicked.connect(self._reject_request_by_id)
        self.export.clicked.connect(self.on_export)

        self.load_pending()
    def load_pending(self):
        headers = [
            "ID", "User", "Type", "Start", "Days",
            "Status", "Replacement", "Submitted", "Notes", "Proof"
        ]
        self.headers = headers
        self.table.headers = headers
        self.table.table.setColumnCount(len(headers))
        self.table.table.setHorizontalHeaderLabels(headers)

        def open_attachment(blob, is_pdf, parent):
            import tempfile, webbrowser
            if is_pdf:
                with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
                    tmp.write(blob)
                    tmp_path = tmp.name
                webbrowser.open(tmp_path)
            else:
                dlg = QDialog(parent)
                dlg.setWindowTitle("Attachment Preview 附件预览")
                layout = QVBoxLayout(dlg)
                label = QLabel()
                pixmap = QPixmap()
                if pixmap.loadFromData(blob):
                    label.setPixmap(pixmap.scaledToWidth(600, Qt.SmoothTransformation))
                layout.addWidget(label)
                dlg.exec_()

        def make_click_handler(blob_copy, is_pdf):
            def handler(event):
                open_attachment(blob_copy, is_pdf, self)
            return handler

        role = self.user['role']
        role_prefix = role[-1] if role.startswith("admin") or role.startswith("user") else None
        username = self.user['username']

        with sqlite3.connect(DB_PATH) as conn:
            query = """
                SELECT lr.id, u.username, lr.leave_type, lr.start_date, lr.num_days,
                    lr.status, lr.replacement_leave, lr.timestamp, lr.notes, lr.attachment_image
                FROM LeaveRequests lr
                JOIN Users u ON lr.user_id = u.id
                WHERE 1=1
            """

            params = []

            if role.startswith("admin") and len(role) == 6:  # adminA, adminF, adminM
                # Each department admin sees only their users (e.g., adminA → userA)
                role_prefix = role[-1].upper()
                query += """
                    AND u.role = ?
                    AND lr.status = 'Pending'
                    AND u.role NOT LIKE 'admin%'  -- hide ALL admins
                    AND u.role != 'superadmin'    -- hide superadmin
                """
                params.append(f"user{role_prefix}")
                
            elif role == "admin":
                query += """
                    AND u.role != 'admin'
                    AND (
                        (u.role LIKE 'admin%' AND u.role != 'superadmin')
                        OR
                        u.role = 'it'
                        OR
                        (lr.status = 'Under Approval')
                    )
                    AND lr.status IN ('Pending', 'Under Approval')

                """

            elif role == "superadmin":
                # Superadmin only sees admin's requests
                query += " AND u.role = 'admin'"
                query += " AND lr.status IN ('Pending', 'Under Approval')"

            elif role == "it":
                query += " AND lr.status IN ('Pending', 'Under Approval')"

            else:
                query += " AND 0"  # hide for non-approvers


            query += " ORDER BY lr.timestamp DESC"
            rows = conn.execute(query, params).fetchall()

        self.table.table.setRowCount(0)
        for row_idx, row_data in enumerate(rows):
            self.table.table.insertRow(row_idx)

            for col_idx, value in enumerate(row_data[:-1]):
                item = QTableWidgetItem(str(value))
                self.table.table.setItem(row_idx, col_idx, item)
                self.table.table.resizeColumnsToContents()
                self.table.table.resizeRowsToContents()
            blob = row_data[-1]
            if blob:
                if isinstance(blob, str):
                    blob = blob.encode("latin1")

                is_pdf = blob[:4] == b"%PDF"
                label = QLabel("📎")
                label.setAlignment(Qt.AlignCenter)
                label.setCursor(Qt.PointingHandCursor)
                label.mousePressEvent = make_click_handler(blob, is_pdf)
                self.table.table.setCellWidget(row_idx, len(headers) - 1, label)
            else:
                self.table.table.setItem(row_idx, len(headers) - 1, QTableWidgetItem("No Proof"))
        self.table.highlight_similar_codes()



    def get_selected_row_data(self):
        """Returns the full row data for the currently selected row."""
        selected = self.table.table.currentRow()
        if selected < 0:
            return None

        row_data = []
        for col in range(self.table.table.columnCount()):
            item = self.table.table.item(selected, col)
            row_data.append(item.text() if item else "")
        return row_data

    def show_all_leave_requests(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("All Leave Requests 所有请假")
        dlg.resize(1100, 650)

        vbox = QVBoxLayout(dlg)

        filter_box = QHBoxLayout()

        status_cb = QComboBox()
        status_cb.addItem("All 全部", None)
        status_cb.addItem("Pending 待处理", "Pending")
        status_cb.addItem("Approved 已批准", "Approved")
        status_cb.addItem("Rejected 已拒绝", "Rejected")
        status_cb.addItem("Under Approval 等待批准", "Under Approval")

        user_cb = QComboBox()
        user_cb.addItem("All Users 所有用户", None)
        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()
            c.execute("SELECT username FROM Users ORDER BY username")
            for username, in c.fetchall():
                user_cb.addItem(username, username)

        filter_box.addWidget(QLabel("Status 状态:"))
        filter_box.addWidget(status_cb)
        filter_box.addWidget(QLabel("User 用户:"))
        filter_box.addWidget(user_cb)
        filter_box.addStretch()
        vbox.addLayout(filter_box)

        headers = ["ID", "User", "Type", "Start Date", "Days", "Replacement", "Status", "Notes", "Proof"]

        table = PaginatedTable(headers=headers, rows_per_page=20)

        vbox.addWidget(table)

        def load_filtered():
            status = status_cb.currentData()
            user = user_cb.currentData()

            role = self.user['role']
            role_prefix = role[-1] if role.startswith("admin") or role.startswith("user") else None

            query = """
                SELECT lr.id, u.username, lr.leave_type, lr.start_date,
                    lr.num_days, lr.replacement_leave, lr.status, lr.notes, lr.attachment_image
                FROM LeaveRequests lr
                JOIN Users u ON lr.user_id = u.id
                WHERE 1=1
            """
            params = []

            if role.startswith("admin") and len(role) == 6:
                role_prefix = role[-1].upper()
                query += """
                    AND u.role = ?
                    AND u.role NOT LIKE 'admin%'
                    AND u.role != 'superadmin'
                """
                params.append(f"user{role_prefix}")

            elif role == "admin":
                query += """
                    AND u.role != 'admin'
                    AND (
                        (u.role LIKE 'admin%' AND u.role != 'superadmin')
                        OR
                        u.role = 'it'
                        OR
                        (lr.status = 'Under Approval')
                    )
                """

            elif role == "superadmin":
                query += " AND u.role = 'admin'"

            elif role == "it":
                pass

            else:
                query += " AND 0"

            if status:
                query += " AND lr.status = ?"
                params.append(status)
            if user:
                query += " AND u.username = ?"
                params.append(user)

            query += " ORDER BY lr.timestamp DESC"

            with sqlite3.connect(DB_PATH) as conn:
                rows = conn.execute(query, params).fetchall()

            # Prepare rows for PaginatedTable
            processed_rows = []
            for row_data in rows:
                processed_rows.append(row_data[:-1])  # everything except blob

            table.load_data(processed_rows)  # ✅ This keeps pagination + coloring
            table.highlight_similar_codes()
            table.table.resizeColumnsToContents()
            table.table.resizeRowsToContents()

        status_cb.currentIndexChanged.connect(load_filtered)
        user_cb.currentIndexChanged.connect(load_filtered)
        load_filtered()

        action_box = QHBoxLayout()
        approve_btn = QPushButton("Approve 批准")
        reject_btn = QPushButton("Reject 拒绝")
        close_btn = QPushButton("Close 关闭")

        action_box.addWidget(approve_btn)
        action_box.addWidget(reject_btn)
        action_box.addStretch()
        action_box.addWidget(close_btn)
        vbox.addLayout(action_box)

        close_btn.clicked.connect(dlg.accept)

        def get_selected_id():
            selected = table.table.currentRow()
            if selected < 0:
                return None
            item = table.table.item(selected, 0)
            return int(item.text()) if item else None

        def handle_approve():
            request_id = get_selected_id()
            if request_id is None:
                QMessageBox.warning(dlg, "No Selection", "Select a row first.")
                return
            self._approve_request_by_id(request_id)
            load_filtered()
            self.signals.emit_all()

        def handle_reject():
            request_id = get_selected_id()
            if request_id is None:
                QMessageBox.warning(dlg, "No Selection", "Select a row first.")
                return
            self._reject_request_by_id(request_id)
            load_filtered()
            self.signals.emit_all()

        approve_btn.clicked.connect(handle_approve)
        reject_btn.clicked.connect(handle_reject)

        dlg.exec()

    def _deduct_simple_leave(self, c, user_id, column, num_days, label, request_id=None):
        c.execute(f"SELECT {column} FROM Users WHERE id = ?", (user_id,))
        balance = float(c.fetchone()[0] or 0.0)
        if balance < num_days:
            raise ValueError(f"User has only {balance} days of {label} remaining.")

        c.execute(f"UPDATE Users SET {column} = {column} - ? WHERE id = ?", (num_days, user_id))

        if request_id is not None:
            # Reflect updated balance in LeaveRequests
            c.execute(f"SELECT {column} FROM Users WHERE id = ?", (user_id,))
            new_bal = float(c.fetchone()[0] or 0.0)
            c.execute("UPDATE LeaveRequests SET bal = ? WHERE id = ?", (new_bal, request_id))
            
    def _get_selected_request_id_from_table(self, table_widget: QTableWidget = None):
        """
        Return the selected request ID (int) from a QTableWidget or PaginatedTable.
        Debug mode: prints each retrieval attempt.
        """
        print("🔍 DEBUG: Entered _get_selected_request_id_from_table")

        # Default to paginated table if not given
        table_widget = table_widget or getattr(self, "table", None)
        if hasattr(table_widget, "table"):  # PaginatedTable
            print("🔍 Detected PaginatedTable wrapper, using .table")
            table_widget = table_widget.table

        if not table_widget:
            print("❌ No table_widget found")
            return None

        row = table_widget.currentRow()
        print(f"🔍 Selected row index: {row}")
        if row < 0:
            print("❌ No row is currently selected")
            return None

        # --- Try 1: Column 0 text ---
        item = table_widget.item(row, 0)
        if item:
            text_val = item.text().strip() if item.text() else ""
            print(f"🔍 Column 0 text: '{text_val}'")
            if text_val:
                try:
                    return int(text_val)
                except ValueError:
                    print("⚠️ Failed to convert text to int")

            # --- Try 2: Column 0 UserRole ---
            role_val = item.data(Qt.UserRole)
            print(f"🔍 Column 0 UserRole: {role_val}")
            if role_val is not None:
                try:
                    return int(role_val)
                except ValueError:
                    print("⚠️ Failed to convert UserRole to int")

        else:
            print("❌ No QTableWidgetItem found in column 0")

        # --- Try 3: Widget in column 0 ---
        widget = table_widget.cellWidget(row, 0)
        print(f"🔍 Widget in column 0: {widget}")
        if widget:
            try:
                w_text = getattr(widget, "text", lambda: None)()
                print(f"🔍 Widget text: '{w_text}'")
                if isinstance(w_text, str) and w_text.strip():
                    return int(w_text.strip())
            except Exception as e:
                print(f"⚠️ Error reading widget text: {e}")

        # --- Try 4: Ask PaginatedTable directly ---
        if hasattr(self, "table") and hasattr(self.table, "get_row_data"):
            try:
                row_data = self.table.get_row_data(row)
                print(f"🔍 get_row_data({row}) returned: {row_data}")
                if isinstance(row_data, dict) and "id" in row_data:
                    return int(row_data["id"])
            except Exception as e:
                print(f"⚠️ Error in get_row_data: {e}")

        print("❌ No ID could be determined from selection")
        return None


    def _approve_request_by_id(self, request_id: int | None = None):
        """
        Approve requests in batch based on the [12345678] code in notes.
        Handles Pending, Under Approval, and Rejected requests.
        Entire batch will be rejected if balance is insufficient for any request.
        """
        import re

        request_id = request_id or self._get_selected_request_id_from_table()
        if not request_id:
            QMessageBox.warning(self, "No Selection", "Please select a request first.")
            return

        performed_by = getattr(self, "user", {}).get("username", "system")
        performer_role = getattr(self, "user", {}).get("role", "")

        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()

            # fetch initial request
            c.execute("""
                SELECT lr.id, lr.user_id, lr.leave_type, lr.num_days, lr.status,
                    lr.replacement_leave, lr.start_date, lr.leave_source,
                    lr.notes, u.username, u.role
                FROM LeaveRequests lr
                JOIN Users u ON lr.user_id = u.id
                WHERE lr.id = ?
            """, (request_id,))
            row = c.fetchone()
            if not row:
                QMessageBox.warning(self, "Missing", "Request not found.")
                return

            (req_id, user_id, leave_type, num_days, status,
            replacement_str, start_date, prev_source,
            notes, target_username, target_role) = row

            # extract batch code
            match = re.search(r"\[(\d{8})\]", notes or "")
            code = match.group(1) if match else None
            if not code:
                QMessageBox.critical(self, "Error", "Request has no code in notes — cannot batch approve.")
                return

            # fetch all batch requests
            c.execute("""
                SELECT lr.id, lr.user_id, lr.leave_type, lr.num_days, lr.status,
                    lr.replacement_leave, lr.start_date, lr.leave_source,
                    u.username, u.role
                FROM LeaveRequests lr
                JOIN Users u ON lr.user_id = u.id
                WHERE lr.notes LIKE ?
            """, (f"%[{code}]%",))
            requests = c.fetchall()
            if not requests:
                QMessageBox.warning(self, "Missing", "No batch requests found for this code.")
                return

            try:
                # --- PRE-CHECK PHASE ---
                for (req_id, user_id, leave_type, num_days, status,
                    replacement_str, start_date, prev_source,
                    target_username, target_role) in requests:

                    norm = normalize_leave_type(leave_type)

                    # only check requests that might deduct balance
                    if status in ("Approved",):  
                        continue  

                    if norm != "working on off/ph/ot":
                        col_map = {
                            "sick leave": "SickLeave",
                            "annual leave": "TotalLeave",
                            "emergency leave": "TotalLeave",
                            "compassionate leave": "compassionateLeave",
                            "hospital leave": "hospital_leave",
                            "maternity leave": "pregnantLeave",
                            "cultivation leave": "cultivationLeave"
                        }
                        column = col_map.get(norm)
                        if column:
                            c.execute(f"SELECT {column} FROM Users WHERE id = ?", (user_id,))
                            balance = float(c.fetchone()[0] or 0.0)
                            if balance < num_days:
                                raise ValueError(
                                    f"User {target_username} has only {balance} days of {leave_type}, needs {num_days}."
                                )

                # --- APPROVAL PHASE (safe, all passed pre-check) ---
                for (req_id, user_id, leave_type, num_days, status,
                    replacement_str, start_date, prev_source,
                    target_username, target_role) in requests:

                    norm = normalize_leave_type(leave_type)
                    final_approver = False
                    leave_source = ""

                    # determine stage
                    if status == "Pending":
                        if performer_role.startswith("admin") and len(performer_role) == 6:
                            c.execute("UPDATE LeaveRequests SET status = 'Under Approval' WHERE id = ?", (req_id,))
                            log_action("EscalateToUnderApproval", performed_by, target_username, req_id,
                                    f"[{code}] Pending -> Under Approval by {performed_by}", None)
                            continue
                        else:
                            final_approver = True

                    elif status == "Under Approval":
                        if performer_role in ("admin", "it", "superadmin"):
                            final_approver = True
                        else:
                            QMessageBox.warning(self, "Permission",
                                                "Only the main admin (or IT/superadmin) can give final approval.")
                            return

                    elif status == "Rejected":
                        final_approver = True

                    elif status == "Approved":
                        continue

                    # final approval
                    if final_approver:
                        if norm == "working on off/ph/ot":
                            c.execute("UPDATE Users SET ReplacementLeave = ReplacementLeave + ? WHERE id = ?",
                                    (num_days, user_id))
                            c.execute("SELECT ReplacementLeave FROM Users WHERE id = ?", (user_id,))
                            bal = float(c.fetchone()[0] or 0.0)
                            c.execute("UPDATE LeaveRequests SET bal = ?, status = 'Approved', leave_source = ? WHERE id = ?",
                                    (bal, "ReplacementLeave", req_id))
                            leave_source = "ReplacementLeave"

                        else:
                            column = col_map.get(norm)
                            if column:
                                c.execute(f"SELECT {column} FROM Users WHERE id = ?", (user_id,))
                                balance = float(c.fetchone()[0] or 0.0)
                                c.execute(f"UPDATE Users SET {column} = {column} - ? WHERE id = ?", (num_days, user_id))
                                c.execute(f"SELECT {column} FROM Users WHERE id = ?", (user_id,))
                                new_bal = float(c.fetchone()[0] or 0.0)
                                c.execute("UPDATE LeaveRequests SET bal = ?, status = 'Approved', leave_source = ? WHERE id = ?",
                                        (new_bal, column, req_id))
                                leave_source = column
                            else:
                                ref_date = datetime.strptime(start_date, "%Y-%m-%d").date()
                                leave_source = deduct_annual_leave(c, user_id, num_days, ref_date)
                                c.execute("UPDATE LeaveRequests SET status = 'Approved', leave_source = ? WHERE id = ?",
                                        (leave_source, req_id))

                        log_action("Approve", performed_by, target_username, req_id,
                                f"[{code}] Approved by {performed_by}; leave_source={leave_source}; days={num_days}", None)

                conn.commit()
                self.signals.emit_all()
                QMessageBox.information(self, "Batch Approved",
                                        f"All requests with code [{code}] approved successfully.")

            except Exception as e:
                conn.rollback()
                QMessageBox.critical(self, "Error", f"Could not batch approve:\n{e}")
                return


    def _reject_request_by_id(self, request_id: int | None = None) -> None:
        """
        Reject requests in batch based on the [12345678] code in notes.
        Rolls back balances if previously Approved.
        Skips already rejected requests.
        """
        import re

        # resolve id if not provided
        request_id = request_id or self._get_selected_request_id_from_table()
        if not request_id:
            QMessageBox.warning(self, "No Selection", "Please select a request first.")
            return

        performed_by = getattr(self, "user", {}).get("username", "system")

        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()

            # fetch the initial request
            c.execute("""
                SELECT lr.id, lr.user_id, lr.leave_type, lr.num_days,
                    lr.status, lr.notes, lr.leave_source, u.username
                FROM LeaveRequests lr
                JOIN Users u ON lr.user_id = u.id
                WHERE lr.id = ?
            """, (request_id,))
            row = c.fetchone()
            if not row:
                QMessageBox.warning(self, "Missing", "Request not found.")
                return
            (req_id, user_id, leave_type, num_days,
            status, notes, leave_source, target_username) = row

            # extract code from notes
            match = re.search(r"\[(\d{8})\]", notes or "")
            code = match.group(1) if match else None
            if not code:
                QMessageBox.critical(self, "Error", "Request has no code in notes — cannot batch reject.")
                return

            # fetch all requests with this code
            c.execute("""
                SELECT lr.id, lr.user_id, lr.leave_type, lr.num_days,
                    lr.status, lr.notes, lr.leave_source, u.username
                FROM LeaveRequests lr
                JOIN Users u ON lr.user_id = u.id
                WHERE lr.notes LIKE ?
            """, (f"%[{code}]%",))
            requests = c.fetchall()
            if not requests:
                QMessageBox.warning(self, "Missing", "No batch requests found for this code.")
                return

            try:
                for (rid, ruser_id, rleave_type, rnum_days,
                    rstatus, rnotes, rleave_source, rusername) in requests:

                    # Skip if already rejected
                    if rstatus == "Rejected":
                        continue

                    # --- Rollback if previously approved ---
                    if rstatus == "Approved":
                        if rleave_source:
                            # leave_source is either a column or a breakdown string like "CF:1.0, Annual:2.0"
                            if ":" in rleave_source:
                                # refund annual/emergency breakdown
                                refund_annual_leave(c, ruser_id, rleave_source)
                            else:
                                # simple column refund
                                c.execute(f"""
                                    UPDATE Users SET {rleave_source} = {rleave_source} + ?
                                    WHERE id = ?
                                """, (rnum_days, ruser_id))
                            log_action(
                                "RollbackOnReject", performed_by, rusername, rid,
                                f"[{code}] Refunded {rnum_days} days to {rleave_source}", None, conn=conn
                            )

                    # --- Mark as rejected ---
                    new_notes = (rnotes or "") + " [REJECTED]"
                    c.execute("""
                        UPDATE LeaveRequests
                        SET status = 'Rejected', notes = ?
                        WHERE id = ?
                    """, (new_notes, rid))

                    log_action(
                        "Reject", performed_by, rusername, rid,
                        f"[{code}] Rejected by {performed_by}", None, conn=conn
                    )

                conn.commit()
                self.signals.emit_all()
                QMessageBox.information(self, "Batch Rejected",
                                        f"All requests with code [{code}] rejected successfully.")

            except Exception as e:
                conn.rollback()
                QMessageBox.critical(self, "Error", f"Could not batch reject:\n{e}")
                return



    def on_export(self):
        row_data = self.get_selected_row_data()
        if not row_data:
            QMessageBox.warning(self, "Select", "No request selected.")
            return

        rid = int(row_data[0])
        export_leave_to_excel(rid)
        QMessageBox.information(self, "Exported", "Excel exported.")




DATE_COL = 0
NAME_COL = 1

class HolidayEditorTab(QWidget):
    def __init__(self,user, shared_signal):
        super().__init__()
        self.user = user
        self.shared_signal = shared_signal
        self.shared_signal.calendar_updated.connect(self.load_table)

        self.holidays_data = {}
        self._debounce_timer = None

        self.init_ui()
        self.load_table()

    # ---------- UI ----------

    def init_ui(self):
        self.year_selector = QComboBox()
        current_year = QDate.currentDate().year()
        self.year_selector.addItems([str(y) for y in range(current_year, current_year + 5)])
        self.year_selector.currentTextChanged.connect(self.load_table)
        self.holiday_table = QTableWidget()
        # Load table after setting up everything
        self.load_table()

        # 📆 Inputs and buttons
        self.date_input = QDateEdit()
        self.date_input.setCalendarPopup(True)
        self.date_input.setDate(QDate.currentDate())

        self.name_input = QLineEdit()
        self.name_input.setPlaceholderText("Enter holiday name")

        self.every_year_checkbox = QCheckBox("Repeat every year")
        self.every_year_checkbox.setChecked(True)
        self.every_year_checkbox.setToolTip("Will apply to all years")

        self.add_btn = QPushButton("Add Holiday")
        self.add_btn.clicked.connect(self.add_holiday)

        self.delete_btn = QPushButton("Delete Selected")
        self.delete_btn.clicked.connect(self.delete_selected)

        self.save_btn = QPushButton("Save Changes")
        self.save_btn.clicked.connect(self.save_to_file)

        # Layouts
        input_layout = QHBoxLayout()
        input_layout.addWidget(self.date_input)
        input_layout.addWidget(self.name_input)
        input_layout.addWidget(self.every_year_checkbox)
        input_layout.addWidget(self.add_btn)

        button_layout = QHBoxLayout()
        button_layout.addWidget(self.delete_btn)
        button_layout.addStretch()
        button_layout.addWidget(self.save_btn)

        main_layout = QVBoxLayout()
        main_layout.addWidget(self.year_selector)
        main_layout.addLayout(input_layout)
        main_layout.addWidget(self.holiday_table)
        main_layout.addLayout(button_layout)


        self.setLayout(main_layout)


    # ---------- Data loading / painting ----------
    def add_holiday(self):
        date = self.date_input.date().toString("yyyy-MM-dd")
        name = self.name_input.text().strip()
        is_recurring = self.every_year_checkbox.isChecked()

        if not name:
            QMessageBox.warning(self, "Invalid Input", "Please enter a holiday name.")
            return
        if not date:
            QMessageBox.warning(self, "Invalid Date", "Please select a valid date.")
            return

        if is_recurring:
            scope = "defaults"
            key = date.split("-")[1] + "-" + date.split("-")[2]
            full_date = date
        else:
            scope = self.year_selector.currentText()
            key = date
            full_date = date

        try:
            if scope not in self.holidays_data:
                self.holidays_data[scope] = {}

            is_update = key in self.holidays_data[scope]
            old_name = self.holidays_data[scope].get(key)

            self.holidays_data[scope][key] = name

            if self.save_to_file():
                self.load_table()
                self.emit_calendar_updated_debounced()

                self.name_input.clear()
                self.date_input.setDate(QDate.currentDate())

                log_action(
                    action="Holiday Updated" if is_update else "Holiday Added",
                    performed_by=self.user["username"],
                    change_summary=f"{full_date} = {name}",
                    full_diff=json.dumps({
                        "date": full_date,
                        "scope": scope,
                        "old_name": old_name if is_update else None,
                        "new_name": name
                    }, ensure_ascii=False)
                )

        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to add holiday: {e}")

                
    def load_table(self):
        try:
            # Load data
            self.holidays_data = load_holiday_json() or {
                "defaults": {},
                str(QDate.currentDate().year()): {}
            }

            # Prepare data
            holidays = []
            current_year = self.year_selector.currentText()
            
            # Add year-specific holidays
            for date, name in self.holidays_data.get(current_year, {}).items():
                holidays.append((date, name, current_year, date))
                
            # Add default holidays
            for date, name in self.holidays_data.get("defaults", {}).items():
                holidays.append((f"{current_year}-{date}", name, "defaults", date))

            # Sort by date
            holidays.sort(key=lambda x: x[0])

            # Setup table
            self.holiday_table.setRowCount(len(holidays))
            self.holiday_table.setColumnCount(2)
            self.holiday_table.setHorizontalHeaderLabels(["Date", "Holiday Name"])

            # Populate table
            for row, (date, name, scope, key) in enumerate(holidays):
                date_item = QTableWidgetItem(date)
                name_item = QTableWidgetItem(name)
                
                # Set metadata
                meta = {
                    "scope": scope,
                    "key": key,
                    "full_date": date
                }
                date_item.setData(ROW_META_ROLE, meta)
                name_item.setData(ROW_META_ROLE, meta)
                
                self.holiday_table.setItem(row, 0, date_item)
                self.holiday_table.setItem(row, 1, name_item)

            self.holiday_table.resizeColumnsToContents()

        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to load holidays:\n{str(e)}")


    # ---------- Actions ----------

    def delete_selected(self):
        selected_row = self.holiday_table.currentRow()
        if selected_row < 0:
            QMessageBox.warning(self, "Error", "Please select a holiday to delete")
            return

        item = self.holiday_table.item(selected_row, 0)
        meta = item.data(ROW_META_ROLE)

        try:
            scope = meta["scope"]
            key = meta["key"]
            full_date = meta["full_date"]
            old_name = self.holidays_data[scope][key]

            del self.holidays_data[scope][key]

            self.save_to_file()
            self.load_table()
            QMessageBox.information(self, "Success", "Holiday deleted")
            self.holiday_table.clearSelection()

            log_action(
                action="Holiday Deleted",
                performed_by=self.user["username"],
                change_summary=f"{full_date} = {old_name}",
                full_diff=json.dumps({
                    "date": full_date,
                    "scope": scope,
                    "deleted_name": old_name
                }, ensure_ascii=False)
            )

        except Exception as e:
            QMessageBox.critical(self, "Error", f"Deletion failed:\n{str(e)}")

# Keep the save_to_file and emit_calendar_updated_debounced methods the same

    # ---------- Persistence ----------
    def save_to_file(self):
        # Validate data before saving
        if not isinstance(self.holidays_data, dict):
            QMessageBox.critical(self, "Error", "Invalid data format - not saving!")
            return False

        # Create backup
        backup_path = f"{HOLIDAYS_JSON}.bak"
        try:
            if os.path.exists(HOLIDAYS_JSON):
                shutil.copyfile(HOLIDAYS_JSON, backup_path)
        except Exception as e:
            QMessageBox.warning(self, "Warning", f"Couldn't create backup:\n{e}")
        allowed_years = [str(y) for y in range(QDate.currentDate().year() - 1, QDate.currentDate().year() + 10)]
        # Atomic save
        try:
            temp_path = f"{HOLIDAYS_JSON}.tmp"
            with open(temp_path, "w", encoding="utf-8") as f:
                json.dump(

                    {k: v for k, v in self.holidays_data.items() if k == "defaults" or k in allowed_years},
                    f,
                    indent=4,
                    ensure_ascii=False
                )
            
            # Verify the temp file
            with open(temp_path, "r", encoding="utf-8") as f:
                if not json.load(f):  # Check if file is empty
                    raise ValueError("Saved empty file!")
            
            os.replace(temp_path, HOLIDAYS_JSON)
            return True
            
        except Exception as e:
            print(f"SAVE ERROR: {e}")  # Debug
            QMessageBox.critical(
                self,
                "Save Failed",
                f"Failed to save holidays:\n{e}\n\nOriginal data preserved."
            )
            return False

    # ---------- Debounce calendar_updated ----------

    def emit_calendar_updated_debounced(self, delay_ms=75):
        if self._debounce_timer is None:
            self._debounce_timer = QTimer(self)
            self._debounce_timer.setSingleShot(True)
            self._debounce_timer.timeout.connect(self.shared_signal.calendar_updated.emit)
        self._debounce_timer.start(delay_ms)






if __name__ == '__main__':
    init_db()  # Ensure database exists
    
    app = QApplication(sys.argv)
    app.setStyle('Fusion')  # Modern style
    
    # Set default font
    font = QFont()
    font.setPointSize(15)
    app.setFont(font)
    
    login = LoginWindow()
    login.show()
    sys.exit(app.exec_())
