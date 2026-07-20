import sys
import os
import re
import csv
import json
import shutil
import sqlite3
import webbrowser
import urllib.request
from datetime import datetime, timedelta

try:
    import jdatetime
except ImportError:
    jdatetime = None

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill
except ImportError:
    openpyxl = None

from PySide6.QtCore import Qt, QSize, QTimer, QPropertyAnimation, QEasingCurve
from PySide6.QtGui import QAction, QPainter, QColor, QFont, QIcon, QKeySequence, QPalette, QLinearGradient
from PySide6.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QDialog,
    QVBoxLayout,
    QHBoxLayout,
    QGridLayout,
    QLabel,
    QPushButton,
    QLineEdit,
    QTextEdit,
    QComboBox,
    QSpinBox,
    QFileDialog,
    QMessageBox,
    QTableWidget,
    QTableWidgetItem,
    QHeaderView,
    QAbstractItemView,
    QTabWidget,
    QGroupBox,
    QFormLayout,
    QListWidget,
    QListWidgetItem,
    QSplitter,
    QFrame,
    QMenuBar,
    QStatusBar,
    QToolTip,
    QCheckBox,
    QProxyStyle,
    QStyle,
    QScrollArea,
    QGraphicsDropShadowEffect,
)

# مسیر کامل فایل مجوز استفاده از نرم‌افزار (این فایل باید در سیستم موجود باشد)
ACCESS_FILE = r"C:\Program Files (x86)\pass.txt"
# در صورت نبود فایل مجوز، برنامه بدون هیچ پیغامی بسته می‌شود
if not os.path.exists(ACCESS_FILE):
    sys.exit()

APP_ORG = "GapGPT-Legal"
APP_NAME = "LegalCaseManager"
APP_VERSION = "نسخه ۶.۰ | مدیریت هوشمند پرونده‌های حقوقی + رویدادها و اعلان بله"
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DB = os.path.join(BASE_DIR, "cases1.db")
DEFAULT_ATTACH_DIR = os.path.join(BASE_DIR, "case_documents")
DEFAULT_BACKUP_DIR = os.path.join(BASE_DIR, "backups")

PERSIAN_WEEKDAYS = ["شنبه", "یکشنبه", "دوشنبه", "سه‌شنبه", "چهارشنبه", "پنجشنبه", "جمعه"]
EVENT_TYPES = [
    "جلسه دادگاه", "وقت رسیدگی", "مهلت قانونی / اعتراض", "جلسه مشاوره با موکل",
    "تماس تلفنی", "یادآوری", "سایر",
]
EVENT_STATUSES = ["برنامه‌ریزی‌شده", "انجام‌شده", "لغوشده", "به تعویق افتاده"]


# ------------------------------------------------------------
# RTL Button Style
# ------------------------------------------------------------
class RTLProxyStyle(QProxyStyle):
    """
    این استایل سراسری تضمین می‌کند که متن دکمه‌ها (و سایر عناصری که به‌صورت
    وسط‌چین رسم می‌شوند) در برنامه به‌جای وسط/چپ، به‌درستی راست‌چین نمایش
    داده شوند. این مشکل به‌خاطر محدودیت شناخته‌شده‌ی Qt است که ویژگی
    text-align در stylesheet روی QPushButton اثر نمی‌گذارد.
    """

    def drawItemText(self, painter, rect, flags, pal, enabled, text, textRole=QPalette.NoRole):
        if flags & Qt.AlignHCenter:
            flags = (flags & ~Qt.AlignHCenter) | Qt.AlignRight
        super().drawItemText(painter, rect, flags, pal, enabled, text, textRole)


# ------------------------------------------------------------
# Database
# ------------------------------------------------------------
def connect_db():
    return sqlite3.connect(DB)


def init_db():
    os.makedirs(DEFAULT_ATTACH_DIR, exist_ok=True)
    os.makedirs(DEFAULT_BACKUP_DIR, exist_ok=True)
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS cases (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_number TEXT UNIQUE NOT NULL,
            case_type TEXT,
            subject TEXT,
            opponent TEXT,
            branch TEXT,
            archive TEXT,
            date TEXT,
            status TEXT,
            client_name TEXT,
            national_id TEXT,
            birth_date TEXT,
            phone TEXT,
            email TEXT,
            address TEXT,
            client_code TEXT,
            description TEXT,
            attachments TEXT,
            fee_agreement TEXT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS finances (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_number TEXT,
            payer_name TEXT,
            amount TEXT,
            pay_method TEXT,
            pay_date TEXT,
            description TEXT
        )
    """)
    # جدول تاریخچه رویدادهای پرونده (ثبت، تغییر وضعیت، ویرایش و ...)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS case_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_number TEXT,
            event TEXT,
            detail TEXT,
            event_date TEXT
        )
    """)
    # جدول رویدادها و جلسات (شامل رویدادهای دستی مانند وقت دادگاه و رویدادهای
    # خودکاری که از ویرایش/ثبت پرونده تولید می‌شوند). این جدول مبنای گزارش
    # هفتگی ارسال‌شده به ربات بله است.
    cur.execute("""
        CREATE TABLE IF NOT EXISTS events (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_number TEXT,
            title TEXT,
            event_type TEXT,
            event_date TEXT,
            event_time TEXT,
            location TEXT,
            notes TEXT,
            status TEXT,
            source TEXT,
            created_at TEXT
        )
    """)
    # جدول دفترچه یادداشت (کارها/یادداشت‌های دارای بازه تاریخی از - تا، با
    # قابلیت اتصال به یک پرونده و تیک انجام‌شده/انجام‌نشده)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_number TEXT,
            title TEXT,
            description TEXT,
            date_from TEXT,
            date_to TEXT,
            done INTEGER DEFAULT 0,
            done_date TEXT,
            created_at TEXT
        )
    """)
    defaults = {
        "office_name": "دفتر وکالت",
        "profile_name": "",
        "profile_title": "وکیل پایه یک دادگستری",
        "profile_license": "",
        "office_phone": "",
        "office_address": "",
        "attach_dir": DEFAULT_ATTACH_DIR,
        "backup_dir": DEFAULT_BACKUP_DIR,
        "default_pay_method": "کارت به کارت",
        "theme": "dark",
        "font_size": "13",
        "radius": "14",
        "density": "normal",
        # ---- پالت رنگی مدرن پیش‌فرض (بنفش/نیلی حرفه‌ای) ----
        "accent": "#6366F1",
        "bg": "#0B1120",
        "panel": "#111827",
        "card": "#1A2236",
        "text": "#F1F5F9",
        "muted": "#8B96AC",
        "border": "#26314A",
        "input": "#0F1626",
        "button": "#6366F1",
        "button_text": "#FFFFFF",
        "danger": "#F43F5E",
        "success": "#22C55E",
        "warning": "#F59E0B",
        # تنظیمات ربات بله برای ارسال گزارش هفتگی رویدادها
        "bale_token": "",
        "bale_chat_id": "",
        "bale_auto_send": "0",
        "bale_report_day": "شنبه",
        "bale_report_time": "08:00",
        "bale_last_sent_week": "",
        "startup_reminder": "1",
    }
    for k, v in defaults.items():
        cur.execute("INSERT OR IGNORE INTO settings(key, value) VALUES(?, ?)", (k, v))
    conn.commit()
    conn.close()


def get_setting(key, default=""):
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("SELECT value FROM settings WHERE key=?", (key,))
    row = cur.fetchone()
    conn.close()
    return row[0] if row else default


def set_setting(key, value):
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO settings(key, value) VALUES(?, ?)
        ON CONFLICT(key) DO UPDATE SET value=excluded.value
    """, (key, str(value)))
    conn.commit()
    conn.close()


# ------------------------------------------------------------
# Helpers
# ------------------------------------------------------------
def jalali_today():
    if jdatetime:
        return jdatetime.date.today().strftime("%Y/%m/%d")
    return datetime.today().strftime("%Y/%m/%d")


def jalali_now_datetime():
    if jdatetime:
        return jdatetime.datetime.now().strftime("%Y/%m/%d - %H:%M")
    return datetime.now().strftime("%Y/%m/%d - %H:%M")


def jalali_now_time():
    if jdatetime:
        return jdatetime.datetime.now().strftime("%H:%M")
    return datetime.now().strftime("%H:%M")


def numeric_value(value):
    if value is None:
        return 0
    s = str(value)
    s = s.replace(",", "").replace("٬", "").replace("تومان", "").strip()
    s = re.sub(r"[^\d\-]", "", s)
    try:
        return int(s) if s else 0
    except Exception:
        return 0


def format_toman(value):
    return f"{numeric_value(value):,} تومان"


def html_escape(s):
    if s is None:
        return ""
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&#039;")
    )


def safe_folder_name(name):
    name = str(name or "").strip()
    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    return name or "case"


def get_attach_dir():
    path = get_setting("attach_dir", DEFAULT_ATTACH_DIR)
    os.makedirs(path, exist_ok=True)
    return path


def get_backup_dir():
    path = get_setting("backup_dir", DEFAULT_BACKUP_DIR)
    os.makedirs(path, exist_ok=True)
    return path


def get_case_folder(case_number):
    folder = os.path.join(get_attach_dir(), safe_folder_name(case_number))
    os.makedirs(folder, exist_ok=True)
    return folder


def open_path(path):
    if not path:
        return
    if sys.platform.startswith("win"):
        os.startfile(path)
    elif sys.platform == "darwin":
        os.system(f'open "{path}"')
    else:
        os.system(f'xdg-open "{path}"')


def show_error(parent, text):
    QMessageBox.critical(parent, "خطا", text)


def show_info(parent, text):
    QMessageBox.information(parent, "پیام سامانه", text)


def show_warning(parent, text):
    QMessageBox.warning(parent, "هشدار", text)


def ask_confirm(parent, title, text):
    result = QMessageBox.question(
        parent, title, text, QMessageBox.Yes | QMessageBox.No, QMessageBox.No
    )
    return result == QMessageBox.Yes


def is_valid_email(value):
    value = (value or "").strip()
    if not value:
        return True
    return re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", value) is not None


def is_valid_national_id(value):
    value = (value or "").strip()
    if not value:
        return True
    return value.isdigit() and len(value) == 10


def open_html_in_browser(html):
    """
    برای اطمینان کامل از باز شدن گزارش در مرورگر پیش‌فرض سیستم (و جلوگیری از
    باز شدن ناخواسته‌ی فروشگاه ویندوز)، ابتدا محتوای HTML را در یک فایل موقت
    ذخیره کرده و سپس آن را از طریق مسیر فایل (file://) باز می‌کنیم.
    """
    temp_file_path = os.path.join(BASE_DIR, "temp_report.html")
    try:
        with open(temp_file_path, "w", encoding="utf-8") as f:
            f.write(html)
        webbrowser.open("file://" + temp_file_path)
    except Exception as e:
        show_error(None, f"در باز کردن گزارش خطایی رخ داد:\n{e}")


def get_next_archive_number():
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("SELECT COUNT(*) FROM cases")
    count = cur.fetchone()[0] or 0
    conn.close()
    return str(count + 1)


def case_exists(case_number, exclude_id=None):
    conn = connect_db()
    cur = conn.cursor()
    if exclude_id:
        cur.execute("SELECT id FROM cases WHERE case_number=? AND id<>?", (case_number, exclude_id))
    else:
        cur.execute("SELECT id FROM cases WHERE case_number=?", (case_number,))
    row = cur.fetchone()
    conn.close()
    return row is not None


def get_case_by_number(case_number):
    conn = connect_db()
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("SELECT * FROM cases WHERE case_number=?", (case_number,))
    row = cur.fetchone()
    conn.close()
    return row


def get_all_case_numbers():
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("SELECT case_number FROM cases ORDER BY CAST(case_number AS INTEGER) ASC")
    rows = [r[0] for r in cur.fetchall()]
    conn.close()
    return rows


def get_finances_by_case(case_number):
    conn = connect_db()
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("""
        SELECT * FROM finances
        WHERE case_number=?
        ORDER BY id DESC
    """, (case_number,))
    rows = cur.fetchall()
    conn.close()
    return rows


def log_case_event(case_number, event, detail=""):
    """
    ثبت یک رویداد در تاریخچه‌ی پرونده (ایجاد، ویرایش، تغییر وضعیت و ...).
    به‌درخواست کاربر، این رویدادها به‌صورت خودکار در جدول «رویدادها» نیز
    ثبت می‌شوند تا هم در تب رویدادها دیده شوند و هم در گزارش هفتگی بله بیایند.
    """
    conn = connect_db()
    cur = conn.cursor()
    full_dt = jalali_now_datetime()
    cur.execute("""
        INSERT INTO case_history (case_number, event, detail, event_date)
        VALUES (?, ?, ?, ?)
    """, (case_number, event, detail, full_dt))
    cur.execute("""
        INSERT INTO events (
            case_number, title, event_type, event_date, event_time,
            location, notes, status, source, created_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        case_number, event, "رویداد سیستمی", jalali_today(), jalali_now_time(),
        "", detail, "انجام‌شده", "خودکار (تاریخچه پرونده)", full_dt,
    ))
    conn.commit()
    conn.close()


def get_case_history(case_number):
    conn = connect_db()
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("""
        SELECT * FROM case_history
        WHERE case_number=?
        ORDER BY id DESC
    """, (case_number,))
    rows = cur.fetchall()
    conn.close()
    return rows


# -------------------- رویدادها و جلسات --------------------
def add_event(case_number, title, event_type, event_date, event_time="",
              location="", notes="", status="برنامه‌ریزی‌شده", source="دستی"):
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO events (
            case_number, title, event_type, event_date, event_time,
            location, notes, status, source, created_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (case_number, title, event_type, event_date, event_time,
          location, notes, status, source, jalali_now_datetime()))
    conn.commit()
    new_id = cur.lastrowid
    conn.close()
    return new_id


def update_event(event_id, data):
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("""
        UPDATE events SET
            case_number=:case_number, title=:title, event_type=:event_type,
            event_date=:event_date, event_time=:event_time, location=:location,
            notes=:notes, status=:status
        WHERE id=:id
    """, {**data, "id": event_id})
    conn.commit()
    conn.close()


def delete_event_row(event_id):
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM events WHERE id=?", (event_id,))
    conn.commit()
    conn.close()


def set_event_status(event_id, status):
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("UPDATE events SET status=? WHERE id=?", (status, event_id))
    conn.commit()
    conn.close()


def get_events(case_number=None, date_from=None, date_to=None, search=None, status=None):
    conn = connect_db()
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    sql = "SELECT * FROM events WHERE 1=1"
    params = []
    if case_number:
        sql += " AND case_number=?"
        params.append(case_number)
    if date_from:
        sql += " AND event_date>=?"
        params.append(date_from)
    if date_to:
        sql += " AND event_date<=?"
        params.append(date_to)
    if status and status != "همه وضعیت‌ها":
        sql += " AND status=?"
        params.append(status)
    if search:
        like = f"%{search}%"
        sql += " AND (title LIKE ? OR notes LIKE ? OR case_number LIKE ? OR location LIKE ?)"
        params.extend([like] * 4)
    sql += " ORDER BY event_date ASC, event_time ASC"
    cur.execute(sql, params)
    rows = cur.fetchall()
    conn.close()
    return rows


def get_event_by_id(event_id):
    conn = connect_db()
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("SELECT * FROM events WHERE id=?", (event_id,))
    row = cur.fetchone()
    conn.close()
    return row


# -------------------- دفترچه یادداشت (کارها / مهلت‌ها) --------------------
def add_task(case_number, title, description, date_from, date_to):
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO tasks (
            case_number, title, description, date_from, date_to,
            done, done_date, created_at
        ) VALUES (?, ?, ?, ?, ?, 0, '', ?)
    """, (case_number, title, description, date_from, date_to, jalali_now_datetime()))
    conn.commit()
    new_id = cur.lastrowid
    conn.close()
    return new_id


def update_task(task_id, data):
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("""
        UPDATE tasks SET
            case_number=:case_number, title=:title, description=:description,
            date_from=:date_from, date_to=:date_to
        WHERE id=:id
    """, {**data, "id": task_id})
    conn.commit()
    conn.close()


def delete_task_row(task_id):
    conn = connect_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM tasks WHERE id=?", (task_id,))
    conn.commit()
    conn.close()


def set_task_done(task_id, done):
    conn = connect_db()
    cur = conn.cursor()
    done_date = jalali_now_datetime() if done else ""
    cur.execute("UPDATE tasks SET done=?, done_date=? WHERE id=?", (1 if done else 0, done_date, task_id))
    conn.commit()
    conn.close()


def get_tasks(case_number=None, search=None, done=None):
    conn = connect_db()
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    sql = "SELECT * FROM tasks WHERE 1=1"
    params = []
    if case_number:
        sql += " AND case_number=?"
        params.append(case_number)
    if done is not None:
        sql += " AND done=?"
        params.append(1 if done else 0)
    if search:
        like = f"%{search}%"
        sql += " AND (title LIKE ? OR description LIKE ? OR case_number LIKE ?)"
        params.extend([like] * 3)
    sql += " ORDER BY done ASC, (date_to='') ASC, date_to ASC, id DESC"
    cur.execute(sql, params)
    rows = cur.fetchall()
    conn.close()
    return rows


def get_task_by_id(task_id):
    conn = connect_db()
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("SELECT * FROM tasks WHERE id=?", (task_id,))
    row = cur.fetchone()
    conn.close()
    return row


def get_week_range(offset_weeks=0):
    """بازه‌ی هفته (شنبه تا جمعه) را بر اساس تقویم شمسی برمی‌گرداند؛
    خروجی فهرستی از هفت جفت (نام روز، تاریخ شمسی) است."""
    if jdatetime:
        today = jdatetime.date.today()
        weekday = today.weekday()  # شنبه = 0 ... جمعه = 6
        start = today - jdatetime.timedelta(days=weekday) + jdatetime.timedelta(days=7 * offset_weeks)
        days = []
        for i in range(7):
            d = start + jdatetime.timedelta(days=i)
            days.append((PERSIAN_WEEKDAYS[i], d.strftime("%Y/%m/%d")))
        return days
    else:
        today = datetime.today()
        start = today - timedelta(days=today.weekday()) + timedelta(days=7 * offset_weeks)
        days = []
        for i in range(7):
            d = start + timedelta(days=i)
            days.append((PERSIAN_WEEKDAYS[i], d.strftime("%Y/%m/%d")))
        return days


def current_persian_weekday():
    if jdatetime:
        return PERSIAN_WEEKDAYS[jdatetime.date.today().weekday()]
    return PERSIAN_WEEKDAYS[datetime.today().weekday()]


def current_week_key(offset_weeks=0):
    days = get_week_range(offset_weeks)
    return days[0][1]


def build_weekly_report_text(offset_weeks=0):
    """متن گزارش هفتگی رویدادها را به تفکیک روزهای هفته (شنبه تا جمعه) می‌سازد."""
    days = get_week_range(offset_weeks)
    office = get_setting("office_name", "دفتر وکالت")
    title_line = "📋 گزارش هفتگی رویدادها و جلسات" if offset_weeks == 0 else "📋 گزارش رویدادها و جلسات هفته آینده"
    lines = [f"{title_line} — {office}", f"بازه: {days[0][1]} تا {days[-1][1]}", ""]
    any_event = False
    for name, date_str in days:
        evs = [e for e in get_events(date_from=date_str, date_to=date_str) if e["event_type"] != "رویداد سیستمی"]
        lines.append(f"📅 {name} ({date_str}):")
        if not evs:
            lines.append("   - رویدادی ثبت نشده است")
        else:
            any_event = True
            for e in evs:
                t = f"   📄 {e['title']}"
                if e["event_time"]:
                    t += f" — ساعت {e['event_time']}"
                if e["case_number"]:
                    t += f" — پرونده {e['case_number']}"
                lines.append(t)
        lines.append("")
    if not any_event:
        lines.append("در این هفته هیچ رویداد یا جلسه‌ای ثبت نشده است.")
    return "\n".join(lines)


def build_tasks_report_text(filter_type="همه کارها"):
    """متن گزارش دفترچه یادداشت (کارها/مهلت‌ها) را بر اساس فیلتر انتخابی می‌سازد."""
    office = get_setting("office_name", "دفتر وکالت")
    title_map = {
        "همه کارها": "📓 گزارش کامل دفترچه یادداشت",
        "کارهای انجام‌نشده": "📓 گزارش کارهای انجام‌نشده",
        "کارهای انجام‌شده": "📓 گزارش کارهای انجام‌شده",
        "مهلت‌های این هفته": "📓 گزارش مهلت‌های این هفته",
    }
    lines = [f"{title_map.get(filter_type, '📓 گزارش دفترچه یادداشت')} — {office}", ""]
    if filter_type == "کارهای انجام‌نشده":
        rows = get_tasks(done=False)
    elif filter_type == "کارهای انجام‌شده":
        rows = get_tasks(done=True)
    elif filter_type == "مهلت‌های این هفته":
        week = get_week_range(0)
        rows = [
            t for t in get_tasks()
            if t["date_to"] and week[0][1] <= t["date_to"] <= week[-1][1]
        ]
    else:
        rows = get_tasks()
    if not rows:
        lines.append("موردی برای نمایش وجود ندارد.")
        return "\n".join(lines)
    for t in rows:
        status_icon = "✅" if t["done"] else "🔲"
        line = f"{status_icon} {t['title']}"
        if t["case_number"]:
            line += f" — پرونده {t['case_number']}"
        if t["date_from"] or t["date_to"]:
            line += f" — بازه: {t['date_from'] or '-'} تا {t['date_to'] or '-'}"
        lines.append(line)
        if t["description"]:
            lines.append(f"   📝 {t['description']}")
    return "\n".join(lines)


def send_bale_message(token, chat_id, text):
    """ارسال پیام از طریق ربات بله (Bale Messenger Bot API)."""
    token = (token or "").strip()
    chat_id = (chat_id or "").strip()
    if not token or not chat_id:
        return False, "توکن ربات یا شناسه چت بله در تنظیمات وارد نشده است."
    try:
        url = f"https://tapi.bale.ai/bot{token}/sendMessage"
        payload = json.dumps({"chat_id": chat_id, "text": text}).encode("utf-8")
        req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            body = resp.read().decode("utf-8", errors="ignore")
            data = json.loads(body) if body else {}
            if data.get("ok"):
                return True, "پیام با موفقیت برای ربات بله ارسال شد."
            return False, data.get("description", "پاسخ نامعتبر از سرور بله دریافت شد.")
    except Exception as e:
        return False, str(e)


def export_rows_to_csv(path, headers, rows):
    """خروجی CSV سازگار با اکسل (با پشتیبانی کامل از حروف فارسی)"""
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for r in rows:
            writer.writerow(r)


def export_rows_to_xlsx(path, headers, rows, title="گزارش"):
    """خروجی اکسل واقعی (xlsx) در صورت نصب بودن کتابخانه openpyxl"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title[:30] if title else "Sheet1"
    ws.sheet_view.rightToLeft = True
    header_fill = PatternFill(start_color="1A2236", end_color="1A2236", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
    for row in rows:
        ws.append(list(row))
    for col_idx, header in enumerate(headers, start=1):
        max_len = len(str(header))
        for row in rows:
            val = row[col_idx - 1]
            max_len = max(max_len, len(str(val)) if val is not None else 0)
        ws.column_dimensions[chr(64 + col_idx) if col_idx <= 26 else "A"].width = min(max_len + 4, 45)
    wb.save(path)


def apply_rtl_alignment(widget):
    """راست‌چین کردن خودکار محتوای تمام فیلدهای متنی داخل یک ویجت/دیالوگ.
    در محیط راست‌به‌چپ، متن داخل QLineEdit/QTextEdit به‌صورت پیش‌فرض چپ‌چین
    نمایش داده می‌شود مگر این‌که صراحتاً راست‌چین شود."""
    for le in widget.findChildren(QLineEdit):
        le.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        le.setLayoutDirection(Qt.RightToLeft)
    for te in widget.findChildren(QTextEdit):
        te.setAlignment(Qt.AlignRight)
        te.setLayoutDirection(Qt.RightToLeft)
    for cb in widget.findChildren(QComboBox):
        cb.setLayoutDirection(Qt.RightToLeft)
    for pb in widget.findChildren(QPushButton):
        pb.setLayoutDirection(Qt.RightToLeft)


# ------------------------------------------------------------
# Widgets
# ------------------------------------------------------------
class JalaliDateLineEdit(QLineEdit):
    def __init__(self):
        super().__init__()
        self.setPlaceholderText("مثلاً 1403/05/20")
        self.setToolTip("تاریخ را به فرمت شمسی و با ممیز (/) وارد کنید")
        self.setText(jalali_today())
        self.setAlignment(Qt.AlignRight | Qt.AlignVCenter)


class TimeLineEdit(QLineEdit):
    def __init__(self):
        super().__init__()
        self.setPlaceholderText("مثلاً 10:30")
        self.setToolTip("ساعت را به فرمت HH:MM وارد کنید")
        self.setAlignment(Qt.AlignRight | Qt.AlignVCenter)


class ThousandSeparatorLineEdit(QLineEdit):
    def __init__(self):
        super().__init__()
        self.setPlaceholderText("مثلاً 25,000,000")
        self.setToolTip("مبلغ را به تومان و بدون کسری وارد کنید؛ جداکننده هزارگان خودکار است")
        self.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.textChanged.connect(self._format)

    def _format(self):
        old = self.text()
        val = numeric_value(old)
        if old.strip() == "":
            return
        new = f"{val:,}"
        if old != new:
            pos = self.cursorPosition()
            self.blockSignals(True)
            self.setText(new)
            self.blockSignals(False)
            self.setCursorPosition(min(pos + 1, len(new)))

    def value(self):
        return numeric_value(self.text())

    def setValue(self, value):
        self.setText(f"{numeric_value(value):,}")


class StatCard(QFrame):
    """کارت آماری داشبورد با نوار رنگی سمت راست و طراحی مدرن."""

    def __init__(self, title, value="0", subtitle="", color="#6366F1", icon="📊"):
        super().__init__()
        self.setObjectName("StatCard")
        self.color = color
        panel = get_setting("card", "#1A2236")
        border = get_setting("border", "#26314A")
        text_color = get_setting("text", "#F1F5F9")
        muted = get_setting("muted", "#8B96AC")
        self.setStyleSheet(f"""
            QFrame#StatCard {{
                background: {panel};
                border: 1px solid {border};
                border-right: 4px solid {color};
                border-radius: 14px;
            }}
        """)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(6)
        top_row = QHBoxLayout()
        icon_lbl = QLabel(icon)
        icon_lbl.setStyleSheet(f"font-size: 18px; background: transparent; color:{color};")
        self.title_lbl = QLabel(title)
        self.title_lbl.setObjectName("StatTitle")
        self.title_lbl.setStyleSheet(f"color:{muted}; font-size:12px; background: transparent;")
        top_row.addWidget(self.title_lbl, 1)
        top_row.addWidget(icon_lbl, 0)
        self.value_lbl = QLabel(value)
        self.value_lbl.setObjectName("StatValue")
        self.value_lbl.setStyleSheet(f"color:{text_color}; font-size:21px; font-weight:800; background: transparent;")
        self.value_lbl.setWordWrap(True)
        self.sub_lbl = QLabel(subtitle)
        self.sub_lbl.setObjectName("StatSub")
        self.sub_lbl.setStyleSheet(f"color:{muted}; font-size:11px; background: transparent;")
        self.sub_lbl.setWordWrap(True)
        layout.addLayout(top_row)
        layout.addWidget(self.value_lbl)
        layout.addWidget(self.sub_lbl)

    def set_values(self, value, subtitle=""):
        self.value_lbl.setText(str(value))
        self.sub_lbl.setText(str(subtitle))


class DashboardChart(QWidget):
    def __init__(self):
        super().__init__()
        self.data = {}
        self.setMinimumHeight(260)

    def set_data(self, data):
        self.data = data or {}
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        rect = self.rect().adjusted(16, 16, -16, -16)
        painter.setPen(QColor(get_setting("border", "#26314A")))
        painter.setBrush(QColor(get_setting("card", "#1A2236")))
        painter.drawRoundedRect(rect, 16, 16)
        if not self.data:
            painter.setPen(QColor(get_setting("muted", "#8B96AC")))
            painter.drawText(rect, Qt.AlignCenter, "هنوز پرونده‌ای برای رسم نمودار ثبت نشده است")
            return
        colors = [
            QColor("#6366F1"),
            QColor("#22C55E"),
            QColor("#F59E0B"),
            QColor("#F43F5E"),
            QColor("#8B5CF6"),
            QColor("#06B6D4"),
        ]
        total = sum(self.data.values())
        if total <= 0:
            return
        bar_area = rect.adjusted(24, 48, -24, -48)
        painter.setPen(QColor(get_setting("text", "#F1F5F9")))
        font = painter.font()
        font.setBold(True)
        font.setPointSize(11)
        painter.setFont(font)
        painter.drawText(rect.adjusted(0, 8, 0, 0), Qt.AlignTop | Qt.AlignHCenter, "توزیع پرونده‌ها بر اساس نوع دعوی")
        max_val = max(self.data.values())
        count = len(self.data)
        gap = 18
        bar_w = max(30, int((bar_area.width() - gap * (count + 1)) / max(count, 1)))
        x = bar_area.left() + gap
        base_y = bar_area.bottom()
        font.setBold(False)
        font.setPointSize(9)
        painter.setFont(font)
        for i, (label, val) in enumerate(self.data.items()):
            color = colors[i % len(colors)]
            bh = int((val / max_val) * max(30, bar_area.height() - 40))
            y = base_y - bh
            grad = QLinearGradient(x, y, x, base_y)
            grad.setColorAt(0, color.lighter(115))
            grad.setColorAt(1, color.darker(115))
            painter.setBrush(grad)
            painter.setPen(Qt.NoPen)
            painter.drawRoundedRect(x, y, bar_w, bh, 8, 8)
            painter.setPen(QColor(get_setting("text", "#F1F5F9")))
            painter.drawText(x, y - 24, bar_w, 20, Qt.AlignCenter, str(val))
            painter.setPen(QColor(get_setting("muted", "#8B96AC")))
            painter.drawText(x - 10, base_y + 8, bar_w + 20, 28, Qt.AlignCenter, str(label))
            x += bar_w + gap


# ------------------------------------------------------------
# Settings Dialog
# ------------------------------------------------------------
class SettingsDialog(QDialog):
    PRESETS = {
        "بنفش مدرن (پیش‌فرض)": {
            "bg": "#0B1120", "panel": "#111827", "card": "#1A2236", "text": "#F1F5F9",
            "muted": "#8B96AC", "border": "#26314A", "input": "#0F1626", "button": "#6366F1",
            "button_text": "#FFFFFF", "accent": "#6366F1", "danger": "#F43F5E",
            "success": "#22C55E", "warning": "#F59E0B",
        },
        "تیره حرفه‌ای آبی": {
            "bg": "#0F172A", "panel": "#111827", "card": "#1E293B", "text": "#F8FAFC",
            "muted": "#94A3B8", "border": "#334155", "input": "#020617", "button": "#2563EB",
            "button_text": "#FFFFFF", "accent": "#3B82F6", "danger": "#EF4444",
            "success": "#10B981", "warning": "#F59E0B",
        },
        "روشن مینیمال": {
            "bg": "#F4F6FB", "panel": "#FFFFFF", "card": "#FFFFFF", "text": "#0F172A",
            "muted": "#64748B", "border": "#DCE3EE", "input": "#FFFFFF", "button": "#4F46E5",
            "button_text": "#FFFFFF", "accent": "#4F46E5", "danger": "#DC2626",
            "success": "#059669", "warning": "#D97706",
        },
        "کلاسیک وکالت": {
            "bg": "#F5EFE6", "panel": "#FFF8EA", "card": "#FFFFFF", "text": "#2C1810",
            "muted": "#7C5E45", "border": "#C9A66B", "input": "#FFFDF7", "button": "#7C2D12",
            "button_text": "#FFFFFF", "accent": "#92400E", "danger": "#991B1B",
            "success": "#166534", "warning": "#A16207",
        },
        "ذغالی طلایی": {
            "bg": "#111111", "panel": "#181818", "card": "#222222", "text": "#F8FAFC",
            "muted": "#A3A3A3", "border": "#3F3F46", "input": "#0A0A0A", "button": "#B45309",
            "button_text": "#FFFFFF", "accent": "#F59E0B", "danger": "#EF4444",
            "success": "#22C55E", "warning": "#EAB308",
        },
        "زمردی شب": {
            "bg": "#06120F", "panel": "#0B1F19", "card": "#0F2A22", "text": "#ECFDF5",
            "muted": "#8FB6A9", "border": "#1F4438", "input": "#081813", "button": "#10B981",
            "button_text": "#052E20", "accent": "#34D399", "danger": "#F87171",
            "success": "#34D399", "warning": "#FBBF24",
        },
    }

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("تنظیمات سامانه مدیریت پرونده")
        self.setMinimumSize(820, 660)
        self.setLayoutDirection(Qt.RightToLeft)
        main = QVBoxLayout(self)
        main.setContentsMargins(18, 18, 18, 18)
        main.setSpacing(12)

        header = QLabel("⚙️  تنظیمات سامانه")
        header.setStyleSheet("font-size:18px; font-weight:800;")
        main.addWidget(header)

        tabs = QTabWidget()

        # Office
        office_tab = QWidget()
        office_form = QFormLayout(office_tab)
        office_form.setSpacing(10)
        self.office_name = QLineEdit(get_setting("office_name"))
        self.office_name.setPlaceholderText("مثلاً: موسسه حقوقی عدالت‌گستر")
        self.profile_name = QLineEdit(get_setting("profile_name"))
        self.profile_name.setPlaceholderText("نام و نام خانوادگی وکیل یا مدیر دفتر")
        self.profile_title = QLineEdit(get_setting("profile_title"))
        self.profile_title.setPlaceholderText("مثلاً: وکیل پایه یک دادگستری")
        self.profile_license = QLineEdit(get_setting("profile_license"))
        self.profile_license.setPlaceholderText("شماره پروانه وکالت")
        self.office_phone = QLineEdit(get_setting("office_phone"))
        self.office_phone.setPlaceholderText("شماره تماس دفتر")
        self.office_address = QTextEdit(get_setting("office_address"))
        self.office_address.setPlaceholderText("نشانی کامل دفتر که در سربرگ چاپ‌ها نمایش داده می‌شود")
        self.office_address.setMaximumHeight(70)
        office_form.addRow("نام دفتر / موسسه:", self.office_name)
        office_form.addRow("نام وکیل / مدیر:", self.profile_name)
        office_form.addRow("سمت / عنوان شغلی:", self.profile_title)
        office_form.addRow("شماره پروانه وکالت:", self.profile_license)
        office_form.addRow("تلفن تماس دفتر:", self.office_phone)
        office_form.addRow("نشانی دفتر:", self.office_address)

        # System
        system_tab = QWidget()
        system_form = QFormLayout(system_tab)
        system_form.setSpacing(10)
        self.attach_dir = QLineEdit(get_setting("attach_dir", DEFAULT_ATTACH_DIR))
        self.attach_dir.setToolTip("مسیر ذخیره‌سازی اسناد و ضمائم پرونده‌ها روی سیستم")
        browse_btn = QPushButton("انتخاب مسیر...")
        browse_btn.clicked.connect(self.browse_attach_dir)
        attach_row = QHBoxLayout()
        attach_row.addWidget(self.attach_dir)
        attach_row.addWidget(browse_btn)
        self.backup_dir = QLineEdit(get_setting("backup_dir", DEFAULT_BACKUP_DIR))
        backup_browse_btn = QPushButton("انتخاب مسیر...")
        backup_browse_btn.clicked.connect(self.browse_backup_dir)
        backup_row = QHBoxLayout()
        backup_row.addWidget(self.backup_dir)
        backup_row.addWidget(backup_browse_btn)
        self.default_pay_method = QComboBox()
        self.default_pay_method.addItems([
            "نقدی", "کارت به کارت", "واریز به حساب", "دستگاه کارتخوان", "چک", "سایر",
        ])
        self.default_pay_method.setCurrentText(get_setting("default_pay_method", "کارت به کارت"))
        self.font_size = QSpinBox()
        self.font_size.setRange(10, 20)
        self.font_size.setValue(int(get_setting("font_size", "13")))
        self.font_size.setSuffix(" px")
        self.radius = QSpinBox()
        self.radius.setRange(0, 30)
        self.radius.setValue(int(get_setting("radius", "14")))
        self.radius.setSuffix(" px")
        self.density = QComboBox()
        self.density.addItems(["compact", "normal", "comfortable"])
        self.density.setCurrentText(get_setting("density", "normal"))
        self.startup_reminder = QComboBox()
        self.startup_reminder.addItems(["فعال", "غیرفعال"])
        self.startup_reminder.setCurrentText("فعال" if get_setting("startup_reminder", "1") == "1" else "غیرفعال")
        system_form.addRow("مسیر ذخیره اسناد پرونده‌ها:", attach_row)
        system_form.addRow("مسیر ذخیره پشتیبان‌ها:", backup_row)
        system_form.addRow("روش پرداخت پیش‌فرض:", self.default_pay_method)
        system_form.addRow("اندازه فونت رابط کاربری:", self.font_size)
        system_form.addRow("میزان گردی گوشه‌ها:", self.radius)
        system_form.addRow("تراکم فضای رابط کاربری:", self.density)
        system_form.addRow("یادآور رویدادهای امروز/فردا هنگام باز شدن برنامه:", self.startup_reminder)
        backup_box = QGroupBox("پشتیبان‌گیری و بازیابی اطلاعات")
        backup_layout = QHBoxLayout(backup_box)
        backup_now_btn = QPushButton("🗄  تهیه پشتیبان اکنون")
        restore_btn = QPushButton("♻️  بازیابی از فایل پشتیبان")
        backup_now_btn.setToolTip("یک نسخه پشتیبان کامل از پایگاه داده در مسیر پشتیبان ذخیره می‌شود")
        restore_btn.setToolTip("جایگزینی اطلاعات فعلی با یک فایل پشتیبان قبلی (این عمل غیرقابل بازگشت است)")
        backup_now_btn.clicked.connect(self.do_backup)
        restore_btn.clicked.connect(self.do_restore)
        backup_layout.addWidget(backup_now_btn)
        backup_layout.addWidget(restore_btn)
        system_form.addRow(backup_box)

        # Bale Bot
        bale_tab = QWidget()
        bale_form = QFormLayout(bale_tab)
        bale_form.setSpacing(10)
        bale_hint = QLabel(
            "برای فعال‌سازی، ابتدا یک ربات در پیام‌رسان بله بسازید و توکن آن را در فیلد زیر وارد کنید. "
            "سپس شناسه چت (chat_id) خود یا گروه موردنظر را وارد نمایید. "
            "توجه: تمام تنظیمات ربات فقط از همین صفحه قابل تغییر است و در کد برنامه نوشته نشده است."
        )
        bale_hint.setWordWrap(True)
        bale_hint.setStyleSheet("color:#8B96AC;")
        bale_form.addRow(bale_hint)
        self.bale_token = QLineEdit(get_setting("bale_token"))
        self.bale_token.setPlaceholderText("توکن ربات بله")
        self.bale_token.setEchoMode(QLineEdit.Password)
        show_token_btn = QPushButton("نمایش/مخفی‌کردن توکن")
        show_token_btn.clicked.connect(self.toggle_token_visibility)
        token_row = QHBoxLayout()
        token_row.addWidget(self.bale_token)
        token_row.addWidget(show_token_btn)
        self.bale_chat_id = QLineEdit(get_setting("bale_chat_id"))
        self.bale_chat_id.setPlaceholderText("شناسه چت یا گروه مقصد")
        self.bale_auto_send = QComboBox()
        self.bale_auto_send.addItems(["غیرفعال", "فعال"])
        self.bale_auto_send.setCurrentText("فعال" if get_setting("bale_auto_send", "0") == "1" else "غیرفعال")
        self.bale_report_day = QComboBox()
        self.bale_report_day.addItems(PERSIAN_WEEKDAYS)
        self.bale_report_day.setCurrentText(get_setting("bale_report_day", "شنبه"))
        self.bale_report_time = QLineEdit(get_setting("bale_report_time", "08:00"))
        self.bale_report_time.setPlaceholderText("مثلاً 08:00")
        test_btn = QPushButton("📨  ارسال پیام آزمایشی")
        test_btn.clicked.connect(self.send_test_message)
        bale_form.addRow("توکن ربات بله:", token_row)
        bale_form.addRow("شناسه چت (Chat ID):", self.bale_chat_id)
        bale_form.addRow("ارسال خودکار گزارش هفتگی:", self.bale_auto_send)
        bale_form.addRow("روز ارسال گزارش هفتگی:", self.bale_report_day)
        bale_form.addRow("ساعت ارسال (HH:MM):", self.bale_report_time)
        bale_form.addRow(test_btn)

        # Appearance
        appearance_tab = QWidget()
        appearance_layout = QVBoxLayout(appearance_tab)
        preset_row = QHBoxLayout()
        self.preset_combo = QComboBox()
        self.preset_combo.addItems(list(self.PRESETS.keys()))
        apply_preset = QPushButton("اعمال پوسته رنگی")
        apply_preset.clicked.connect(self.apply_preset)
        preset_row.addWidget(QLabel("انتخاب پوسته آماده:"))
        preset_row.addWidget(self.preset_combo)
        preset_row.addWidget(apply_preset)
        appearance_layout.addLayout(preset_row)
        hint = QLabel("در صورت تمایل می‌توانید هر یک از رنگ‌های زیر را به‌صورت دستی نیز تغییر دهید (کد رنگ HEX):")
        hint.setWordWrap(True)
        hint.setStyleSheet("color:#8B96AC;")
        appearance_layout.addWidget(hint)
        self.color_fields = {}
        grid = QGridLayout()
        grid.setVerticalSpacing(8)
        keys = [
            ("bg", "پس‌زمینه اصلی"), ("panel", "پنل‌ها"), ("card", "کارت‌ها"),
            ("text", "متن اصلی"), ("muted", "متن کم‌رنگ"), ("border", "خطوط و حاشیه"),
            ("input", "زمینه ورودی‌ها"), ("button", "دکمه‌ها"), ("button_text", "متن دکمه‌ها"),
            ("accent", "رنگ تاکیدی"), ("danger", "رنگ خطر/حذف"), ("success", "رنگ موفقیت"),
            ("warning", "رنگ هشدار"),
        ]
        for idx, (key, label) in enumerate(keys):
            le = QLineEdit(get_setting(key))
            self.color_fields[key] = le
            grid.addWidget(QLabel(label + ":"), idx // 2, (idx % 2) * 2)
            grid.addWidget(le, idx // 2, (idx % 2) * 2 + 1)
        appearance_layout.addLayout(grid)
        appearance_layout.addStretch()

        tabs.addTab(office_tab, "🏛  مشخصات دفتر")
        tabs.addTab(system_tab, "🖥  سیستم و پشتیبان‌گیری")
        tabs.addTab(bale_tab, "🤖  ربات بله (اعلان هفتگی)")
        tabs.addTab(appearance_tab, "🎨  ظاهر و رنگ‌بندی")
        main.addWidget(tabs)

        buttons = QHBoxLayout()
        save_btn = QPushButton("💾  ذخیره تنظیمات")
        save_btn.setObjectName("PrimaryBtn")
        cancel_btn = QPushButton("انصراف")
        cancel_btn.setObjectName("GhostBtn")
        save_btn.clicked.connect(self.save)
        cancel_btn.clicked.connect(self.reject)
        buttons.addStretch()
        buttons.addWidget(save_btn)
        buttons.addWidget(cancel_btn)
        main.addLayout(buttons)
        apply_rtl_alignment(self)

    def toggle_token_visibility(self):
        if self.bale_token.echoMode() == QLineEdit.Password:
            self.bale_token.setEchoMode(QLineEdit.Normal)
        else:
            self.bale_token.setEchoMode(QLineEdit.Password)

    def send_test_message(self):
        ok, msg = send_bale_message(
            self.bale_token.text(), self.bale_chat_id.text(),
            "✅ این یک پیام آزمایشی از سامانه مدیریت پرونده‌های حقوقی است."
        )
        if ok:
            show_info(self, msg)
        else:
            show_error(self, f"ارسال پیام آزمایشی با خطا مواجه شد:\n{msg}")

    def browse_attach_dir(self):
        path = QFileDialog.getExistingDirectory(self, "انتخاب مسیر ذخیره اسناد پرونده‌ها")
        if path:
            self.attach_dir.setText(path)

    def browse_backup_dir(self):
        path = QFileDialog.getExistingDirectory(self, "انتخاب مسیر ذخیره پشتیبان‌ها")
        if path:
            self.backup_dir.setText(path)

    def apply_preset(self):
        preset = self.PRESETS.get(self.preset_combo.currentText(), {})
        for key, val in preset.items():
            if key in self.color_fields:
                self.color_fields[key].setText(val)

    def do_backup(self):
        try:
            os.makedirs(self.backup_dir.text().strip() or DEFAULT_BACKUP_DIR, exist_ok=True)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            dest = os.path.join(self.backup_dir.text().strip() or DEFAULT_BACKUP_DIR, f"cases_backup_{stamp}.db")
            shutil.copy2(DB, dest)
            show_info(self, f"پشتیبان با موفقیت ذخیره شد:\n{dest}")
        except Exception as e:
            show_error(self, f"تهیه پشتیبان با خطا مواجه شد:\n{e}")

    def do_restore(self):
        path, _ = QFileDialog.getOpenFileName(self, "انتخاب فایل پشتیبان (.db)", get_backup_dir(), "SQLite Database (*.db)")
        if not path:
            return
        if not ask_confirm(
            self, "بازیابی اطلاعات",
            "با این کار تمام اطلاعات فعلی جایگزین اطلاعات فایل پشتیبان می‌شود و قابل بازگشت نیست.\n"
            "آیا مطمئن هستید؟"
        ):
            return
        try:
            shutil.copy2(path, DB)
            show_info(self, "اطلاعات با موفقیت بازیابی شد. برنامه اکنون بسته می‌شود؛ لطفاً دوباره آن را اجرا کنید.")
            sys.exit(0)
        except Exception as e:
            show_error(self, f"بازیابی اطلاعات با خطا مواجه شد:\n{e}")

    def save(self):
        set_setting("office_name", self.office_name.text())
        set_setting("profile_name", self.profile_name.text())
        set_setting("profile_title", self.profile_title.text())
        set_setting("profile_license", self.profile_license.text())
        set_setting("office_phone", self.office_phone.text())
        set_setting("office_address", self.office_address.toPlainText())
        set_setting("attach_dir", self.attach_dir.text())
        set_setting("backup_dir", self.backup_dir.text())
        set_setting("default_pay_method", self.default_pay_method.currentText())
        set_setting("font_size", self.font_size.value())
        set_setting("radius", self.radius.value())
        set_setting("density", self.density.currentText())
        set_setting("startup_reminder", "1" if self.startup_reminder.currentText() == "فعال" else "0")
        set_setting("bale_token", self.bale_token.text().strip())
        set_setting("bale_chat_id", self.bale_chat_id.text().strip())
        set_setting("bale_auto_send", "1" if self.bale_auto_send.currentText() == "فعال" else "0")
        set_setting("bale_report_day", self.bale_report_day.currentText())
        set_setting("bale_report_time", self.bale_report_time.text().strip() or "08:00")
        for key, le in self.color_fields.items():
            set_setting(key, le.text())
        self.accept()


# ------------------------------------------------------------
# Event Dialog (رویداد / جلسه)
# ------------------------------------------------------------
class EventDialog(QDialog):
    def __init__(self, parent=None, event_id=None, default_case_number=None):
        super().__init__(parent)
        self.event_id = event_id
        self.setWindowTitle("ویرایش رویداد" if event_id else "ثبت رویداد / جلسه جدید")
        self.setMinimumSize(560, 540)
        self.setLayoutDirection(Qt.RightToLeft)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 18, 18, 18)
        header = QLabel("✏️  ویرایش رویداد" if event_id else "🗓  ثبت رویداد / جلسه جدید")
        header.setStyleSheet("font-size:16px; font-weight:800;")
        layout.addWidget(header)
        form = QFormLayout()
        form.setSpacing(10)
        self.case_number = QLineEdit()
        self.case_number.setPlaceholderText("شماره پرونده مرتبط (اختیاری)")
        if default_case_number:
            self.case_number.setText(default_case_number)
        self.title_edit = QLineEdit()
        self.title_edit.setPlaceholderText("مثلاً: جلسه رسیدگی شعبه ۱۰۵")
        self.event_type = QComboBox()
        self.event_type.addItems(EVENT_TYPES)
        self.event_date = JalaliDateLineEdit()
        self.event_time = TimeLineEdit()
        self.location = QLineEdit()
        self.location.setPlaceholderText("مثلاً: دادگاه حقوقی تهران، شعبه ۱۰۵")
        self.status = QComboBox()
        self.status.addItems(EVENT_STATUSES)
        self.notes = QTextEdit()
        self.notes.setPlaceholderText("توضیحات تکمیلی رویداد")
        self.notes.setMaximumHeight(90)
        form.addRow("شماره پرونده:", self.case_number)
        form.addRow("عنوان رویداد:", self.title_edit)
        form.addRow("نوع رویداد:", self.event_type)
        form.addRow("تاریخ (شمسی):", self.event_date)
        form.addRow("ساعت:", self.event_time)
        form.addRow("مکان:", self.location)
        form.addRow("وضعیت:", self.status)
        form.addRow("توضیحات:", self.notes)
        layout.addLayout(form)
        buttons = QHBoxLayout()
        save = QPushButton("💾  ذخیره رویداد")
        save.setObjectName("PrimaryBtn")
        cancel = QPushButton("انصراف")
        cancel.setObjectName("GhostBtn")
        save.clicked.connect(self.save)
        cancel.clicked.connect(self.reject)
        buttons.addStretch()
        buttons.addWidget(save)
        buttons.addWidget(cancel)
        layout.addLayout(buttons)
        if self.event_id:
            self.load_event()
        apply_rtl_alignment(self)

    def load_event(self):
        row = get_event_by_id(self.event_id)
        if not row:
            return
        self.case_number.setText(row["case_number"] or "")
        self.title_edit.setText(row["title"] or "")
        if row["event_type"] in EVENT_TYPES:
            self.event_type.setCurrentText(row["event_type"])
        self.event_date.setText(row["event_date"] or jalali_today())
        self.event_time.setText(row["event_time"] or "")
        self.location.setText(row["location"] or "")
        if row["status"] in EVENT_STATUSES:
            self.status.setCurrentText(row["status"])
        self.notes.setPlainText(row["notes"] or "")

    def save(self):
        title = self.title_edit.text().strip()
        date_val = self.event_date.text().strip()
        if not title:
            show_error(self, "وارد کردن عنوان رویداد الزامی است.")
            return
        if not date_val:
            show_error(self, "وارد کردن تاریخ رویداد الزامی است.")
            return
        cn = self.case_number.text().strip()
        if cn and not get_case_by_number(cn):
            if not ask_confirm(self, "بررسی شماره پرونده", "پرونده‌ای با این شماره یافت نشد. آیا مایل به ادامه هستید؟"):
                return
        data = {
            "case_number": cn,
            "title": title,
            "event_type": self.event_type.currentText(),
            "event_date": date_val,
            "event_time": self.event_time.text().strip(),
            "location": self.location.text().strip(),
            "notes": self.notes.toPlainText().strip(),
            "status": self.status.currentText(),
        }
        if self.event_id:
            update_event(self.event_id, data)
        else:
            add_event(
                data["case_number"], data["title"], data["event_type"], data["event_date"],
                data["event_time"], data["location"], data["notes"], data["status"], source="دستی",
            )
        self.accept()


# ------------------------------------------------------------
# Task Dialog (دفترچه یادداشت / کارها)
# ------------------------------------------------------------
class TaskDialog(QDialog):
    def __init__(self, parent=None, task_id=None, default_case_number=None):
        super().__init__(parent)
        self.task_id = task_id
        self.setWindowTitle("ویرایش یادداشت/کار" if task_id else "ثبت یادداشت/کار جدید")
        self.setMinimumSize(560, 500)
        self.setLayoutDirection(Qt.RightToLeft)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 18, 18, 18)
        header = QLabel("✏️  ویرایش یادداشت/کار" if task_id else "📓  ثبت یادداشت/کار جدید")
        header.setStyleSheet("font-size:16px; font-weight:800;")
        layout.addWidget(header)
        form = QFormLayout()
        form.setSpacing(10)
        self.case_number = QLineEdit()
        self.case_number.setPlaceholderText("شماره پرونده مرتبط (اختیاری)")
        if default_case_number:
            self.case_number.setText(default_case_number)
        self.title_edit = QLineEdit()
        self.title_edit.setPlaceholderText("مثلاً: تنظیم دادخواست / مهلت اعتراض به رأی")
        self.date_from = JalaliDateLineEdit()
        self.date_to = JalaliDateLineEdit()
        self.description = QTextEdit()
        self.description.setPlaceholderText("توضیحات تکمیلی این یادداشت یا کار")
        self.description.setMaximumHeight(110)
        self.done_check = QCheckBox("این مورد انجام شده است")
        form.addRow("شماره پرونده:", self.case_number)
        form.addRow("عنوان کار / یادداشت:", self.title_edit)
        form.addRow("از تاریخ (شمسی):", self.date_from)
        form.addRow("تا تاریخ (شمسی):", self.date_to)
        form.addRow("توضیحات:", self.description)
        form.addRow("وضعیت:", self.done_check)
        layout.addLayout(form)
        buttons = QHBoxLayout()
        save = QPushButton("💾  ذخیره")
        save.setObjectName("PrimaryBtn")
        cancel = QPushButton("انصراف")
        cancel.setObjectName("GhostBtn")
        save.clicked.connect(self.save)
        cancel.clicked.connect(self.reject)
        buttons.addStretch()
        buttons.addWidget(save)
        buttons.addWidget(cancel)
        layout.addLayout(buttons)
        if self.task_id:
            self.load_task()
        apply_rtl_alignment(self)

    def load_task(self):
        row = get_task_by_id(self.task_id)
        if not row:
            return
        self.case_number.setText(row["case_number"] or "")
        self.title_edit.setText(row["title"] or "")
        self.date_from.setText(row["date_from"] or jalali_today())
        self.date_to.setText(row["date_to"] or jalali_today())
        self.description.setPlainText(row["description"] or "")
        self.done_check.setChecked(bool(row["done"]))

    def save(self):
        title = self.title_edit.text().strip()
        date_from_val = self.date_from.text().strip()
        date_to_val = self.date_to.text().strip()
        if not title:
            show_error(self, "وارد کردن عنوان یادداشت/کار الزامی است.")
            return
        if not date_from_val:
            show_error(self, "وارد کردن «از تاریخ» الزامی است.")
            return
        if date_to_val and date_to_val < date_from_val:
            if not ask_confirm(self, "بررسی بازه تاریخ", "تاریخ پایان از تاریخ شروع قبل‌تر است. آیا مایل به ادامه هستید؟"):
                return
        cn = self.case_number.text().strip()
        if cn and not get_case_by_number(cn):
            if not ask_confirm(self, "بررسی شماره پرونده", "پرونده‌ای با این شماره یافت نشد. آیا مایل به ادامه هستید؟"):
                return
        data = {
            "case_number": cn,
            "title": title,
            "description": self.description.toPlainText().strip(),
            "date_from": date_from_val,
            "date_to": date_to_val,
        }
        if self.task_id:
            update_task(self.task_id, data)
            set_task_done(self.task_id, self.done_check.isChecked())
        else:
            new_id = add_task(
                data["case_number"], data["title"], data["description"],
                data["date_from"], data["date_to"],
            )
            if self.done_check.isChecked():
                set_task_done(new_id, True)
        self.accept()


# ------------------------------------------------------------
# Case Dialog
# ------------------------------------------------------------
class CaseDialog(QDialog):
    def __init__(self, parent=None, case_id=None):
        super().__init__(parent)
        self.case_id = case_id
        self.original_status = None
        self.original_case_number = None
        self.setWindowTitle("ویرایش پرونده" if case_id else "ثبت پرونده جدید")
        self.setMinimumSize(960, 700)
        self.setLayoutDirection(Qt.RightToLeft)
        self.attachments = []
        main = QVBoxLayout(self)
        main.setContentsMargins(18, 18, 18, 18)
        header = QLabel("✏️  ویرایش پرونده" if case_id else "📁  ثبت پرونده جدید")
        header.setStyleSheet("font-size:17px; font-weight:800;")
        main.addWidget(header)
        tabs = QTabWidget()

        # Case Info
        case_tab = QWidget()
        form = QFormLayout(case_tab)
        form.setSpacing(10)
        self.case_number = QLineEdit()
        self.case_number.setPlaceholderText("مثلاً 1")
        self.case_number.setToolTip("شماره یکتای پرونده؛ فقط عدد قابل قبول است")
        self.case_number.textChanged.connect(self.only_digits_case_number)
        self.case_type = QComboBox()
        self.case_type.setToolTip("نوع دعوی یا موضوع کلی پرونده")
        self.case_type.addItems([
            "حقوقی", "کیفری", "خانواده", "ثبتی", "دیوان عدالت اداری",
            "اجرای احکام", "مشاوره", "سایر",
        ])
        self.subject = QLineEdit()
        self.subject.setPlaceholderText("مثلاً: مطالبه وجه به موجب چک")
        self.opponent = QLineEdit()
        self.opponent.setPlaceholderText("نام طرف دعوی / خوانده")
        self.branch = QLineEdit()
        self.branch.setPlaceholderText("مثلاً: شعبه ۱۰۵ دادگاه حقوقی تهران")
        self.archive = QLineEdit()
        self.archive.setText(get_next_archive_number())
        self.archive.setToolTip("شماره بایگانی داخلی دفتر (به‌صورت خودکار پیشنهاد می‌شود)")
        self.date = JalaliDateLineEdit()
        self.status = QComboBox()
        self.status.addItems(["جاری", "مختومه", "در انتظار", "تجدیدنظر", "اجرایی", "بایگانی"])
        self.fee_agreement = ThousandSeparatorLineEdit()
        self.description = QTextEdit()
        self.description.setPlaceholderText("توضیحات تکمیلی، خلاصه دعوی، نکات مهم پرونده و ...")
        form.addRow("شماره پرونده (عددی):", self.case_number)
        form.addRow("نوع دعوی:", self.case_type)
        form.addRow("موضوع پرونده:", self.subject)
        form.addRow("طرف مقابل (خوانده/متهم):", self.opponent)
        form.addRow("شعبه رسیدگی‌کننده:", self.branch)
        form.addRow("شماره بایگانی داخلی:", self.archive)
        form.addRow("تاریخ ثبت پرونده:", self.date)
        form.addRow("وضعیت فعلی پرونده:", self.status)
        form.addRow("حق‌الوکاله توافقی (تومان):", self.fee_agreement)
        form.addRow("توضیحات پرونده:", self.description)

        # Client Info
        client_tab = QWidget()
        cform = QFormLayout(client_tab)
        cform.setSpacing(10)
        self.client_name = QLineEdit()
        self.client_name.setPlaceholderText("نام و نام خانوادگی موکل")
        self.national_id = QLineEdit()
        self.national_id.setPlaceholderText("کد ملی ۱۰ رقمی")
        self.birth_date = QLineEdit()
        self.birth_date.setPlaceholderText("تاریخ تولد شمسی، مثلاً 1370/02/10")
        self.phone = QLineEdit()
        self.phone.setPlaceholderText("مثلاً 09121234567")
        self.email = QLineEdit()
        self.email.setPlaceholderText("example@email.com (اختیاری)")
        self.address = QTextEdit()
        self.address.setPlaceholderText("نشانی کامل محل سکونت یا کار موکل")
        self.client_code = QLineEdit()
        self.client_code.setPlaceholderText("کد داخلی موکل نزد دفتر (اختیاری)")
        cform.addRow("نام موکل:", self.client_name)
        cform.addRow("کد ملی موکل:", self.national_id)
        cform.addRow("تاریخ تولد موکل:", self.birth_date)
        cform.addRow("شماره تلفن همراه:", self.phone)
        cform.addRow("پست الکترونیک:", self.email)
        cform.addRow("نشانی موکل:", self.address)
        cform.addRow("کد موکل نزد دفتر:", self.client_code)

        # Attachments
        attach_tab = QWidget()
        attach_layout = QVBoxLayout(attach_tab)
        attach_hint = QLabel("اسناد و مدارک پرونده (وکالت‌نامه، لوایح، مستندات و ...) در این بخش نگهداری می‌شوند.")
        attach_hint.setWordWrap(True)
        attach_hint.setStyleSheet("color:#8B96AC;")
        attach_layout.addWidget(attach_hint)
        self.attach_list = QListWidget()
        attach_buttons = QHBoxLayout()
        add_attach = QPushButton("➕ افزودن سند")
        remove_attach = QPushButton("🗑 حذف سند انتخاب‌شده")
        remove_attach.setObjectName("DangerBtn")
        open_folder_btn = QPushButton("📂 نمایش پوشه پرونده")
        add_attach.clicked.connect(self.add_attachment)
        remove_attach.clicked.connect(self.remove_attachment)
        open_folder_btn.clicked.connect(self.open_case_folder)
        attach_buttons.addWidget(add_attach)
        attach_buttons.addWidget(remove_attach)
        attach_buttons.addWidget(open_folder_btn)
        attach_layout.addWidget(self.attach_list)
        attach_layout.addLayout(attach_buttons)

        # History
        history_tab = QWidget()
        history_layout = QVBoxLayout(history_tab)
        history_hint = QLabel("تاریخچه رویدادهای این پرونده شامل ثبت اولیه، تغییر وضعیت و ویرایش‌ها:")
        history_hint.setWordWrap(True)
        history_hint.setStyleSheet("color:#8B96AC;")
        self.history_list = QListWidget()
        history_layout.addWidget(history_hint)
        history_layout.addWidget(self.history_list)

        # Case Events (جلسات و مواعد این پرونده)
        events_tab = QWidget()
        events_layout = QVBoxLayout(events_tab)
        events_hint = QLabel("جلسات، مواعد و یادآورهای این پرونده. این موارد در گزارش هفتگی ربات بله نیز نمایش داده می‌شوند.")
        events_hint.setWordWrap(True)
        events_hint.setStyleSheet("color:#8B96AC;")
        events_layout.addWidget(events_hint)
        self.case_events_list = QListWidget()
        events_layout.addWidget(self.case_events_list)
        events_btns = QHBoxLayout()
        add_event_btn = QPushButton("➕ افزودن رویداد/جلسه")
        edit_event_btn = QPushButton("✏️ ویرایش رویداد انتخاب‌شده")
        delete_event_btn = QPushButton("🗑 حذف رویداد انتخاب‌شده")
        delete_event_btn.setObjectName("DangerBtn")
        add_event_btn.clicked.connect(self.add_case_event)
        edit_event_btn.clicked.connect(self.edit_case_event)
        delete_event_btn.clicked.connect(self.delete_case_event)
        events_btns.addWidget(add_event_btn)
        events_btns.addWidget(edit_event_btn)
        events_btns.addWidget(delete_event_btn)
        events_layout.addLayout(events_btns)

        tabs.addTab(case_tab, "📋 اطلاعات پرونده")
        tabs.addTab(client_tab, "👤 اطلاعات موکل")
        tabs.addTab(attach_tab, "📎 ضمائم و مدارک")
        tabs.addTab(events_tab, "🗓 رویدادها و جلسات")
        tabs.addTab(history_tab, "🕒 تاریخچه پرونده")
        main.addWidget(tabs)

        btns = QHBoxLayout()
        save = QPushButton("💾  ذخیره پرونده")
        save.setObjectName("PrimaryBtn")
        cancel = QPushButton("انصراف")
        cancel.setObjectName("GhostBtn")
        save.clicked.connect(self.save)
        cancel.clicked.connect(self.reject)
        btns.addStretch()
        btns.addWidget(save)
        btns.addWidget(cancel)
        main.addLayout(btns)

        if self.case_id:
            self.load_case()
            self.load_history()
            self.load_case_events()
        else:
            self.history_list.addItem("پس از ذخیره پرونده، رویدادها در این بخش ثبت می‌شوند.")
            self.case_events_list.addItem("پس از ذخیره پرونده می‌توانید رویداد/جلسه برای آن ثبت کنید.")
        apply_rtl_alignment(self)

    def only_digits_case_number(self):
        text = self.case_number.text()
        clean = re.sub(r"\D", "", text)
        if text != clean:
            pos = self.case_number.cursorPosition()
            self.case_number.blockSignals(True)
            self.case_number.setText(clean)
            self.case_number.blockSignals(False)
            self.case_number.setCursorPosition(max(0, pos - 1))

    def add_attachment(self):
        files, _ = QFileDialog.getOpenFileNames(self, "انتخاب اسناد برای افزودن به پرونده")
        if not files:
            return
        cn = self.case_number.text().strip()
        if not cn:
            show_error(self, "پیش از افزودن سند، ابتدا شماره پرونده را وارد کنید.")
            return
        folder = get_case_folder(cn)
        for src in files:
            try:
                name = os.path.basename(src)
                dst = os.path.join(folder, name)
                if os.path.abspath(src) != os.path.abspath(dst):
                    with open(src, "rb") as fsrc, open(dst, "wb") as fdst:
                        fdst.write(fsrc.read())
                if dst not in self.attachments:
                    self.attachments.append(dst)
                    self.attach_list.addItem(dst)
            except Exception as e:
                show_error(self, f"در افزودن سند خطایی رخ داد:\n{e}")

    def remove_attachment(self):
        row = self.attach_list.currentRow()
        if row < 0:
            show_error(self, "ابتدا یک سند را از فهرست انتخاب کنید.")
            return
        item = self.attach_list.takeItem(row)
        path = item.text()
        if path in self.attachments:
            self.attachments.remove(path)

    def open_case_folder(self):
        cn = self.case_number.text().strip()
        if not cn:
            show_error(self, "برای مشاهده پوشه پرونده، ابتدا شماره پرونده را وارد کنید.")
            return
        open_path(get_case_folder(cn))

    def _current_case_number_for_events(self):
        return self.original_case_number or self.case_number.text().strip()

    def load_case_events(self):
        self.case_events_list.clear()
        cn = self._current_case_number_for_events()
        if not cn:
            return
        events = [e for e in get_events(case_number=cn) if e["event_type"] != "رویداد سیستمی"]
        if not events:
            self.case_events_list.addItem("رویداد/جلسه‌ای برای این پرونده ثبت نشده است.")
            return
        for e in events:
            text = f'[{e["id"]}] {e["event_date"]}'
            if e["event_time"]:
                text += f' - {e["event_time"]}'
            text += f' | {e["event_type"]} | {e["title"]} | وضعیت: {e["status"]}'
            self.case_events_list.addItem(text)

    def add_case_event(self):
        cn = self._current_case_number_for_events()
        if not cn:
            show_error(self, "ابتدا شماره پرونده را وارد و پرونده را ذخیره کنید.")
            return
        dlg = EventDialog(self, default_case_number=cn)
        if dlg.exec():
            self.load_case_events()

    def _selected_case_event_id(self):
        item = self.case_events_list.currentItem()
        if not item:
            return None
        m = re.match(r"^\[(\d+)\]", item.text())
        return int(m.group(1)) if m else None

    def edit_case_event(self):
        eid = self._selected_case_event_id()
        if not eid:
            show_error(self, "ابتدا یک رویداد را از فهرست انتخاب کنید.")
            return
        dlg = EventDialog(self, event_id=eid)
        if dlg.exec():
            self.load_case_events()

    def delete_case_event(self):
        eid = self._selected_case_event_id()
        if not eid:
            show_error(self, "ابتدا یک رویداد را از فهرست انتخاب کنید.")
            return
        if not ask_confirm(self, "حذف رویداد", "آیا از حذف این رویداد مطمئن هستید؟"):
            return
        delete_event_row(eid)
        self.load_case_events()

    def load_case(self):
        conn = connect_db()
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT * FROM cases WHERE id=?", (self.case_id,))
        row = cur.fetchone()
        conn.close()
        if not row:
            return
        self.original_status = row["status"] or "جاری"
        self.original_case_number = row["case_number"]
        self.case_number.setText(row["case_number"] or "")
        self.case_type.setCurrentText(row["case_type"] or "حقوقی")
        self.subject.setText(row["subject"] or "")
        self.opponent.setText(row["opponent"] or "")
        self.branch.setText(row["branch"] or "")
        self.archive.setText(row["archive"] or "")
        self.date.setText(row["date"] or "")
        self.status.setCurrentText(row["status"] or "جاری")
        self.fee_agreement.setValue(row["fee_agreement"] or 0)
        self.description.setPlainText(row["description"] or "")
        self.client_name.setText(row["client_name"] or "")
        self.national_id.setText(row["national_id"] or "")
        self.birth_date.setText(row["birth_date"] or "")
        self.phone.setText(row["phone"] or "")
        self.email.setText(row["email"] or "")
        self.address.setPlainText(row["address"] or "")
        self.client_code.setText(row["client_code"] or "")
        self.attachments = [x for x in (row["attachments"] or "").split("|") if x]
        self.attach_list.clear()
        for a in self.attachments:
            self.attach_list.addItem(a)

    def load_history(self):
        self.history_list.clear()
        events = get_case_history(self.original_case_number or self.case_number.text().strip())
        if not events:
            self.history_list.addItem("هنوز رویدادی برای این پرونده ثبت نشده است.")
            return
        for e in events:
            text = f"[{e['event_date']}] {e['event']}"
            if e["detail"]:
                text += f" — {e['detail']}"
            self.history_list.addItem(text)

    def save(self):
        cn = self.case_number.text().strip()
        if not cn:
            show_error(self, "وارد کردن شماره پرونده الزامی است.")
            return
        if not cn.isdigit():
            show_error(self, "شماره پرونده باید فقط شامل عدد باشد.")
            return
        if case_exists(cn, self.case_id):
            show_error(self, "پرونده‌ای با این شماره قبلاً ثبت شده است. لطفاً شماره دیگری وارد کنید.")
            return
        if not self.client_name.text().strip():
            show_error(self, "وارد کردن نام موکل الزامی است.")
            return
        if not is_valid_national_id(self.national_id.text()):
            if not ask_confirm(self, "بررسی کد ملی", "کد ملی وارد شده معتبر به نظر نمی‌رسد (باید ۱۰ رقم باشد). آیا مایل به ادامه هستید؟"):
                return
        if not is_valid_email(self.email.text()):
            if not ask_confirm(self, "بررسی ایمیل", "فرمت پست الکترونیک وارد شده صحیح به نظر نمی‌رسد. آیا مایل به ادامه هستید؟"):
                return
        data = {
            "case_number": cn,
            "case_type": self.case_type.currentText(),
            "subject": self.subject.text().strip(),
            "opponent": self.opponent.text().strip(),
            "branch": self.branch.text().strip(),
            "archive": self.archive.text().strip(),
            "date": self.date.text().strip(),
            "status": self.status.currentText(),
            "client_name": self.client_name.text().strip(),
            "national_id": self.national_id.text().strip(),
            "birth_date": self.birth_date.text().strip(),
            "phone": self.phone.text().strip(),
            "email": self.email.text().strip(),
            "address": self.address.toPlainText().strip(),
            "client_code": self.client_code.text().strip(),
            "description": self.description.toPlainText().strip(),
            "attachments": "|".join(self.attachments),
            "fee_agreement": str(self.fee_agreement.value()),
        }
        conn = connect_db()
        cur = conn.cursor()
        if self.case_id:
            cur.execute("""
                UPDATE cases SET
                    case_number=:case_number, case_type=:case_type, subject=:subject,
                    opponent=:opponent, branch=:branch, archive=:archive, date=:date,
                    status=:status, client_name=:client_name, national_id=:national_id,
                    birth_date=:birth_date, phone=:phone, email=:email, address=:address,
                    client_code=:client_code, description=:description,
                    attachments=:attachments, fee_agreement=:fee_agreement
                WHERE id=:id
            """, {**data, "id": self.case_id})
        else:
            cur.execute("""
                INSERT INTO cases (
                    case_number, case_type, subject, opponent, branch, archive, date,
                    status, client_name, national_id, birth_date, phone, email,
                    address, client_code, description, attachments, fee_agreement
                ) VALUES (
                    :case_number, :case_type, :subject, :opponent, :branch, :archive, :date,
                    :status, :client_name, :national_id, :birth_date, :phone, :email,
                    :address, :client_code, :description, :attachments, :fee_agreement
                )
            """, data)
        conn.commit()
        conn.close()
        # ویرایش یا ثبت پرونده به‌عنوان یک رویداد در تاریخچه و همچنین در جدول رویدادها ثبت می‌شود
        if self.case_id:
            if self.original_status and self.original_status != data["status"]:
                log_case_event(cn, "تغییر وضعیت", f'از «{self.original_status}» به «{data["status"]}»')
            else:
                log_case_event(cn, "ویرایش اطلاعات پرونده")
        else:
            log_case_event(cn, "ثبت پرونده", f'موکل: {data["client_name"]}')
        self.accept()


# ------------------------------------------------------------
# Finance Dialog
# ------------------------------------------------------------
class FinanceDialog(QDialog):
    def __init__(self, parent=None, case_number=None):
        super().__init__(parent)
        self.setWindowTitle("ثبت تراکنش مالی جدید")
        self.setMinimumWidth(600)
        self.setLayoutDirection(Qt.RightToLeft)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 18, 18, 18)
        header = QLabel("💰  ثبت تراکنش مالی جدید")
        header.setStyleSheet("font-size:16px; font-weight:800;")
        layout.addWidget(header)
        form = QFormLayout()
        form.setSpacing(10)
        self.case_number = QLineEdit()
        self.case_number.setPlaceholderText("شماره پرونده مرتبط، مثلاً 1")
        self.case_number.setText(case_number or "")
        self.case_number.textChanged.connect(self.suggest_payer)
        self.payer_name = QLineEdit()
        self.payer_name.setPlaceholderText("پرداخت‌کننده؛ می‌تواند موکل، شخص ثالث یا مراجعه‌کننده مشاوره باشد")
        self.amount = ThousandSeparatorLineEdit()
        self.pay_method = QComboBox()
        self.pay_method.addItems([
            "نقدی", "کارت به کارت", "واریز به حساب", "دستگاه کارتخوان", "چک", "سایر",
        ])
        self.pay_method.setCurrentText(get_setting("default_pay_method", "کارت به کارت"))
        self.pay_date = JalaliDateLineEdit()
        self.description = QTextEdit()
        self.description.setPlaceholderText("بابت چه چیزی دریافت شده؟ مثلاً: قسط دوم حق‌الوکاله")
        self.description.setMaximumHeight(90)
        form.addRow("شماره پرونده:", self.case_number)
        form.addRow("پرداخت‌کننده:", self.payer_name)
        form.addRow("مبلغ (تومان):", self.amount)
        form.addRow("روش پرداخت:", self.pay_method)
        form.addRow("تاریخ پرداخت:", self.pay_date)
        form.addRow("بابت / توضیحات:", self.description)
        layout.addLayout(form)
        self.case_info_label = QLabel("")
        self.case_info_label.setWordWrap(True)
        self.case_info_label.setStyleSheet(
            "background: rgba(99,102,241,0.12); border:1px solid #6366F1; border-radius:10px; padding:10px; color:#C7D2FE;"
        )
        layout.addWidget(self.case_info_label)
        buttons = QHBoxLayout()
        save = QPushButton("💾  ثبت تراکنش")
        save.setObjectName("PrimaryBtn")
        cancel = QPushButton("انصراف")
        cancel.setObjectName("GhostBtn")
        save.clicked.connect(self.save)
        cancel.clicked.connect(self.reject)
        buttons.addStretch()
        buttons.addWidget(save)
        buttons.addWidget(cancel)
        layout.addLayout(buttons)
        self.suggest_payer()
        apply_rtl_alignment(self)

    def suggest_payer(self):
        cn = self.case_number.text().strip()
        row = get_case_by_number(cn)
        if row:
            if not self.payer_name.text().strip():
                self.payer_name.setText(row["client_name"] or "")
            finances = get_finances_by_case(cn)
            paid = sum(numeric_value(f["amount"]) for f in finances)
            fee = numeric_value(row["fee_agreement"])
            debt = max(fee - paid, 0)
            self.case_info_label.setText(
                f'موکل: {row["client_name"] or "-"}   |   حق‌الوکاله: {format_toman(fee)}   |   '
                f'پرداخت‌شده تاکنون: {format_toman(paid)}   |   مانده: {format_toman(debt)}'
            )
        else:
            self.case_info_label.setText("پرونده‌ای با این شماره یافت نشد.")

    def save(self):
        cn = self.case_number.text().strip()
        if not cn:
            show_error(self, "وارد کردن شماره پرونده الزامی است.")
            return
        if not get_case_by_number(cn):
            show_error(self, "پرونده‌ای با این شماره وجود ندارد. ابتدا پرونده را ثبت کنید.")
            return
        if self.amount.value() <= 0:
            show_error(self, "مبلغ تراکنش باید بزرگ‌تر از صفر باشد.")
            return
        payer = self.payer_name.text().strip() or "نامشخص"
        conn = connect_db()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO finances (
                case_number, payer_name, amount, pay_method, pay_date, description
            ) VALUES (?, ?, ?, ?, ?, ?)
        """, (
            cn, payer, str(self.amount.value()), self.pay_method.currentText(),
            self.pay_date.text().strip(), self.description.toPlainText().strip(),
        ))
        conn.commit()
        conn.close()
        log_case_event(cn, "دریافت وجه", f"{format_toman(self.amount.value())} از {payer}")
        self.accept()


# ------------------------------------------------------------
# Main Window
# ------------------------------------------------------------
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("سامانه مدیریت پرونده‌های حقوقی — سیدمهدی موسوی")
        self.resize(1500, 940)
        self.setLayoutDirection(Qt.RightToLeft)
        self.setup_menu()
        self.build_ui()
        self.setStatusBar(QStatusBar())
        self.apply_style()
        self.reload_all()
        apply_rtl_alignment(self)
        self.statusBar().showMessage("سامانه آماده است.", 4000)

        # زمان‌بند بررسی و ارسال خودکار گزارش هفتگی به ربات بله
        self.bale_timer = QTimer(self)
        self.bale_timer.timeout.connect(self.check_weekly_bale_report)
        self.bale_timer.start(10 * 60 * 1000)  # هر ۱۰ دقیقه بررسی می‌شود
        QTimer.singleShot(5000, self.check_weekly_bale_report)

        # ساعت و تاریخ شمسی همیشه در دسترس در نوار کناری
        self.clock_timer = QTimer(self)
        self.clock_timer.timeout.connect(self.update_clock)
        self.clock_timer.start(1000)  # هر یک ثانیه به‌روزرسانی می‌شود
        self.update_clock()

        # یادآور رویدادهای امروز و فردا هنگام باز شدن برنامه
        QTimer.singleShot(900, self.show_today_reminder)

    # ---------------- Menu ----------------
    def setup_menu(self):
        menu = self.menuBar()
        system_menu = menu.addMenu("سامانه")
        settings_action = QAction("⚙️  تنظیمات سامانه...", self)
        settings_action.triggered.connect(self.open_settings)
        backup_action = QAction("🗄  تهیه پشتیبان سریع", self)
        backup_action.triggered.connect(self.quick_backup)
        exit_action = QAction("خروج از برنامه", self)
        exit_action.triggered.connect(self.close)
        system_menu.addAction(settings_action)
        system_menu.addAction(backup_action)
        system_menu.addSeparator()
        system_menu.addAction(exit_action)

        reports_menu = menu.addMenu("گزارش‌ها و خروجی‌ها")
        print_index_action = QAction("🖨  چاپ فهرست کامل پرونده‌ها", self)
        print_index_action.triggered.connect(self.print_case_index)
        print_fin_action = QAction("🖨  چاپ گزارش مالی کل پرونده‌ها", self)
        print_fin_action.triggered.connect(self.print_fin_report)
        print_week_action = QAction("🗓  چاپ برنامه هفتگی رویدادها", self)
        print_week_action.triggered.connect(lambda: self.print_weekly_schedule(0))
        export_cases_action = QAction("📊  خروجی اکسل / CSV پرونده‌ها", self)
        export_cases_action.triggered.connect(self.export_cases)
        export_fin_action = QAction("📊  خروجی اکسل / CSV تراکنش‌های مالی", self)
        export_fin_action.triggered.connect(self.export_finances)
        export_events_action = QAction("📊  خروجی اکسل / CSV رویدادها", self)
        export_events_action.triggered.connect(self.export_events)
        export_tasks_action = QAction("📊  خروجی اکسل / CSV دفترچه یادداشت", self)
        export_tasks_action.triggered.connect(self.export_tasks)
        reports_menu.addAction(print_index_action)
        reports_menu.addAction(print_fin_action)
        reports_menu.addAction(print_week_action)
        reports_menu.addSeparator()
        reports_menu.addAction(export_cases_action)
        reports_menu.addAction(export_fin_action)
        reports_menu.addAction(export_events_action)
        reports_menu.addAction(export_tasks_action)

        bale_menu = menu.addMenu("ربات بله")
        send_now_action = QAction("📨  ارسال گزارش این هفته اکنون", self)
        send_now_action.triggered.connect(lambda: self.send_weekly_report_now(0))
        send_next_action = QAction("📨  ارسال گزارش هفته آینده", self)
        send_next_action.triggered.connect(lambda: self.send_weekly_report_now(1))
        send_tasks_pending_action = QAction("📨  ارسال کارهای انجام‌نشده دفترچه یادداشت", self)
        send_tasks_pending_action.triggered.connect(lambda: self.send_tasks_report_now("کارهای انجام‌نشده"))
        send_tasks_all_action = QAction("📨  ارسال کل دفترچه یادداشت", self)
        send_tasks_all_action.triggered.connect(lambda: self.send_tasks_report_now("همه کارها"))
        bale_settings_action = QAction("⚙️  تنظیمات ربات بله...", self)
        bale_settings_action.triggered.connect(self.open_settings)
        bale_menu.addAction(send_now_action)
        bale_menu.addAction(send_next_action)
        bale_menu.addSeparator()
        bale_menu.addAction(send_tasks_pending_action)
        bale_menu.addAction(send_tasks_all_action)
        bale_menu.addSeparator()
        bale_menu.addAction(bale_settings_action)

    # ---------------- UI ----------------
    def build_ui(self):
        central = QWidget()
        root = QHBoxLayout(central)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(16)
        self.setCentralWidget(central)

        # ---------------- Sidebar (Nav Rail) ----------------
        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(272)
        side = QVBoxLayout(sidebar)
        side.setContentsMargins(18, 20, 18, 18)
        side.setSpacing(10)

        brand_row = QHBoxLayout()
        logo = QLabel("⚖️")
        logo.setStyleSheet("font-size:26px; background:transparent;")
        title_box = QVBoxLayout()
        title_box.setSpacing(0)
        title = QLabel("مدیریت پرونده‌های حقوقی")
        title.setObjectName("SidebarTitle")
        title.setWordWrap(True)
        subtitle = QLabel(APP_VERSION)
        subtitle.setObjectName("SidebarSub")
        subtitle.setWordWrap(True)
        title_box.addWidget(title)
        title_box.addWidget(subtitle)
        brand_row.addLayout(title_box, 1)
        brand_row.addWidget(logo, 0)
        side.addLayout(brand_row)

        side.addSpacing(6)

        # کادر ساعت و تاریخ شمسی زنده (همیشه در دسترس)
        self.clock_box = QFrame()
        self.clock_box.setObjectName("ClockBox")
        clock_layout = QVBoxLayout(self.clock_box)
        clock_layout.setContentsMargins(12, 12, 12, 12)
        clock_layout.setSpacing(3)
        self.clock_day_label = QLabel("")
        self.clock_day_label.setObjectName("ClockDay")
        self.clock_day_label.setAlignment(Qt.AlignCenter)
        self.clock_date_label = QLabel("")
        self.clock_date_label.setObjectName("ClockDate")
        self.clock_date_label.setAlignment(Qt.AlignCenter)
        self.clock_time_label = QLabel("")
        self.clock_time_label.setObjectName("ClockTime")
        self.clock_time_label.setAlignment(Qt.AlignCenter)
        clock_layout.addWidget(self.clock_day_label)
        clock_layout.addWidget(self.clock_date_label)
        clock_layout.addWidget(self.clock_time_label)
        side.addWidget(self.clock_box)

        side.addSpacing(8)

        def add_section_label(text):
            lbl = QLabel(text)
            lbl.setObjectName("SidebarSection")
            side.addWidget(lbl)

        add_section_label("عملیات سریع")
        self.btn_new_case = QPushButton("➕  ثبت پرونده جدید")
        self.btn_new_case.setObjectName("PrimaryBtn")
        self.btn_new_finance = QPushButton("💰  ثبت واریزی جدید")
        self.btn_new_event = QPushButton("🗓  ثبت رویداد / جلسه جدید")
        self.btn_new_task = QPushButton("📓  ثبت یادداشت / کار جدید")

        add_section_label("پرونده و اسناد")
        self.btn_open_folder = QPushButton("📂  پوشه اسناد پرونده")
        self.btn_case_profile = QPushButton("🖨  چاپ شناسنامه پرونده")

        add_section_label("گزارش‌ها")
        self.btn_fin_report = QPushButton("📊  چاپ گزارش مالی کلی")
        self.btn_case_index = QPushButton("📋  چاپ فهرست پرونده‌ها")
        self.btn_send_week_report = QPushButton("📨  ارسال گزارش هفته به بله")

        self.btn_new_case.setToolTip("افزودن یک پرونده حقوقی جدید به سامانه")
        self.btn_new_finance.setToolTip("ثبت یک تراکنش مالی برای پرونده انتخاب‌شده")
        self.btn_new_event.setToolTip("ثبت یک رویداد یا جلسه جدید (با یا بدون پرونده مرتبط)")
        self.btn_new_task.setToolTip("ثبت یک یادداشت یا کار جدید در دفترچه یادداشت (با یا بدون پرونده مرتبط)")
        self.btn_open_folder.setToolTip("باز کردن پوشه اسناد پرونده‌ی انتخاب‌شده روی سیستم")
        self.btn_case_profile.setToolTip("چاپ شناسنامه کامل پرونده انتخاب‌شده به همراه ریز پرداخت‌ها")
        self.btn_fin_report.setToolTip("چاپ گزارش مالی جامع تمام پرونده‌های ثبت‌شده")
        self.btn_case_index.setToolTip("چاپ فهرست خلاصه تمام پرونده‌های سامانه")
        self.btn_send_week_report.setToolTip("ارسال فوری گزارش رویدادهای این هفته به ربات بله")

        self.btn_new_case.clicked.connect(self.add_case)
        self.btn_new_finance.clicked.connect(self.add_finance)
        self.btn_new_event.clicked.connect(self.add_event)
        self.btn_new_task.clicked.connect(self.add_task)
        self.btn_open_folder.clicked.connect(self.open_selected_case_folder)
        self.btn_case_profile.clicked.connect(self.print_case_profile)
        self.btn_fin_report.clicked.connect(self.print_fin_report)
        self.btn_case_index.clicked.connect(self.print_case_index)
        self.btn_send_week_report.clicked.connect(lambda: self.send_weekly_report_now(0))

        for b in [
            self.btn_new_case, self.btn_new_finance, self.btn_new_event, self.btn_new_task,
        ]:
            b.setMinimumHeight(40)
            b.setLayoutDirection(Qt.RightToLeft)
            side.addWidget(b)

        for b in [self.btn_open_folder, self.btn_case_profile]:
            b.setObjectName("SideBtn")
            b.setMinimumHeight(38)
            b.setLayoutDirection(Qt.RightToLeft)
            side.addWidget(b)

        for b in [self.btn_fin_report, self.btn_case_index, self.btn_send_week_report]:
            b.setObjectName("SideBtn")
            b.setMinimumHeight(38)
            b.setLayoutDirection(Qt.RightToLeft)
            side.addWidget(b)

        side.addStretch()

        self.btn_settings = QPushButton("⚙️  تنظیمات سامانه")
        self.btn_settings.setObjectName("GhostBtn")
        self.btn_settings.setMinimumHeight(40)
        self.btn_settings.setToolTip("تنظیمات دفتر، سیستم، ربات بله و ظاهر برنامه")
        self.btn_settings.clicked.connect(self.open_settings)
        side.addWidget(self.btn_settings)

        footer = QLabel("طراحی و اجرا: سیدمهدی موسوی")
        footer.setObjectName("SidebarSub")
        footer.setAlignment(Qt.AlignCenter)
        side.addWidget(footer)

        # ---------------- Main Tabs ----------------
        self.tabs = QTabWidget()
        self.dashboard_tab = self.build_dashboard_tab()
        self.cases_tab = self.build_cases_tab()
        self.finance_tab = self.build_finance_tab()
        self.events_tab = self.build_events_tab()
        self.tasks_tab = self.build_tasks_tab()
        self.tabs.addTab(self.dashboard_tab, "📊  داشبورد مدیریتی")
        self.tabs.addTab(self.cases_tab, "📁  مدیریت پرونده‌ها")
        self.tabs.addTab(self.finance_tab, "💰  امور مالی و واریزی‌ها")
        self.tabs.addTab(self.events_tab, "🗓  رویدادها و یادآورها")
        self.tabs.addTab(self.tasks_tab, "📓  دفترچه یادداشت")

        root.addWidget(sidebar)
        root.addWidget(self.tabs, 1)

    def build_dashboard_tab(self):
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setSpacing(14)
        layout.setContentsMargins(4, 4, 4, 4)

        page_title = QLabel("📊  خلاصه وضعیت دفتر")
        page_title.setStyleSheet("font-size:16px; font-weight:800;")
        layout.addWidget(page_title)

        self.cards = {}
        grid = QGridLayout()
        grid.setSpacing(12)
        card_defs = [
            ("total_cases", "کل پرونده‌ها", "0", "تعداد پرونده‌های ثبت‌شده", "#6366F1", "📁"),
            ("active_cases", "پرونده‌های جاری", "0", "در حال رسیدگی", "#22C55E", "⚖️"),
            ("closed_cases", "پرونده‌های مختومه", "0", "پایان‌یافته", "#8B96AC", "✅"),
            ("total_fee", "جمع حق‌الوکاله", "0", "مجموع کل قراردادها", "#8B5CF6", "🧾"),
            ("total_income", "کل وجوه دریافتی", "0", "مجموع واریزی‌ها", "#22C55E", "💵"),
            ("total_debt", "مانده مطالبات", "0", "تفاوت قرارداد و دریافتی", "#F43F5E", "⚠️"),
            ("collection_rate", "نرخ وصولی", "0٪", "نسبت دریافتی به کل قرارداد", "#06B6D4", "📈"),
            ("month_income", "دریافتی ماه جاری", "0", "بر اساس تاریخ شمسی", "#F59E0B", "🗓"),
            ("week_events", "رویدادهای این هفته", "0", "جلسات و مواعد شنبه تا جمعه", "#EC4899", "🔔"),
        ]
        for i, (key, title, value, sub, color, icon) in enumerate(card_defs):
            c = StatCard(title, value, sub, color, icon)
            self.cards[key] = c
            grid.addWidget(c, i // 3, i % 3)
        layout.addLayout(grid)

        split = QSplitter(Qt.Horizontal)
        self.chart = DashboardChart()
        self.dashboard_text = QTextEdit()
        self.dashboard_text.setObjectName("DashboardText")
        self.dashboard_text.setReadOnly(True)
        split.addWidget(self.chart)
        split.addWidget(self.dashboard_text)
        split.setSizes([650, 550])
        layout.addWidget(split, 1)
        return w

    def build_cases_tab(self):
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setSpacing(10)
        page_title = QLabel("📁  مدیریت پرونده‌ها")
        page_title.setStyleSheet("font-size:16px; font-weight:800;")
        layout.addWidget(page_title)

        top = QHBoxLayout()
        self.case_search = QLineEdit()
        self.case_search.setPlaceholderText("🔍  جستجو در شماره پرونده، نام موکل، موضوع، طرف مقابل، شعبه...")
        self.case_search.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.case_search.setLayoutDirection(Qt.RightToLeft)
        self.case_search.textChanged.connect(self.load_cases)
        self.case_status_filter = QComboBox()
        self.case_status_filter.addItems(["همه وضعیت‌ها", "جاری", "مختومه", "در انتظار", "تجدیدنظر", "اجرایی", "بایگانی"])
        self.case_status_filter.currentTextChanged.connect(self.load_cases)
        add_btn = QPushButton("➕ افزودن پرونده")
        add_btn.setObjectName("PrimaryBtn")
        edit_btn = QPushButton("✏️ ویرایش پرونده")
        delete_btn = QPushButton("🗑 حذف پرونده")
        delete_btn.setObjectName("DangerBtn")
        events_btn = QPushButton("🗓 رویدادهای این پرونده")
        export_btn = QPushButton("📊 خروجی اکسل")
        add_btn.clicked.connect(self.add_case)
        edit_btn.clicked.connect(self.edit_case)
        delete_btn.clicked.connect(self.delete_case)
        events_btn.clicked.connect(self.view_case_events)
        export_btn.clicked.connect(self.export_cases)
        top.addWidget(self.case_search, 1)
        top.addWidget(self.case_status_filter)
        top.addWidget(add_btn)
        top.addWidget(edit_btn)
        top.addWidget(delete_btn)
        top.addWidget(events_btn)
        top.addWidget(export_btn)
        layout.addLayout(top)

        self.cases_table = QTableWidget(0, 11)
        self.cases_table.setHorizontalHeaderLabels([
            "شناسه", "شماره پرونده", "شماره بایگانی", "نوع دعوی", "نام موکل",
            "موضوع پرونده", "طرف مقابل", "شعبه رسیدگی", "وضعیت", "تاریخ ثبت", "حق‌الوکاله",
        ])
        self.cases_table.setColumnHidden(0, True)
        self.cases_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.cases_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.cases_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.cases_table.setAlternatingRowColors(True)
        self.cases_table.setSortingEnabled(True)
        self.cases_table.verticalHeader().setVisible(False)
        self.cases_table.verticalHeader().setDefaultSectionSize(34)
        self.cases_table.doubleClicked.connect(self.edit_case)
        self.cases_table.itemSelectionChanged.connect(self.on_case_selection_changed)
        self.cases_table.setToolTip("برای ویرایش، روی هر پرونده دوبار کلیک کنید")
        self.cases_table.setLayoutDirection(Qt.RightToLeft)
        layout.addWidget(self.cases_table)

        hint = QLabel("🔴 پرونده‌های با زمینه قرمز کم‌رنگ دارای مانده بدهی هستند  •  برای مرتب‌سازی روی عنوان ستون کلیک کنید")
        hint.setObjectName("SidebarSub")
        layout.addWidget(hint)
        return w

    def build_finance_tab(self):
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setSpacing(10)
        page_title = QLabel("💰  امور مالی و واریزی‌ها")
        page_title.setStyleSheet("font-size:16px; font-weight:800;")
        layout.addWidget(page_title)

        panel = QGroupBox("خلاصه مالی پرونده انتخاب‌شده")
        panel_layout = QGridLayout(panel)
        panel_layout.setVerticalSpacing(10)
        self.fin_client = QLabel("-")
        self.fin_total_paid = QLabel("0 تومان")
        self.fin_this_year = QLabel("0 تومان")
        self.fin_fee = QLabel("0 تومان")
        self.fin_debt = QLabel("0 تومان")
        self.fin_payment_count = QLabel("0 بار")
        for lbl in [self.fin_client, self.fin_total_paid, self.fin_this_year,
                    self.fin_fee, self.fin_debt, self.fin_payment_count]:
            lbl.setStyleSheet("font-weight:700;")
        panel_layout.addWidget(QLabel("موکل:"), 0, 0)
        panel_layout.addWidget(self.fin_client, 0, 1)
        panel_layout.addWidget(QLabel("کل پرداختی‌ها:"), 0, 2)
        panel_layout.addWidget(self.fin_total_paid, 0, 3)
        panel_layout.addWidget(QLabel("پرداختی امسال:"), 1, 0)
        panel_layout.addWidget(self.fin_this_year, 1, 1)
        panel_layout.addWidget(QLabel("حق‌الوکاله کل:"), 1, 2)
        panel_layout.addWidget(self.fin_fee, 1, 3)
        panel_layout.addWidget(QLabel("مانده حساب:"), 2, 0)
        panel_layout.addWidget(self.fin_debt, 2, 1)
        panel_layout.addWidget(QLabel("تعداد دفعات واریزی:"), 2, 2)
        panel_layout.addWidget(self.fin_payment_count, 2, 3)
        layout.addWidget(panel)

        top = QHBoxLayout()
        self.finance_search = QLineEdit()
        self.finance_search.setPlaceholderText("🔍  جستجو در تراکنش‌ها، شماره پرونده، پرداخت‌کننده، روش پرداخت...")
        self.finance_search.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.finance_search.setLayoutDirection(Qt.RightToLeft)
        self.finance_search.textChanged.connect(self.load_finances)
        add_btn = QPushButton("➕ ثبت تراکنش")
        add_btn.setObjectName("PrimaryBtn")
        receipt_btn = QPushButton("🧾 چاپ رسید پرداخت")
        delete_btn = QPushButton("🗑 حذف تراکنش")
        delete_btn.setObjectName("DangerBtn")
        export_btn = QPushButton("📊 خروجی اکسل")
        add_btn.clicked.connect(self.add_finance)
        receipt_btn.clicked.connect(self.print_selected_receipt)
        delete_btn.clicked.connect(self.delete_finance_item)
        export_btn.clicked.connect(self.export_finances)
        top.addWidget(self.finance_search, 1)
        top.addWidget(add_btn)
        top.addWidget(receipt_btn)
        top.addWidget(delete_btn)
        top.addWidget(export_btn)
        layout.addLayout(top)

        self.fin_table = QTableWidget(0, 8)
        self.fin_table.setHorizontalHeaderLabels([
            "شناسه", "شماره پرونده", "پرداخت‌کننده", "مبلغ", "روش پرداخت",
            "تاریخ پرداخت", "بابت / توضیحات", "تعداد واریزی پرونده",
        ])
        self.fin_table.setColumnHidden(0, True)
        self.fin_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.fin_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.fin_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.fin_table.setAlternatingRowColors(True)
        self.fin_table.setSortingEnabled(True)
        self.fin_table.verticalHeader().setVisible(False)
        self.fin_table.verticalHeader().setDefaultSectionSize(34)
        self.fin_table.itemSelectionChanged.connect(self.on_finance_selection_changed)
        self.fin_table.setLayoutDirection(Qt.RightToLeft)
        layout.addWidget(self.fin_table)
        return w

    def build_events_tab(self):
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setSpacing(10)
        page_title = QLabel("🗓  رویدادها و یادآورها")
        page_title.setStyleSheet("font-size:16px; font-weight:800;")
        layout.addWidget(page_title)
        hint = QLabel(
            "در این بخش می‌توانید جلسات دادگاه، مواعد قانونی و یادآورهای مرتبط با هر پرونده را ثبت کنید. "
            "گزارش هفتگی این رویدادها (شنبه تا جمعه) به‌صورت خودکار یا دستی برای ربات بله ارسال می‌شود."
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color:#8B96AC;")
        layout.addWidget(hint)

        top = QHBoxLayout()
        self.event_search = QLineEdit()
        self.event_search.setPlaceholderText("🔍  جستجو در عنوان، توضیحات، مکان یا شماره پرونده...")
        self.event_search.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.event_search.setLayoutDirection(Qt.RightToLeft)
        self.event_search.textChanged.connect(self.load_events)
        self.event_case_filter = QComboBox()
        self.event_case_filter.addItem("همه پرونده‌ها")
        self.event_case_filter.currentTextChanged.connect(self.load_events)
        self.event_range_filter = QComboBox()
        self.event_range_filter.addItems(["همه رویدادها", "این هفته", "هفته آینده", "امروز و فردا", "گذشته"])
        self.event_range_filter.currentTextChanged.connect(self.load_events)
        self.event_status_filter = QComboBox()
        self.event_status_filter.addItems(["همه وضعیت‌ها"] + EVENT_STATUSES)
        self.event_status_filter.currentTextChanged.connect(self.load_events)
        top.addWidget(self.event_search, 1)
        top.addWidget(self.event_case_filter)
        top.addWidget(self.event_range_filter)
        top.addWidget(self.event_status_filter)
        layout.addLayout(top)

        actions = QHBoxLayout()
        add_btn = QPushButton("➕ افزودن رویداد")
        add_btn.setObjectName("PrimaryBtn")
        edit_btn = QPushButton("✏️ ویرایش")
        delete_btn = QPushButton("🗑 حذف")
        delete_btn.setObjectName("DangerBtn")
        done_btn = QPushButton("✅ علامت‌گذاری انجام‌شده")
        export_btn = QPushButton("📊 خروجی اکسل")
        print_btn = QPushButton("🖨 چاپ برنامه هفتگی")
        send_btn = QPushButton("📨 ارسال گزارش این هفته به بله")
        send_next_btn = QPushButton("📨 ارسال گزارش هفته آینده")
        add_btn.clicked.connect(self.add_event)
        edit_btn.clicked.connect(self.edit_event)
        delete_btn.clicked.connect(self.delete_event_item)
        done_btn.clicked.connect(self.mark_event_done)
        export_btn.clicked.connect(self.export_events)
        print_btn.clicked.connect(lambda: self.print_weekly_schedule(0))
        send_btn.clicked.connect(lambda: self.send_weekly_report_now(0))
        send_next_btn.clicked.connect(lambda: self.send_weekly_report_now(1))
        for b in [add_btn, edit_btn, delete_btn, done_btn, export_btn, print_btn, send_btn, send_next_btn]:
            actions.addWidget(b)
        layout.addLayout(actions)

        self.events_table = QTableWidget(0, 9)
        self.events_table.setHorizontalHeaderLabels([
            "شناسه", "پرونده", "عنوان", "نوع رویداد", "تاریخ", "ساعت", "مکان", "وضعیت", "منبع",
        ])
        self.events_table.setColumnHidden(0, True)
        self.events_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.events_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.events_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.events_table.setAlternatingRowColors(True)
        self.events_table.setSortingEnabled(True)
        self.events_table.verticalHeader().setVisible(False)
        self.events_table.verticalHeader().setDefaultSectionSize(34)
        self.events_table.doubleClicked.connect(self.edit_event)
        self.events_table.setLayoutDirection(Qt.RightToLeft)
        self.events_table.setToolTip("برای ویرایش، روی هر رویداد دوبار کلیک کنید")
        layout.addWidget(self.events_table)

        legend = QLabel(
            "🔴 گذشته و انجام‌نشده   •   🔵 امروز   •   🟢 انجام‌شده   •   ⚪ لغوشده"
        )
        legend.setObjectName("SidebarSub")
        layout.addWidget(legend)
        return w

    def build_tasks_tab(self):
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setSpacing(10)
        page_title = QLabel("📓  دفترچه یادداشت")
        page_title.setStyleSheet("font-size:16px; font-weight:800;")
        layout.addWidget(page_title)
        hint = QLabel(
            "در این بخش می‌توانید کارهای روزانه، مهلت‌های قانونی (مثلاً مهلت اعتراض به رأی) و یادداشت‌های "
            "مرتبط با هر پرونده را با بازه تاریخی (از تاریخ تا تاریخ) ثبت کنید. برای مثال می‌توانید بنویسید "
            "«تنظیم دادخواست» و بازه‌ای که برای انجام آن وقت دارید را مشخص کنید، یا مهلت اعتراض را ثبت کنید و "
            "پس از اعتراض، آن را تیک بزنید. کارهای انجام‌شده و انجام‌نشده را می‌توانید جداگانه بررسی کنید."
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color:#8B96AC;")
        layout.addWidget(hint)

        top = QHBoxLayout()
        self.task_search = QLineEdit()
        self.task_search.setPlaceholderText("🔍  جستجو در عنوان، توضیحات یا شماره پرونده...")
        self.task_search.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.task_search.setLayoutDirection(Qt.RightToLeft)
        self.task_search.textChanged.connect(self.load_tasks)
        self.task_case_filter = QComboBox()
        self.task_case_filter.addItem("همه پرونده‌ها")
        self.task_case_filter.currentTextChanged.connect(self.load_tasks)
        self.task_status_filter = QComboBox()
        self.task_status_filter.addItems(["همه", "انجام‌نشده", "انجام‌شده", "سررسید گذشته (انجام‌نشده)"])
        self.task_status_filter.currentTextChanged.connect(self.load_tasks)
        top.addWidget(self.task_search, 1)
        top.addWidget(self.task_case_filter)
        top.addWidget(self.task_status_filter)
        layout.addLayout(top)

        actions = QHBoxLayout()
        add_btn = QPushButton("➕ افزودن یادداشت/کار جدید")
        add_btn.setObjectName("PrimaryBtn")
        edit_btn = QPushButton("✏️ ویرایش")
        delete_btn = QPushButton("🗑 حذف")
        delete_btn.setObjectName("DangerBtn")
        toggle_btn = QPushButton("✅ تیک زدن / برداشتن انجام‌شده")
        export_btn = QPushButton("📊 خروجی اکسل")
        add_btn.clicked.connect(self.add_task)
        edit_btn.clicked.connect(self.edit_task)
        delete_btn.clicked.connect(self.delete_task_item)
        toggle_btn.clicked.connect(self.toggle_task_done)
        export_btn.clicked.connect(self.export_tasks)
        for b in [add_btn, edit_btn, delete_btn, toggle_btn, export_btn]:
            actions.addWidget(b)
        layout.addLayout(actions)

        self.tasks_table = QTableWidget(0, 7)
        self.tasks_table.setHorizontalHeaderLabels([
            "شناسه", "پرونده", "عنوان", "از تاریخ", "تا تاریخ", "وضعیت", "توضیحات",
        ])
        self.tasks_table.setColumnHidden(0, True)
        self.tasks_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.tasks_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tasks_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tasks_table.setAlternatingRowColors(True)
        self.tasks_table.setSortingEnabled(True)
        self.tasks_table.verticalHeader().setVisible(False)
        self.tasks_table.verticalHeader().setDefaultSectionSize(34)
        self.tasks_table.doubleClicked.connect(self.edit_task)
        self.tasks_table.setLayoutDirection(Qt.RightToLeft)
        self.tasks_table.setToolTip("برای ویرایش، روی هر مورد دوبار کلیک کنید")
        layout.addWidget(self.tasks_table)

        bale_box = QGroupBox("ارسال دفترچه یادداشت به ربات بله")
        bale_layout = QHBoxLayout(bale_box)
        self.task_bale_filter = QComboBox()
        self.task_bale_filter.addItems(["همه کارها", "کارهای انجام‌نشده", "کارهای انجام‌شده", "مهلت‌های این هفته"])
        send_task_btn = QPushButton("📨 ارسال گزارش به بله")
        send_task_btn.clicked.connect(lambda: self.send_tasks_report_now())
        bale_layout.addWidget(QLabel("فیلتر ارسال:"))
        bale_layout.addWidget(self.task_bale_filter)
        bale_layout.addWidget(send_task_btn)
        bale_layout.addStretch()
        layout.addWidget(bale_box)

        legend = QLabel("🟢 انجام‌شده   •   🔴 مهلت گذشته و هنوز انجام‌نشده")
        legend.setObjectName("SidebarSub")
        layout.addWidget(legend)
        return w

    # ---------------- Style ----------------
    def apply_style(self):
        bg = get_setting("bg", "#0B1120")
        panel = get_setting("panel", "#111827")
        card = get_setting("card", "#1A2236")
        text = get_setting("text", "#F1F5F9")
        muted = get_setting("muted", "#8B96AC")
        border = get_setting("border", "#26314A")
        input_bg = get_setting("input", "#0F1626")
        button = get_setting("button", "#6366F1")
        button_text = get_setting("button_text", "#FFFFFF")
        accent = get_setting("accent", "#6366F1")
        danger = get_setting("danger", "#F43F5E")
        success = get_setting("success", "#22C55E")
        font_size = int(get_setting("font_size", "13"))
        radius = int(get_setting("radius", "14"))
        density = get_setting("density", "normal")
        pad = {
            "compact": "6px 10px",
            "normal": "10px 14px",
            "comfortable": "13px 18px",
        }.get(density, "10px 14px")

        self.setStyleSheet(f"""
            QWidget {{
                background: {bg};
                color: {text};
                font-family: "Vazirmatn", "Segoe UI", Tahoma, Arial;
                font-size: {font_size}px;
            }}
            QMainWindow {{
                background: {bg};
            }}
            QMenuBar {{
                background: {panel};
                color: {text};
                border-bottom: 1px solid {border};
                padding: 4px;
            }}
            QMenuBar::item {{
                padding: 8px 16px;
                border-radius: 8px;
                margin: 2px;
            }}
            QMenuBar::item:selected {{
                background: {accent};
                color: white;
            }}
            QMenu {{
                background: {panel};
                color: {text};
                border: 1px solid {border};
                border-radius: 10px;
                padding: 6px;
            }}
            QMenu::item {{
                padding: 8px 14px;
                border-radius: 6px;
            }}
            QMenu::item:selected {{
                background: {accent};
                color: white;
            }}
            QStatusBar {{
                background: {panel};
                color: {muted};
                border-top: 1px solid {border};
                padding: 4px 10px;
            }}
            QFrame#Sidebar {{
                background: {panel};
                border: 1px solid {border};
                border-radius: {radius + 6}px;
            }}
            QLabel#SidebarTitle {{
                font-size: 16px;
                font-weight: 800;
                color: {text};
            }}
            QLabel#SidebarSub {{
                color: {muted};
                font-size: 10.5px;
            }}
            QLabel#SidebarSection {{
                color: {muted};
                font-size: 10.5px;
                font-weight: 700;
                letter-spacing: 1px;
                margin-top: 6px;
                padding-right: 2px;
            }}
            QFrame#ClockBox {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                    stop:0 {accent}, stop:1 {card});
                border: 1px solid {accent};
                border-radius: {radius + 2}px;
            }}
            QLabel#ClockDay {{
                color: #FFFFFF;
                font-size: 12.5px;
                font-weight: 700;
                background: transparent;
            }}
            QLabel#ClockDate {{
                color: #FFFFFF;
                font-size: 16px;
                font-weight: 800;
                background: transparent;
            }}
            QLabel#ClockTime {{
                color: #E6E9F5;
                font-size: 12.5px;
                font-weight: 600;
                background: transparent;
            }}
            QPushButton {{
                background: {card};
                color: {text};
                border: 1px solid {border};
                border-radius: {radius}px;
                padding: {pad};
                font-weight: 600;
                text-align: right;
            }}
            QPushButton:hover {{
                background: {border};
                border: 1px solid {accent};
            }}
            QPushButton:pressed {{
                background: {accent};
                color: white;
            }}
            QPushButton#PrimaryBtn {{
                background: {button};
                color: {button_text};
                border: 1px solid {button};
                font-weight: 700;
            }}
            QPushButton#PrimaryBtn:hover {{
                background: {accent};
                border: 1px solid {accent};
            }}
            QPushButton#DangerBtn {{
                background: transparent;
                color: {danger};
                border: 1px solid {danger};
            }}
            QPushButton#DangerBtn:hover {{
                background: {danger};
                color: white;
            }}
            QPushButton#GhostBtn {{
                background: transparent;
                color: {muted};
                border: 1px solid {border};
            }}
            QPushButton#GhostBtn:hover {{
                background: {card};
                color: {text};
                border: 1px solid {accent};
            }}
            QPushButton#SideBtn {{
                background: transparent;
                border: 1px solid transparent;
                color: {text};
                font-weight: 600;
            }}
            QPushButton#SideBtn:hover {{
                background: {card};
                border: 1px solid {border};
            }}
            QLineEdit, QTextEdit, QComboBox, QSpinBox {{
                background: {input_bg};
                color: {text};
                border: 1px solid {border};
                border-radius: {radius}px;
                padding: {pad};
                selection-background-color: {accent};
            }}
            QLineEdit:focus, QTextEdit:focus, QComboBox:focus {{
                border: 1.5px solid {accent};
            }}
            QComboBox::drop-down {{
                border: none;
                width: 26px;
            }}
            QGroupBox {{
                border: 1px solid {border};
                border-radius: {radius}px;
                margin-top: 16px;
                padding: 16px;
                background: {panel};
                font-weight: 700;
            }}
            QGroupBox::title {{
                subcontrol-origin: margin;
                subcontrol-position: top right;
                padding: 2px 10px;
                color: {accent};
                background: {panel};
            }}
            QTabWidget::pane {{
                border: 1px solid {border};
                border-radius: {radius}px;
                background: {panel};
                padding: 10px;
                top: -1px;
            }}
            QTabBar::tab {{
                background: {card};
                color: {muted};
                border: 1px solid {border};
                padding: 10px 20px;
                border-radius: {radius}px;
                margin: 3px;
                font-weight: 600;
            }}
            QTabBar::tab:selected {{
                background: {accent};
                color: white;
                border: 1px solid {accent};
            }}
            QTabBar::tab:hover:!selected {{
                border: 1px solid {accent};
            }}
            QTableWidget {{
                background: {panel};
                alternate-background-color: {card};
                gridline-color: {border};
                border: 1px solid {border};
                border-radius: {radius}px;
                selection-background-color: {accent};
                selection-color: white;
            }}
            QTableWidget::item {{
                padding: 4px 8px;
                border-bottom: 1px solid {border};
            }}
            QHeaderView::section {{
                background: {card};
                color: {text};
                border: none;
                border-bottom: 2px solid {accent};
                padding: 10px 8px;
                font-weight: 700;
            }}
            QListWidget {{
                background: {input_bg};
                border: 1px solid {border};
                border-radius: {radius}px;
                padding: 6px;
            }}
            QListWidget::item {{
                padding: 6px;
                border-radius: 8px;
            }}
            QListWidget::item:selected {{
                background: {accent};
                color: white;
            }}
            QTextEdit#DashboardText {{
                background: {card};
                border: 1px solid {border};
                border-radius: {radius + 4}px;
                padding: 14px;
            }}
            QCheckBox {{
                spacing: 8px;
            }}
            QCheckBox::indicator {{
                width: 18px;
                height: 18px;
                border-radius: 5px;
                border: 1.5px solid {border};
                background: {input_bg};
            }}
            QCheckBox::indicator:checked {{
                background: {accent};
                border: 1.5px solid {accent};
            }}
            QToolTip {{
                background: {card};
                color: {text};
                border: 1px solid {accent};
                border-radius: 8px;
                padding: 8px;
            }}
            QScrollBar:vertical {{
                background: transparent;
                width: 10px;
                margin: 2px;
            }}
            QScrollBar::handle:vertical {{
                background: {border};
                border-radius: 5px;
                min-height: 30px;
            }}
            QScrollBar::handle:vertical:hover {{
                background: {accent};
            }}
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
                height: 0px;
            }}
            QScrollBar:horizontal {{
                background: transparent;
                height: 10px;
                margin: 2px;
            }}
            QScrollBar::handle:horizontal {{
                background: {border};
                border-radius: 5px;
                min-width: 30px;
            }}
            QScrollBar::handle:horizontal:hover {{
                background: {accent};
            }}
            QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
                width: 0px;
            }}
            QSplitter::handle {{
                background: {border};
                border-radius: 2px;
                margin: 4px;
            }}
        """)

    # ---------------- Clock ----------------
    def update_clock(self):
        """به‌روزرسانی کادر ساعت، تاریخ و روز هفته شمسی در نوار کناری (هر ثانیه)."""
        if not hasattr(self, "clock_day_label"):
            return
        if jdatetime:
            now = jdatetime.datetime.now()
            weekday_idx = now.weekday()
            date_str = now.strftime("%Y/%m/%d")
        else:
            now = datetime.now()
            weekday_idx = now.weekday()
            date_str = now.strftime("%Y/%m/%d")
        day_name = PERSIAN_WEEKDAYS[weekday_idx]
        time_str = datetime.now().strftime("%H:%M:%S")
        self.clock_day_label.setText(f"📅 {day_name}")
        self.clock_date_label.setText(date_str)
        self.clock_time_label.setText(f"🕒 {time_str}")

    # ---------------- Data Loading ----------------
    def reload_all(self):
        self.load_cases()
        self.load_finances()
        self.populate_event_case_filter()
        self.load_events()
        self.populate_task_case_filter()
        self.load_tasks()
        self.update_dashboard()
        self.update_finance_panel()
        self.update_status_summary()

    def update_status_summary(self):
        conn = connect_db()
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM cases")
        total = cur.fetchone()[0] or 0
        cur.execute("SELECT COUNT(*) FROM finances")
        fin_total = cur.fetchone()[0] or 0
        cur.execute("SELECT COUNT(*) FROM events WHERE event_type<>'رویداد سیستمی'")
        ev_total = cur.fetchone()[0] or 0
        conn.close()
        self.statusBar().showMessage(
            f"تعداد کل پرونده‌ها: {total}    |    تعداد کل تراکنش‌های مالی: {fin_total}    |    تعداد کل رویدادها: {ev_total}"
        )

    def load_cases(self):
        search = self.case_search.text().strip() if hasattr(self, "case_search") else ""
        status = self.case_status_filter.currentText() if hasattr(self, "case_status_filter") else "همه وضعیت‌ها"
        conn = connect_db()
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        sql = "SELECT * FROM cases WHERE 1=1"
        params = []
        if search:
            like = f"%{search}%"
            sql += """
                AND (
                    case_number LIKE ? OR client_name LIKE ? OR subject LIKE ?
                    OR opponent LIKE ? OR branch LIKE ? OR archive LIKE ?
                )
            """
            params.extend([like] * 6)
        if status and status != "همه وضعیت‌ها":
            sql += " AND status=?"
            params.append(status)
        sql += " ORDER BY CAST(case_number AS INTEGER) ASC"
        cur.execute(sql, params)
        rows = cur.fetchall()
        # مانده حساب هر پرونده برای رنگ‌بندی سطرها
        cur.execute("""
            SELECT c.case_number, c.fee_agreement,
                   IFNULL(SUM(CAST(REPLACE(f.amount, ',', '') AS INTEGER)), 0) paid
            FROM cases c
            LEFT JOIN finances f ON f.case_number = c.case_number
            GROUP BY c.case_number
        """)
        debt_map = {}
        for r in cur.fetchall():
            debt_map[r["case_number"]] = max(numeric_value(r["fee_agreement"]) - numeric_value(r["paid"]), 0)
        conn.close()
        self.cases_table.setSortingEnabled(False)
        self.cases_table.setRowCount(0)
        status_colors = {
            "مختومه": QColor(get_setting("success", "#22C55E")).lighter(190),
            "بایگانی": QColor(get_setting("muted", "#8B96AC")).lighter(190),
        }
        for row in rows:
            r = self.cases_table.rowCount()
            self.cases_table.insertRow(r)
            values = [
                row["id"], row["case_number"], row["archive"], row["case_type"],
                row["client_name"], row["subject"], row["opponent"], row["branch"],
                row["status"], row["date"], format_toman(row["fee_agreement"]),
            ]
            has_debt = debt_map.get(row["case_number"], 0) > 0
            bg_color = None
            if has_debt and row["status"] not in ("مختومه", "بایگانی"):
                bg_color = QColor("#F43F5E").lighter(185)
            elif row["status"] in status_colors:
                bg_color = status_colors[row["status"]]
            for c, v in enumerate(values):
                item = QTableWidgetItem(str(v or ""))
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if bg_color is not None:
                    item.setBackground(bg_color)
                    item.setForeground(QColor("#1F2937"))
                self.cases_table.setItem(r, c, item)
        self.cases_table.setSortingEnabled(True)

    def load_finances(self):
        search = self.finance_search.text().strip() if hasattr(self, "finance_search") else ""
        conn = connect_db()
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        sql = """
            SELECT
                f.*,
                (SELECT COUNT(*) FROM finances fx WHERE fx.case_number = f.case_number) AS payment_count
            FROM finances f
            WHERE 1=1
        """
        params = []
        if search:
            like = f"%{search}%"
            sql += """
                AND (
                    f.case_number LIKE ? OR f.payer_name LIKE ? OR f.pay_method LIKE ?
                    OR f.pay_date LIKE ? OR f.description LIKE ?
                )
            """
            params.extend([like] * 5)
        sql += " ORDER BY f.id DESC"
        cur.execute(sql, params)
        rows = cur.fetchall()
        conn.close()
        self.fin_table.setSortingEnabled(False)
        self.fin_table.setRowCount(0)
        for row in rows:
            r = self.fin_table.rowCount()
            self.fin_table.insertRow(r)
            values = [
                row["id"], row["case_number"], row["payer_name"], format_toman(row["amount"]),
                row["pay_method"], row["pay_date"], row["description"], f'{row["payment_count"]} بار',
            ]
            for c, v in enumerate(values):
                item = QTableWidgetItem(str(v or ""))
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                self.fin_table.setItem(r, c, item)
        self.fin_table.setSortingEnabled(True)

    def populate_event_case_filter(self):
        current = self.event_case_filter.currentText() if hasattr(self, "event_case_filter") else "همه پرونده‌ها"
        self.event_case_filter.blockSignals(True)
        self.event_case_filter.clear()
        self.event_case_filter.addItem("همه پرونده‌ها")
        for cn in get_all_case_numbers():
            self.event_case_filter.addItem(cn)
        idx = self.event_case_filter.findText(current)
        self.event_case_filter.setCurrentIndex(idx if idx >= 0 else 0)
        self.event_case_filter.blockSignals(False)

    def load_events(self):
        if not hasattr(self, "events_table"):
            return
        search = self.event_search.text().strip()
        case_filter = self.event_case_filter.currentText()
        range_filter = self.event_range_filter.currentText()
        status_filter = self.event_status_filter.currentText()
        date_from, date_to = None, None
        today = jalali_today()
        if range_filter == "این هفته":
            week = get_week_range(0)
            date_from, date_to = week[0][1], week[-1][1]
        elif range_filter == "هفته آینده":
            week = get_week_range(1)
            date_from, date_to = week[0][1], week[-1][1]
        elif range_filter == "امروز و فردا":
            if jdatetime:
                tomorrow = (jdatetime.date.today() + jdatetime.timedelta(days=1)).strftime("%Y/%m/%d")
            else:
                tomorrow = (datetime.today() + timedelta(days=1)).strftime("%Y/%m/%d")
            date_from, date_to = today, tomorrow
        elif range_filter == "گذشته":
            date_to = today
        cn = case_filter if case_filter and case_filter != "همه پرونده‌ها" else None
        rows = get_events(case_number=cn, date_from=date_from, date_to=date_to, search=search or None, status=status_filter)
        self.events_table.setSortingEnabled(False)
        self.events_table.setRowCount(0)
        for row in rows:
            r = self.events_table.rowCount()
            self.events_table.insertRow(r)
            values = [
                row["id"], row["case_number"] or "-", row["title"], row["event_type"],
                row["event_date"], row["event_time"] or "-", row["location"] or "-",
                row["status"], row["source"],
            ]
            status_val = row["status"] or ""
            date_val = row["event_date"] or ""
            bg_color = None
            if status_val == "انجام‌شده":
                bg_color = QColor(get_setting("success", "#22C55E")).lighter(190)
            elif status_val == "لغوشده":
                bg_color = QColor(get_setting("muted", "#8B96AC")).lighter(190)
            elif date_val and date_val < today and status_val not in ("انجام‌شده", "لغوشده"):
                bg_color = QColor(get_setting("danger", "#F43F5E")).lighter(185)
            elif date_val == today:
                bg_color = QColor(get_setting("accent", "#6366F1")).lighter(185)
            for c, v in enumerate(values):
                item = QTableWidgetItem(str(v or ""))
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if bg_color is not None:
                    item.setBackground(bg_color)
                    item.setForeground(QColor("#1F2937"))
                self.events_table.setItem(r, c, item)
        self.events_table.setSortingEnabled(True)

    def populate_task_case_filter(self):
        current = self.task_case_filter.currentText() if hasattr(self, "task_case_filter") else "همه پرونده‌ها"
        self.task_case_filter.blockSignals(True)
        self.task_case_filter.clear()
        self.task_case_filter.addItem("همه پرونده‌ها")
        for cn in get_all_case_numbers():
            self.task_case_filter.addItem(cn)
        idx = self.task_case_filter.findText(current)
        self.task_case_filter.setCurrentIndex(idx if idx >= 0 else 0)
        self.task_case_filter.blockSignals(False)

    def load_tasks(self):
        if not hasattr(self, "tasks_table"):
            return
        search = self.task_search.text().strip()
        case_filter = self.task_case_filter.currentText()
        status_filter = self.task_status_filter.currentText()
        cn = case_filter if case_filter and case_filter != "همه پرونده‌ها" else None
        done = None
        if status_filter == "انجام‌شده":
            done = True
        elif status_filter in ("انجام‌نشده", "سررسید گذشته (انجام‌نشده)"):
            done = False
        rows = get_tasks(case_number=cn, search=search or None, done=done)
        today = jalali_today()
        if status_filter == "سررسید گذشته (انجام‌نشده)":
            rows = [t for t in rows if t["date_to"] and t["date_to"] < today]
        self.tasks_table.setSortingEnabled(False)
        self.tasks_table.setRowCount(0)
        for row in rows:
            r = self.tasks_table.rowCount()
            self.tasks_table.insertRow(r)
            status_text = "✅ انجام‌شده" if row["done"] else "🔲 انجام‌نشده"
            values = [
                row["id"], row["case_number"] or "-", row["title"],
                row["date_from"] or "-", row["date_to"] or "-", status_text, row["description"] or "",
            ]
            bg_color = None
            if row["done"]:
                bg_color = QColor(get_setting("success", "#22C55E")).lighter(190)
            elif row["date_to"] and row["date_to"] < today:
                bg_color = QColor(get_setting("danger", "#F43F5E")).lighter(185)
            for c, v in enumerate(values):
                item = QTableWidgetItem(str(v))
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if bg_color is not None:
                    item.setBackground(bg_color)
                    item.setForeground(QColor("#1F2937"))
                self.tasks_table.setItem(r, c, item)
        self.tasks_table.setSortingEnabled(True)

    # ---------------- Dashboard ----------------
    def update_dashboard(self):
        conn = connect_db()
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM cases")
        total_cases = cur.fetchone()[0] or 0
        cur.execute("SELECT COUNT(*) FROM cases WHERE status='جاری'")
        active_cases = cur.fetchone()[0] or 0
        cur.execute("SELECT COUNT(*) FROM cases WHERE status='مختومه'")
        closed_cases = cur.fetchone()[0] or 0
        cur.execute("SELECT case_type, COUNT(*) c FROM cases GROUP BY case_type")
        type_rows = cur.fetchall()
        type_data = {r["case_type"] or "نامشخص": r["c"] for r in type_rows}
        cur.execute("SELECT fee_agreement FROM cases")
        total_fee = sum(numeric_value(r[0]) for r in cur.fetchall())
        cur.execute("SELECT amount FROM finances")
        total_income = sum(numeric_value(r[0]) for r in cur.fetchall())
        total_debt = max(total_fee - total_income, 0)
        collection_rate = int(round((total_income / total_fee) * 100)) if total_fee > 0 else 0
        today = jalali_today()
        ym = today[:7]
        cur.execute("SELECT amount, pay_date FROM finances")
        fin_rows = cur.fetchall()
        month_income = 0
        for r in fin_rows:
            amount = numeric_value(r["amount"])
            d = r["pay_date"] or ""
            if d.startswith(ym):
                month_income += amount
        week = get_week_range(0)
        cur.execute(
            "SELECT COUNT(*) FROM events WHERE event_type<>'رویداد سیستمی' AND event_date>=? AND event_date<=?",
            (week[0][1], week[-1][1]),
        )
        week_events_count = cur.fetchone()[0] or 0
        cur.execute("""
            SELECT c.case_number, c.client_name, c.subject,
                   IFNULL(SUM(CAST(REPLACE(f.amount, ',', '') AS INTEGER)), 0) paid,
                   c.fee_agreement
            FROM cases c
            LEFT JOIN finances f ON f.case_number = c.case_number
            GROUP BY c.case_number
            ORDER BY c.id DESC
            LIMIT 5
        """)
        latest_cases = cur.fetchall()
        cur.execute("SELECT * FROM finances ORDER BY id DESC LIMIT 5")
        latest_finances = cur.fetchall()
        cur.execute("""
            SELECT * FROM events WHERE event_type<>'رویداد سیستمی' AND event_date>=?
            ORDER BY event_date ASC, event_time ASC LIMIT 5
        """, (today,))
        upcoming_events = cur.fetchall()
        conn.close()

        self.cards["total_cases"].set_values(total_cases, "تعداد کل پرونده‌های ثبت‌شده")
        self.cards["active_cases"].set_values(active_cases, "پرونده‌های در جریان رسیدگی")
        self.cards["closed_cases"].set_values(closed_cases, "پرونده‌های پایان‌یافته")
        self.cards["total_fee"].set_values(format_toman(total_fee), "جمع کل حق‌الوکاله‌های توافقی")
        self.cards["total_income"].set_values(format_toman(total_income), "کل مبالغ وصول‌شده")
        self.cards["total_debt"].set_values(format_toman(total_debt), "مطالبات باقی‌مانده")
        self.cards["collection_rate"].set_values(f"{collection_rate}٪", "نسبت وصولی به کل قراردادها")
        self.cards["month_income"].set_values(format_toman(month_income), f"ماه جاری: {ym}")
        self.cards["week_events"].set_values(week_events_count, f"بازه: {week[0][1]} تا {week[-1][1]}")
        self.chart.set_data(type_data)

        latest_case_html = ""
        for r in latest_cases:
            fee = numeric_value(r["fee_agreement"])
            paid = numeric_value(r["paid"])
            debt = max(fee - paid, 0)
            latest_case_html += f"""
                <tr>
                    <td>{html_escape(r["case_number"])}</td>
                    <td>{html_escape(r["client_name"])}</td>
                    <td>{html_escape(r["subject"])}</td>
                    <td>{format_toman(paid)}</td>
                    <td>{format_toman(debt)}</td>
                </tr>
            """
        latest_fin_html = ""
        for r in latest_finances:
            latest_fin_html += f"""
                <tr>
                    <td>{html_escape(r["case_number"])}</td>
                    <td>{html_escape(r["payer_name"])}</td>
                    <td>{format_toman(r["amount"])}</td>
                    <td>{html_escape(r["pay_date"])}</td>
                </tr>
            """
        upcoming_html = ""
        for r in upcoming_events:
            upcoming_html += f"""
                <tr>
                    <td>{html_escape(r["event_date"])}</td>
                    <td>{html_escape(r["event_time"] or "-")}</td>
                    <td>{html_escape(r["title"])}</td>
                    <td>{html_escape(r["case_number"] or "-")}</td>
                </tr>
            """
        accent = get_setting("accent", "#6366F1")
        text_c = get_setting("text", "#F1F5F9")
        muted_c = get_setting("muted", "#8B96AC")
        border_c = get_setting("border", "#26314A")
        dashboard_html = f"""
        <div dir="rtl" style="font-family:Tahoma; line-height:1.9; color:{text_c};">
            <h2 style="margin-top:0; color:{accent};">خلاصه وضعیت مدیریتی دفتر</h2>
            <p>
                در حال حاضر <b>{total_cases}</b> پرونده در سامانه ثبت شده است؛
                از این تعداد <b>{active_cases}</b> پرونده در جریان رسیدگی و
                <b>{closed_cases}</b> پرونده مختومه هستند.
            </p>
            <p>
                جمع حق‌الوکاله توافقی دفتر برابر با <b>{format_toman(total_fee)}</b> و
                مجموع وجوه وصول‌شده برابر با <b>{format_toman(total_income)}</b> است
                (معادل <b>{collection_rate}٪</b> از کل قراردادها).
                مانده مطالبات ثبت‌شده نیز <b>{format_toman(total_debt)}</b> می‌باشد.
            </p>
            <p>
                در هفته جاری (<b>{week[0][1]}</b> تا <b>{week[-1][1]}</b>) مجموعاً
                <b>{week_events_count}</b> رویداد و جلسه ثبت شده است.
            </p>
            <hr style="border-color:{border_c};">
            <h3 style="color:{accent};">پنج رویداد نزدیک پیش‌رو</h3>
            <table width="100%" border="1" cellspacing="0" cellpadding="6"
                   style="border-collapse:collapse; text-align:center; border-color:{border_c};">
                <tr><th>تاریخ</th><th>ساعت</th><th>عنوان</th><th>پرونده</th></tr>
                {upcoming_html or '<tr><td colspan="4">رویداد پیش‌رویی ثبت نشده است</td></tr>'}
            </table>
            <h3 style="color:{accent};">پنج پرونده اخیر</h3>
            <table width="100%" border="1" cellspacing="0" cellpadding="6"
                   style="border-collapse:collapse; text-align:center; border-color:{border_c};">
                <tr><th>پرونده</th><th>موکل</th><th>موضوع</th><th>پرداختی</th><th>مانده</th></tr>
                {latest_case_html or '<tr><td colspan="5">موردی وجود ندارد</td></tr>'}
            </table>
            <h3 style="color:{accent};">پنج تراکنش مالی اخیر</h3>
            <table width="100%" border="1" cellspacing="0" cellpadding="6"
                   style="border-collapse:collapse; text-align:center; border-color:{border_c};">
                <tr><th>پرونده</th><th>پرداخت‌کننده</th><th>مبلغ</th><th>تاریخ</th></tr>
                {latest_fin_html or '<tr><td colspan="4">موردی وجود ندارد</td></tr>'}
            </table>
        </div>
        """
        self.dashboard_text.setHtml(dashboard_html)

    # ---------------- Selection Helpers ----------------
    def selected_case_number(self):
        row = self.cases_table.currentRow()
        if row >= 0:
            item = self.cases_table.item(row, 1)
            return item.text() if item else ""
        row = self.fin_table.currentRow()
        if row >= 0:
            item = self.fin_table.item(row, 1)
            return item.text() if item else ""
        return ""

    def selected_case_id(self):
        row = self.cases_table.currentRow()
        if row >= 0:
            item = self.cases_table.item(row, 0)
            return int(item.text()) if item and item.text().isdigit() else None
        return None

    def selected_finance_id(self):
        row = self.fin_table.currentRow()
        if row >= 0:
            item = self.fin_table.item(row, 0)
            return int(item.text()) if item and item.text().isdigit() else None
        return None

    def selected_event_id(self):
        row = self.events_table.currentRow()
        if row >= 0:
            item = self.events_table.item(row, 0)
            return int(item.text()) if item and item.text().isdigit() else None
        return None

    def selected_task_id(self):
        row = self.tasks_table.currentRow()
        if row >= 0:
            item = self.tasks_table.item(row, 0)
            return int(item.text()) if item and item.text().isdigit() else None
        return None

    def on_case_selection_changed(self):
        self.update_finance_panel()

    def on_finance_selection_changed(self):
        self.update_finance_panel()

    # ---------------- Finance Panel ----------------
    def update_finance_panel(self):
        cn = self.selected_case_number()
        row = get_case_by_number(cn) if cn else None
        if not row:
            self.fin_client.setText("-")
            self.fin_total_paid.setText("0 تومان")
            self.fin_this_year.setText("0 تومان")
            self.fin_fee.setText("0 تومان")
            self.fin_debt.setText("0 تومان")
            self.fin_payment_count.setText("0 بار")
            return
        finances = get_finances_by_case(cn)
        total_paid = sum(numeric_value(f["amount"]) for f in finances)
        year = jalali_today()[:4]
        this_year = sum(
            numeric_value(f["amount"]) for f in finances if (f["pay_date"] or "").startswith(year)
        )
        fee = numeric_value(row["fee_agreement"])
        debt = max(fee - total_paid, 0)
        self.fin_client.setText(row["client_name"] or "-")
        self.fin_total_paid.setText(format_toman(total_paid))
        self.fin_this_year.setText(format_toman(this_year))
        self.fin_fee.setText(format_toman(fee))
        self.fin_debt.setText(format_toman(debt))
        self.fin_payment_count.setText(f"{len(finances)} بار")

    # ---------------- Case / Finance Actions ----------------
    def add_case(self):
        dlg = CaseDialog(self)
        if dlg.exec():
            self.reload_all()
            self.statusBar().showMessage("پرونده جدید با موفقیت ثبت شد.", 4000)

    def edit_case(self):
        cid = self.selected_case_id()
        if not cid:
            show_error(self, "ابتدا یک پرونده را از فهرست انتخاب کنید.")
            return
        dlg = CaseDialog(self, cid)
        if dlg.exec():
            self.reload_all()
            self.statusBar().showMessage("تغییرات پرونده با موفقیت ذخیره شد.", 4000)

    def delete_case(self):
        cid = self.selected_case_id()
        cn = self.selected_case_number()
        if not cid or not cn:
            show_error(self, "ابتدا یک پرونده را از فهرست انتخاب کنید.")
            return
        if not ask_confirm(
            self, "حذف پرونده",
            f"آیا از حذف کامل پرونده شماره «{cn}» مطمئن هستید؟\n"
            "تمام تراکنش‌های مالی، رویدادها و تاریخچه این پرونده نیز حذف خواهند شد.\n"
            "این عملیات غیرقابل بازگشت است."
        ):
            return
        conn = connect_db()
        cur = conn.cursor()
        cur.execute("DELETE FROM cases WHERE id=?", (cid,))
        cur.execute("DELETE FROM finances WHERE case_number=?", (cn,))
        cur.execute("DELETE FROM case_history WHERE case_number=?", (cn,))
        cur.execute("DELETE FROM events WHERE case_number=?", (cn,))
        cur.execute("DELETE FROM tasks WHERE case_number=?", (cn,))
        conn.commit()
        conn.close()
        self.reload_all()
        self.statusBar().showMessage(f"پرونده شماره {cn} حذف شد.", 4000)

    def add_finance(self):
        cn = self.selected_case_number()
        dlg = FinanceDialog(self, cn)
        if dlg.exec():
            self.reload_all()
            self.statusBar().showMessage("تراکنش مالی با موفقیت ثبت شد.", 4000)

    def delete_finance_item(self):
        fid = self.selected_finance_id()
        if not fid:
            show_error(self, "ابتدا یک تراکنش را انتخاب کنید.")
            return
        if not ask_confirm(self, "حذف تراکنش", "آیا از حذف این تراکنش مطمئن هستید؟"):
            return
        conn = connect_db()
        cur = conn.cursor()
        cur.execute("DELETE FROM finances WHERE id=?", (fid,))
        conn.commit()
        conn.close()
        self.reload_all()
        self.statusBar().showMessage("تراکنش مالی حذف شد.", 4000)

    def open_selected_case_folder(self):
        cn = self.selected_case_number()
        if not cn:
            show_error(self, "ابتدا یک پرونده را انتخاب کنید.")
            return
        open_path(get_case_folder(cn))

    def view_case_events(self):
        cn = self.selected_case_number()
        if not cn:
            show_error(self, "ابتدا یک پرونده را از فهرست انتخاب کنید.")
            return
        idx = self.tabs.indexOf(self.events_tab)
        self.tabs.setCurrentIndex(idx)
        pos = self.event_case_filter.findText(cn)
        if pos >= 0:
            self.event_case_filter.setCurrentIndex(pos)
        self.event_range_filter.setCurrentText("همه رویدادها")
        self.load_events()

    # ---------------- Event Actions ----------------
    def add_event(self):
        cn = self.selected_case_number()
        dlg = EventDialog(self, default_case_number=cn or None)
        if dlg.exec():
            self.reload_all()
            self.statusBar().showMessage("رویداد جدید با موفقیت ثبت شد.", 4000)

    def edit_event(self):
        eid = self.selected_event_id()
        if not eid:
            show_error(self, "ابتدا یک رویداد را از فهرست انتخاب کنید.")
            return
        dlg = EventDialog(self, event_id=eid)
        if dlg.exec():
            self.reload_all()
            self.statusBar().showMessage("رویداد با موفقیت ویرایش شد.", 4000)

    def delete_event_item(self):
        eid = self.selected_event_id()
        if not eid:
            show_error(self, "ابتدا یک رویداد را انتخاب کنید.")
            return
        if not ask_confirm(self, "حذف رویداد", "آیا از حذف این رویداد مطمئن هستید؟"):
            return
        delete_event_row(eid)
        self.reload_all()
        self.statusBar().showMessage("رویداد حذف شد.", 4000)

    def mark_event_done(self):
        eid = self.selected_event_id()
        if not eid:
            show_error(self, "ابتدا یک رویداد را انتخاب کنید.")
            return
        set_event_status(eid, "انجام‌شده")
        self.reload_all()
        self.statusBar().showMessage("رویداد به‌عنوان انجام‌شده علامت‌گذاری شد.", 4000)

    def export_events(self):
        headers = ["شماره پرونده", "عنوان", "نوع رویداد", "تاریخ", "ساعت", "مکان", "وضعیت", "توضیحات", "منبع"]
        rows = get_events()
        data = [
            [r["case_number"], r["title"], r["event_type"], r["event_date"], r["event_time"],
             r["location"], r["status"], r["notes"], r["source"]]
            for r in rows
        ]
        self._export_data(headers, data, "رویدادها", "events_export")

    # ---------------- Task Notebook Actions ----------------
    def add_task(self):
        cn = self.selected_case_number()
        dlg = TaskDialog(self, default_case_number=cn or None)
        if dlg.exec():
            self.reload_all()
            self.statusBar().showMessage("یادداشت/کار جدید با موفقیت ثبت شد.", 4000)

    def edit_task(self):
        tid = self.selected_task_id()
        if not tid:
            show_error(self, "ابتدا یک مورد را از فهرست انتخاب کنید.")
            return
        dlg = TaskDialog(self, task_id=tid)
        if dlg.exec():
            self.reload_all()
            self.statusBar().showMessage("مورد با موفقیت ویرایش شد.", 4000)

    def delete_task_item(self):
        tid = self.selected_task_id()
        if not tid:
            show_error(self, "ابتدا یک مورد را انتخاب کنید.")
            return
        if not ask_confirm(self, "حذف مورد", "آیا از حذف این یادداشت/کار مطمئن هستید؟"):
            return
        delete_task_row(tid)
        self.reload_all()
        self.statusBar().showMessage("مورد حذف شد.", 4000)

    def toggle_task_done(self):
        tid = self.selected_task_id()
        if not tid:
            show_error(self, "ابتدا یک مورد را انتخاب کنید.")
            return
        row = get_task_by_id(tid)
        if not row:
            return
        set_task_done(tid, not bool(row["done"]))
        self.reload_all()
        self.statusBar().showMessage("وضعیت مورد به‌روزرسانی شد.", 4000)

    def export_tasks(self):
        headers = ["شماره پرونده", "عنوان", "از تاریخ", "تا تاریخ", "وضعیت", "توضیحات"]
        rows = get_tasks()
        data = [
            [
                r["case_number"], r["title"], r["date_from"], r["date_to"],
                "انجام‌شده" if r["done"] else "انجام‌نشده", r["description"],
            ]
            for r in rows
        ]
        self._export_data(headers, data, "دفترچه یادداشت", "tasks_export")

    def send_tasks_report_now(self, filter_type=None):
        if not filter_type:
            filter_type = self.task_bale_filter.currentText() if hasattr(self, "task_bale_filter") else "همه کارها"
        text = build_tasks_report_text(filter_type)
        token = get_setting("bale_token", "")
        chat_id = get_setting("bale_chat_id", "")
        ok, msg = send_bale_message(token, chat_id, text)
        if ok:
            show_info(self, "گزارش دفترچه یادداشت با موفقیت برای ربات بله ارسال شد.")
        else:
            show_error(
                self,
                f"ارسال گزارش با خطا مواجه شد:\n{msg}\n\n"
                "لطفاً از منوی «سامانه ⟵ تنظیمات سامانه ⟵ ربات بله»، توکن و شناسه چت را بررسی کنید."
            )

    # ---------------- Bale Bot ----------------
    def send_weekly_report_now(self, offset=0):
        text = build_weekly_report_text(offset)
        token = get_setting("bale_token", "")
        chat_id = get_setting("bale_chat_id", "")
        ok, msg = send_bale_message(token, chat_id, text)
        if ok:
            show_info(self, "گزارش هفتگی رویدادها با موفقیت برای ربات بله ارسال شد.")
            if offset == 0:
                set_setting("bale_last_sent_week", current_week_key(0))
        else:
            show_error(
                self,
                f"ارسال گزارش با خطا مواجه شد:\n{msg}\n\n"
                "لطفاً از منوی «سامانه ⟵ تنظیمات سامانه ⟵ ربات بله»، توکن و شناسه چت را بررسی کنید."
            )

    def check_weekly_bale_report(self):
        try:
            if get_setting("bale_auto_send", "0") != "1":
                return
            report_day = get_setting("bale_report_day", "شنبه")
            report_time = get_setting("bale_report_time", "08:00")
            if current_persian_weekday() != report_day:
                return
            now_time = datetime.now().strftime("%H:%M")
            if now_time < report_time:
                return
            week_key = current_week_key(0)
            if get_setting("bale_last_sent_week", "") == week_key:
                return
            text = build_weekly_report_text(0)
            token = get_setting("bale_token", "")
            chat_id = get_setting("bale_chat_id", "")
            ok, _ = send_bale_message(token, chat_id, text)
            if ok:
                set_setting("bale_last_sent_week", week_key)
                self.statusBar().showMessage("گزارش هفتگی رویدادها به‌صورت خودکار برای ربات بله ارسال شد.", 6000)
        except Exception:
            pass

    def show_today_reminder(self):
        if get_setting("startup_reminder", "1") != "1":
            return
        today = jalali_today()
        if jdatetime:
            tomorrow = (jdatetime.date.today() + jdatetime.timedelta(days=1)).strftime("%Y/%m/%d")
        else:
            tomorrow = (datetime.today() + timedelta(days=1)).strftime("%Y/%m/%d")
        today_events = [
            e for e in get_events(date_from=today, date_to=today)
            if e["event_type"] != "رویداد سیستمی" and (e["status"] or "") not in ("انجام‌شده", "لغوشده")
        ]
        tomorrow_events = [
            e for e in get_events(date_from=tomorrow, date_to=tomorrow)
            if e["event_type"] != "رویداد سیستمی" and (e["status"] or "") not in ("انجام‌شده", "لغوشده")
        ]
        if not today_events and not tomorrow_events:
            return
        lines = []
        if today_events:
            lines.append(f"📌 رویدادهای امروز ({today}):")
            for e in today_events:
                line = f"  📄 {e['title']}"
                if e["event_time"]:
                    line += f" — ساعت {e['event_time']}"
                if e["case_number"]:
                    line += f" — پرونده {e['case_number']}"
                lines.append(line)
        if tomorrow_events:
            if lines:
                lines.append("")
            lines.append(f"📌 رویدادهای فردا ({tomorrow}):")
            for e in tomorrow_events:
                line = f"  📄 {e['title']}"
                if e["event_time"]:
                    line += f" — ساعت {e['event_time']}"
                if e["case_number"]:
                    line += f" — پرونده {e['case_number']}"
                lines.append(line)
        show_info(self, "\n".join(lines))

    # ---------------- Settings / Backup ----------------
    def open_settings(self):
        dlg = SettingsDialog(self)
        if dlg.exec():
            self.apply_style()
            self.reload_all()
            self.statusBar().showMessage("تنظیمات با موفقیت به‌روزرسانی شد.", 4000)

    def quick_backup(self):
        try:
            os.makedirs(get_backup_dir(), exist_ok=True)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            dest = os.path.join(get_backup_dir(), f"cases_backup_{stamp}.db")
            shutil.copy2(DB, dest)
            show_info(self, f"پشتیبان با موفقیت ذخیره شد:\n{dest}")
        except Exception as e:
            show_error(self, f"تهیه پشتیبان با خطا مواجه شد:\n{e}")

    # ---------------- Excel / CSV Export ----------------
    def export_cases(self):
        headers = [
            "شماره پرونده", "شماره بایگانی", "نوع دعوی", "نام موکل", "کد ملی",
            "تلفن", "موضوع پرونده", "طرف مقابل", "شعبه", "وضعیت", "تاریخ ثبت", "حق‌الوکاله (تومان)",
        ]
        conn = connect_db()
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT * FROM cases ORDER BY CAST(case_number AS INTEGER) ASC")
        rows = cur.fetchall()
        conn.close()
        data = [
            [
                r["case_number"], r["archive"], r["case_type"], r["client_name"], r["national_id"],
                r["phone"], r["subject"], r["opponent"], r["branch"], r["status"], r["date"],
                numeric_value(r["fee_agreement"]),
            ]
            for r in rows
        ]
        self._export_data(headers, data, "پرونده‌ها", "cases_export")

    def export_finances(self):
        headers = ["شماره پرونده", "پرداخت‌کننده", "مبلغ (تومان)", "روش پرداخت", "تاریخ پرداخت", "توضیحات"]
        conn = connect_db()
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT * FROM finances ORDER BY id DESC")
        rows = cur.fetchall()
        conn.close()
        data = [
            [r["case_number"], r["payer_name"], numeric_value(r["amount"]), r["pay_method"], r["pay_date"], r["description"]]
            for r in rows
        ]
        self._export_data(headers, data, "تراکنش‌های مالی", "finances_export")

    def _export_data(self, headers, data, title, default_name):
        if not data:
            show_warning(self, "داده‌ای برای خروجی گرفتن وجود ندارد.")
            return
        if openpyxl is not None:
            path, _ = QFileDialog.getSaveFileName(self, "ذخیره خروجی اکسل", f"{default_name}.xlsx", "Excel Files (*.xlsx)")
            if not path:
                return
            try:
                export_rows_to_xlsx(path, headers, data, title)
                show_info(self, f"خروجی اکسل با موفقیت ذخیره شد:\n{path}")
            except Exception as e:
                show_error(self, f"تهیه خروجی اکسل با خطا مواجه شد:\n{e}")
        else:
            path, _ = QFileDialog.getSaveFileName(self, "ذخیره خروجی CSV (قابل باز شدن در اکسل)", f"{default_name}.csv", "CSV Files (*.csv)")
            if not path:
                return
            try:
                export_rows_to_csv(path, headers, data)
                show_info(self, f"خروجی CSV با موفقیت ذخیره شد:\n{path}\n\n(برای فعال شدن خروجی مستقیم xlsx، کتابخانه openpyxl را نصب کنید)")
            except Exception as e:
                show_error(self, f"تهیه خروجی با خطا مواجه شد:\n{e}")

    # ---------------- HTML Print (Design System) ----------------
    def print_css(self, mode="document"):
        if mode == "receipt":
            page_size = "A5 portrait"
            body_width = "148mm"
        else:
            page_size = "A4 portrait"
            body_width = "210mm"
        accent = get_setting("accent", "#6366F1")
        return f"""
        <style>
            @page {{ size: {page_size}; margin: 10mm; }}
            * {{ box-sizing: border-box; }}
            body {{
                margin: 0; padding: 0; direction: rtl;
                background: #eef1f6;
                font-family: "Vazirmatn", Tahoma, Arial, sans-serif;
                color: #1e293b;
            }}
            .page {{
                position: relative;
                width: {body_width};
                max-width: 100%;
                margin: 18px auto;
                background: #fff;
                border-radius: 18px;
                padding: 0;
                overflow: hidden;
                box-shadow: 0 18px 40px rgba(15,23,42,.15);
            }}
            .receipt {{
                width: 105mm;
                margin: 18px auto;
                border-radius: 16px;
            }}
            .topbar {{
                height: 10px;
                background: linear-gradient(90deg, #4338CA, {accent} 45%, #A5B4FC);
            }}
            .content {{ padding: 22px 26px 26px; position: relative; z-index: 1; }}
            .watermark {{
                position: absolute;
                inset: 0;
                display: flex;
                align-items: center;
                justify-content: center;
                pointer-events: none;
                z-index: 0;
                opacity: .045;
                font-size: 54px;
                font-weight: 900;
                transform: rotate(-28deg);
                white-space: nowrap;
                color: #1e293b;
            }}
            .header {{
                display: flex;
                align-items: center;
                justify-content: space-between;
                border-bottom: 2px solid #1e293b;
                padding-bottom: 12px;
                margin-bottom: 16px;
            }}
            .office h1 {{ font-size: 19px; margin: 0 0 4px; color: #0f172a; }}
            .office .meta {{ color: #64748b; font-size: 11.5px; line-height: 1.7; }}
            .badge {{
                background: #1e293b;
                color: #fff;
                border-radius: 999px;
                padding: 7px 16px;
                font-size: 12px;
                font-weight: bold;
                white-space: nowrap;
            }}
            h2.doc-title {{
                margin: 4px 0 16px;
                text-align: center;
                font-size: 18px;
                color: #0f172a;
                position: relative;
            }}
            h2.doc-title:after {{
                content: "";
                display: block;
                width: 70px;
                height: 3px;
                background: {accent};
                margin: 8px auto 0;
                border-radius: 3px;
            }}
            h3.section-title {{
                font-size: 14.5px;
                color: #312E81;
                border-right: 4px solid {accent};
                padding-right: 10px;
                margin: 20px 0 10px;
            }}
            .grid {{ display: grid; grid-template-columns: repeat(2, 1fr); gap: 9px; }}
            .box {{
                border: 1px solid #dbe3ee;
                border-radius: 12px;
                padding: 9px 12px;
                background: #f8fafc;
                min-height: 42px;
            }}
            .label {{ color: #64748b; font-size: 10.5px; margin-bottom: 4px; }}
            .value {{ font-weight: bold; font-size: 13px; color: #0f172a; }}
            .full {{ grid-column: 1 / -1; }}
            table {{
                width: 100%;
                border-collapse: collapse;
                margin-top: 10px;
                font-size: 12px;
                border-radius: 10px;
                overflow: hidden;
            }}
            th {{
                background: #1e293b;
                color: #fff;
                padding: 9px;
                font-weight: 600;
            }}
            td {{
                padding: 8px;
                border-bottom: 1px solid #e2e8f0;
                text-align: center;
                background: #fff;
            }}
            tr:nth-child(even) td {{ background: #f8fafc; }}
            .summary {{
                margin-top: 14px;
                display: grid;
                grid-template-columns: repeat(3, 1fr);
                gap: 9px;
            }}
            .summary .box {{ text-align: center; }}
            .summary .value {{ font-size: 15px; }}
            .day-block {{
                margin-top: 14px;
                border: 1px solid #dbe3ee;
                border-radius: 12px;
                overflow: hidden;
            }}
            .day-block .day-title {{
                background: #312E81;
                color: #fff;
                padding: 8px 12px;
                font-weight: bold;
                font-size: 13px;
            }}
            .sign {{
                display: flex;
                justify-content: space-between;
                margin-top: 34px;
                color: #334155;
                font-size: 12px;
            }}
            .sign div {{
                border-top: 1px dashed #94a3b8;
                padding-top: 8px;
                width: 45%;
                text-align: center;
            }}
            .footer-note {{
                margin-top: 18px;
                text-align: center;
                font-size: 10.5px;
                color: #94a3b8;
                border-top: 1px solid #e2e8f0;
                padding-top: 10px;
            }}
            .printbar {{
                position: sticky;
                top: 0;
                background: #0f172a;
                padding: 10px;
                text-align: center;
                z-index: 20;
            }}
            .printbar button {{
                border: none;
                background: {accent};
                color: white;
                border-radius: 10px;
                padding: 9px 20px;
                cursor: pointer;
                font-family: inherit;
                font-weight: bold;
                font-size: 13px;
            }}
            .printbar button:hover {{ opacity: .9; }}
            @media print {{
                body {{ background: #fff; }}
                .page, .receipt {{ margin: 0 auto; box-shadow: none; border-radius: 0; }}
                .printbar {{ display: none; }}
            }}
        </style>
        <div class="printbar"><button onclick="window.print()">🖨  چاپ این سند</button></div>
        """

    def html_header(self, doc_title):
        office = html_escape(get_setting("office_name"))
        profile = html_escape(get_setting("profile_name"))
        title = html_escape(get_setting("profile_title"))
        license_no = get_setting("profile_license")
        phone = get_setting("office_phone")
        address = get_setting("office_address")
        meta_parts = [profile, title]
        if license_no:
            meta_parts.append(f"شماره پروانه: {html_escape(license_no)}")
        meta_line1 = " &nbsp;|&nbsp; ".join(p for p in meta_parts if p)
        meta_parts2 = []
        if phone:
            meta_parts2.append(f"تلفن: {html_escape(phone)}")
        if address:
            meta_parts2.append(html_escape(address))
        meta_line2 = " &nbsp;|&nbsp; ".join(meta_parts2)
        watermark = f'<div class="watermark">{office or "محرمانه"}</div>' if office else ""
        return f"""
            {watermark}
            <div class="header">
                <div class="office">
                    <h1>{office or "دفتر وکالت"}</h1>
                    <div class="meta">{meta_line1}</div>
                    {f'<div class="meta">{meta_line2}</div>' if meta_line2 else ""}
                </div>
                <div class="badge">{html_escape(doc_title)}</div>
            </div>
        """

    def print_footer(self):
        return f"""
            <div class="footer-note">
                این سند به‌صورت الکترونیکی و در تاریخ {jalali_today()} از طریق سامانه مدیریت پرونده صادر شده است.
            </div>
        """

    def print_selected_receipt(self):
        fid = self.selected_finance_id()
        if not fid:
            show_error(self, "ابتدا یک تراکنش را انتخاب کنید.")
            return
        conn = connect_db()
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT * FROM finances WHERE id=?", (fid,))
        f = cur.fetchone()
        conn.close()
        if not f:
            show_error(self, "تراکنش پیدا نشد.")
            return
        c = get_case_by_number(f["case_number"])
        html = f"""
        <!doctype html>
        <html lang="fa" dir="rtl">
        <head><meta charset="utf-8"><title>رسید پرداخت</title>{self.print_css("receipt")}</head>
        <body>
            <div class="page receipt">
                <div class="topbar"></div>
                <div class="content">
                    {self.html_header("رسید پرداخت")}
                    <h2 class="doc-title">رسید دریافت وجه</h2>
                    <div class="grid">
                        <div class="box"><div class="label">شماره رسید</div><div class="value">{html_escape(f["id"])}</div></div>
                        <div class="box"><div class="label">تاریخ پرداخت</div><div class="value">{html_escape(f["pay_date"])}</div></div>
                        <div class="box"><div class="label">شماره پرونده</div><div class="value">{html_escape(f["case_number"])}</div></div>
                        <div class="box"><div class="label">نام موکل</div><div class="value">{html_escape(c["client_name"] if c else "-")}</div></div>
                        <div class="box full"><div class="label">پرداخت‌کننده</div><div class="value">{html_escape(f["payer_name"])}</div></div>
                        <div class="box"><div class="label">مبلغ</div><div class="value">{format_toman(f["amount"])}</div></div>
                        <div class="box"><div class="label">روش پرداخت</div><div class="value">{html_escape(f["pay_method"])}</div></div>
                        <div class="box full"><div class="label">بابت / توضیحات</div><div class="value">{html_escape(f["description"]) or "-"}</div></div>
                    </div>
                    <div class="sign">
                        <div>امضای پرداخت‌کننده</div>
                        <div>مهر و امضای دفتر</div>
                    </div>
                    {self.print_footer()}
                </div>
            </div>
        </body>
        </html>
        """
        open_html_in_browser(html)

    def print_case_profile(self):
        cn = self.selected_case_number()
        if not cn:
            show_error(self, "ابتدا یک پرونده را انتخاب کنید.")
            return
        c = get_case_by_number(cn)
        if not c:
            show_error(self, "پرونده پیدا نشد.")
            return
        finances = get_finances_by_case(cn)
        total_paid = sum(numeric_value(f["amount"]) for f in finances)
        fee = numeric_value(c["fee_agreement"])
        debt = max(fee - total_paid, 0)
        fin_rows = ""
        for i, f in enumerate(finances, 1):
            fin_rows += f"""
                <tr>
                    <td>{i}</td><td>{html_escape(f["payer_name"])}</td><td>{format_toman(f["amount"])}</td>
                    <td>{html_escape(f["pay_method"])}</td><td>{html_escape(f["pay_date"])}</td>
                    <td>{html_escape(f["description"])}</td>
                </tr>
            """
        case_events = [e for e in get_events(case_number=cn) if e["event_type"] != "رویداد سیستمی"]
        events_rows = ""
        for e in case_events:
            events_rows += f"""
                <tr>
                    <td>{html_escape(e["event_date"])}</td><td>{html_escape(e["event_time"] or "-")}</td>
                    <td>{html_escape(e["event_type"])}</td><td>{html_escape(e["title"])}</td>
                    <td>{html_escape(e["status"])}</td>
                </tr>
            """
        history = get_case_history(cn)
        history_rows = ""
        for h in history:
            history_rows += f"""
                <tr><td>{html_escape(h["event_date"])}</td><td>{html_escape(h["event"])}</td><td>{html_escape(h["detail"])}</td></tr>
            """
        html = f"""
        <!doctype html>
        <html lang="fa" dir="rtl">
        <head><meta charset="utf-8"><title>شناسنامه پرونده {html_escape(c["case_number"])}</title>{self.print_css("document")}</head>
        <body>
            <div class="page">
                <div class="topbar"></div>
                <div class="content">
                    {self.html_header("شناسنامه پرونده")}
                    <h2 class="doc-title">شناسنامه پرونده شماره {html_escape(c["case_number"])}</h2>
                    <h3 class="section-title">مشخصات پرونده</h3>
                    <div class="grid">
                        <div class="box"><div class="label">شماره پرونده</div><div class="value">{html_escape(c["case_number"])}</div></div>
                        <div class="box"><div class="label">شماره بایگانی</div><div class="value">{html_escape(c["archive"])}</div></div>
                        <div class="box"><div class="label">نوع دعوی</div><div class="value">{html_escape(c["case_type"])}</div></div>
                        <div class="box"><div class="label">وضعیت فعلی</div><div class="value">{html_escape(c["status"])}</div></div>
                        <div class="box full"><div class="label">موضوع پرونده</div><div class="value">{html_escape(c["subject"])}</div></div>
                        <div class="box"><div class="label">طرف مقابل</div><div class="value">{html_escape(c["opponent"])}</div></div>
                        <div class="box"><div class="label">شعبه رسیدگی</div><div class="value">{html_escape(c["branch"])}</div></div>
                        <div class="box full"><div class="label">تاریخ ثبت پرونده</div><div class="value">{html_escape(c["date"])}</div></div>
                        <div class="box full"><div class="label">توضیحات پرونده</div><div class="value">{html_escape(c["description"]) or "-"}</div></div>
                    </div>
                    <h3 class="section-title">مشخصات موکل</h3>
                    <div class="grid">
                        <div class="box"><div class="label">نام موکل</div><div class="value">{html_escape(c["client_name"])}</div></div>
                        <div class="box"><div class="label">کد ملی</div><div class="value">{html_escape(c["national_id"]) or "-"}</div></div>
                        <div class="box"><div class="label">تلفن تماس</div><div class="value">{html_escape(c["phone"]) or "-"}</div></div>
                        <div class="box"><div class="label">پست الکترونیک</div><div class="value">{html_escape(c["email"]) or "-"}</div></div>
                        <div class="box full"><div class="label">نشانی موکل</div><div class="value">{html_escape(c["address"]) or "-"}</div></div>
                    </div>
                    <h3 class="section-title">وضعیت مالی پرونده</h3>
                    <div class="summary">
                        <div class="box"><div class="label">حق‌الوکاله توافقی</div><div class="value">{format_toman(fee)}</div></div>
                        <div class="box"><div class="label">کل پرداختی</div><div class="value">{format_toman(total_paid)}</div></div>
                        <div class="box"><div class="label">مانده حساب</div><div class="value">{format_toman(debt)}</div></div>
                    </div>
                    <h3 class="section-title">ریز واریزی‌های پرونده</h3>
                    <table>
                        <tr><th>ردیف</th><th>پرداخت‌کننده</th><th>مبلغ</th><th>روش</th><th>تاریخ</th><th>توضیحات</th></tr>
                        {fin_rows or '<tr><td colspan="6">واریزی‌ای برای این پرونده ثبت نشده است</td></tr>'}
                    </table>
                    <h3 class="section-title">جلسات و مواعد پرونده</h3>
                    <table>
                        <tr><th>تاریخ</th><th>ساعت</th><th>نوع</th><th>عنوان</th><th>وضعیت</th></tr>
                        {events_rows or '<tr><td colspan="5">رویدادی برای این پرونده ثبت نشده است</td></tr>'}
                    </table>
                    <h3 class="section-title">تاریخچه رویدادهای پرونده</h3>
                    <table>
                        <tr><th>تاریخ</th><th>رویداد</th><th>جزئیات</th></tr>
                        {history_rows or '<tr><td colspan="3">رویدادی ثبت نشده است</td></tr>'}
                    </table>
                    <div class="sign">
                        <div>سند فوق بدون مهر و امضا فاقد اعتبار قانونی است</div>
                        <div>مهر و امضای دفتر</div>
                    </div>
                    {self.print_footer()}
                </div>
            </div>
        </body>
        </html>
        """
        open_html_in_browser(html)

    def print_fin_report(self):
        conn = connect_db()
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("""
            SELECT c.case_number, c.client_name, c.subject, c.fee_agreement,
                   COUNT(f.id) AS payment_count,
                   IFNULL(SUM(CAST(REPLACE(f.amount, ',', '') AS INTEGER)), 0) AS paid
            FROM cases c
            LEFT JOIN finances f ON f.case_number = c.case_number
            GROUP BY c.case_number
            ORDER BY CAST(c.case_number AS INTEGER) ASC
        """)
        rows = cur.fetchall()
        conn.close()
        table_rows = ""
        total_fee = 0
        total_paid = 0
        for i, r in enumerate(rows, 1):
            fee = numeric_value(r["fee_agreement"])
            paid = numeric_value(r["paid"])
            debt = max(fee - paid, 0)
            total_fee += fee
            total_paid += paid
            table_rows += f"""
                <tr>
                    <td>{i}</td><td>{html_escape(r["case_number"])}</td><td>{html_escape(r["client_name"])}</td>
                    <td>{html_escape(r["subject"])}</td><td>{format_toman(fee)}</td><td>{format_toman(paid)}</td>
                    <td>{format_toman(debt)}</td><td>{html_escape(r["payment_count"])} بار</td>
                </tr>
            """
        total_debt = max(total_fee - total_paid, 0)
        rate = int(round((total_paid / total_fee) * 100)) if total_fee > 0 else 0
        html = f"""
        <!doctype html>
        <html lang="fa" dir="rtl">
        <head><meta charset="utf-8"><title>گزارش مالی کل پرونده‌ها</title>{self.print_css("document")}</head>
        <body>
            <div class="page">
                <div class="topbar"></div>
                <div class="content">
                    {self.html_header("گزارش مالی")}
                    <h2 class="doc-title">گزارش مالی کل پرونده‌ها</h2>
                    <div class="summary">
                        <div class="box"><div class="label">جمع حق‌الوکاله</div><div class="value">{format_toman(total_fee)}</div></div>
                        <div class="box"><div class="label">جمع دریافتی</div><div class="value">{format_toman(total_paid)}</div></div>
                        <div class="box"><div class="label">مانده کل ({rate}٪ وصول‌شده)</div><div class="value">{format_toman(total_debt)}</div></div>
                    </div>
                    <table>
                        <tr>
                            <th>ردیف</th><th>شماره پرونده</th><th>موکل</th><th>موضوع</th>
                            <th>حق‌الوکاله</th><th>دریافتی</th><th>مانده</th><th>تعداد واریزی</th>
                        </tr>
                        {table_rows or '<tr><td colspan="8">داده‌ای برای نمایش وجود ندارد</td></tr>'}
                    </table>
                    {self.print_footer()}
                </div>
            </div>
        </body>
        </html>
        """
        open_html_in_browser(html)

    def print_case_index(self):
        conn = connect_db()
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT * FROM cases ORDER BY CAST(case_number AS INTEGER) ASC")
        rows = cur.fetchall()
        conn.close()
        table_rows = ""
        for i, r in enumerate(rows, 1):
            table_rows += f"""
                <tr>
                    <td>{i}</td><td>{html_escape(r["case_number"])}</td><td>{html_escape(r["archive"])}</td>
                    <td>{html_escape(r["case_type"])}</td><td>{html_escape(r["client_name"])}</td>
                    <td>{html_escape(r["subject"])}</td><td>{html_escape(r["branch"])}</td>
                    <td>{html_escape(r["status"])}</td><td>{html_escape(r["date"])}</td>
                </tr>
            """
        html = f"""
        <!doctype html>
        <html lang="fa" dir="rtl">
        <head><meta charset="utf-8"><title>فهرست کامل پرونده‌ها</title>{self.print_css("document")}</head>
        <body>
            <div class="page">
                <div class="topbar"></div>
                <div class="content">
                    {self.html_header("فهرست پرونده‌ها")}
                    <h2 class="doc-title">فهرست کامل پرونده‌های دفتر (تعداد: {len(rows)})</h2>
                    <table>
                        <tr>
                            <th>ردیف</th><th>شماره پرونده</th><th>بایگانی</th><th>نوع</th>
                            <th>موکل</th><th>موضوع</th><th>شعبه</th><th>وضعیت</th><th>تاریخ ثبت</th>
                        </tr>
                        {table_rows or '<tr><td colspan="9">پرونده‌ای ثبت نشده است</td></tr>'}
                    </table>
                    {self.print_footer()}
                </div>
            </div>
        </body>
        </html>
        """
        open_html_in_browser(html)

    def print_weekly_schedule(self, offset_weeks=0):
        week = get_week_range(offset_weeks)
        title_txt = "برنامه هفتگی رویدادها" if offset_weeks == 0 else "برنامه هفته آینده"
        blocks = ""
        for name, date_str in week:
            evs = [e for e in get_events(date_from=date_str, date_to=date_str) if e["event_type"] != "رویداد سیستمی"]
            rows_html = ""
            for e in evs:
                rows_html += f"""
                    <tr>
                        <td>{html_escape(e["event_time"] or "-")}</td>
                        <td>{html_escape(e["title"])}</td>
                        <td>{html_escape(e["event_type"])}</td>
                        <td>{html_escape(e["case_number"] or "-")}</td>
                        <td>{html_escape(e["location"] or "-")}</td>
                        <td>{html_escape(e["status"])}</td>
                    </tr>
                """
            blocks += f"""
                <div class="day-block">
                    <div class="day-title">{name} — {date_str}</div>
                    <table>
                        <tr><th>ساعت</th><th>عنوان</th><th>نوع</th><th>پرونده</th><th>مکان</th><th>وضعیت</th></tr>
                        {rows_html or '<tr><td colspan="6">رویدادی ثبت نشده است</td></tr>'}
                    </table>
                </div>
            """
        html = f"""
        <!doctype html>
        <html lang="fa" dir="rtl">
        <head><meta charset="utf-8"><title>{title_txt}</title>{self.print_css("document")}</head>
        <body>
            <div class="page">
                <div class="topbar"></div>
                <div class="content">
                    {self.html_header("برنامه هفتگی")}
                    <h2 class="doc-title">{title_txt} ({week[0][1]} تا {week[-1][1]})</h2>
                    {blocks}
                    {self.print_footer()}
                </div>
            </div>
        </body>
        </html>
        """
        open_html_in_browser(html)


# ------------------------------------------------------------
# Main
# ------------------------------------------------------------
def main():
    init_db()
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName(APP_ORG)
    app.setLayoutDirection(Qt.RightToLeft)
    # این استایل سراسری، راست‌چین شدن صحیح متن دکمه‌ها را در تمام برنامه
    # تضمین می‌کند (رفع مشکل چسبیدن متن دکمه‌ها به سمت چپ).
    app.setStyle(RTLProxyStyle(app.style()))
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()