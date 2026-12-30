"""SQLite database layer and domain logic for USC Multi-Sheet Live Ticket Dashboard."""

from __future__ import annotations

import json
import os
import re
import sqlite3
import threading
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("DASHBOARD_DB_PATH", os.path.join(BASE_DIR, "data", "dashboard.db"))

_db_lock = threading.RLock()

SOURCE_SHEET_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1d9fHuIveuatOSbgPy1Sd1zdTy-f0iFfRnFalFbsd3l0/edit?gid=583169570#gid=583169570"
)
SOURCE_SHEET_ID = "1d9fHuIveuatOSbgPy1Sd1zdTy-f0iFfRnFalFbsd3l0"
SOURCE_TAB_NAME = "Ticket Pendence"
SOURCE_GID = "583169570"


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def today_str() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def normalize_usc_id(raw: Any) -> str:
    """Normalize IDs like 'USC3300', 'usc-3300 ', 'USC 3300', '3300' -> 'USC-3300'."""
    if raw is None:
        return ""
    s = str(raw).strip().upper()
    if not s:
        return ""
    s = re.sub(r"[\s_]+", "", s)
    m = re.match(r"^(USC|USP)-?(\d+)$", s)
    if m:
        return f"{m.group(1)}-{m.group(2)}"
    if re.match(r"^\d+$", s):
        return f"USC-{s}"
    return s


def normalize_phone(raw: Any) -> str:
    """Extract clean 10-digit Indian phone number if possible."""
    if raw is None:
        return ""
    digits = re.sub(r"\D+", "", str(raw))
    if len(digits) == 12 and digits.startswith("91"):
        digits = digits[2:]
    elif len(digits) == 11 and digits.startswith("0"):
        digits = digits[1:]
    return digits


def parse_remaining_minutes(remaining_text: str, status: str = "") -> Optional[int]:
    if not remaining_text:
        return None
    s = str(remaining_text).strip()
    is_overdue = s.startswith("+") or ("breach" in (status or "").lower())
    d = int(m.group(1)) if (m := re.search(r"(\d+)\s*d", s, re.I)) else 0
    h = int(m.group(1)) if (m := re.search(r"(\d+)\s*h", s, re.I)) else 0
    mn = int(m.group(1)) if (m := re.search(r"(\d+)\s*m", s, re.I)) else 0
    total = d * 1440 + h * 60 + mn
    return -total if is_overdue else total


def detect_priority_baas(
    category: str,
    issue: str,
    source_default: bool = False,
    keywords_csv: str = "",
) -> int:
    """Flag BaaS / COCO / Smart tickets for special urgent closure SMS."""
    if source_default:
        return 1
    hay = f"{category or ''} {issue or ''}".lower()
    raw_kw = keywords_csv or DEFAULT_SETTINGS["baas_keywords"]
    kws = [k.strip().lower() for k in raw_kw.split(",") if k.strip()]
    return 1 if any(kw in hay for kw in kws) else 0


def get_conn() -> sqlite3.Connection:
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH, check_same_thread=False, timeout=15)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA foreign_keys=ON;")
    return conn


def _ensure_column(conn: sqlite3.Connection, table: str, col: str, ddl: str) -> None:
    cols = {r["name"] for r in conn.execute(f"PRAGMA table_info({table})").fetchall()}
    if col not in cols:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {col} {ddl}")


DEFAULT_SETTINGS: Dict[str, str] = {
    "sheet_url": SOURCE_SHEET_URL,
    "sheet_csv_url": "",
    "sheet_tab_name": SOURCE_TAB_NAME,
    "auto_sync_enabled": "1",
    "auto_sync_minutes": "5",
    "reminder_enabled": "1",
    "reminder_interval_minutes": "30",
    "baas_reminder_interval_minutes": "30",
    "baas_special_enabled": "1",
    "baas_keywords": "baas,coco,smart,smart card,battery,charger,no charging,swap",
    "reminder_mode": "grouped",  # 'grouped' or 'per_ticket'
    "only_mapped_uscs": "1",
    "sms_provider": "queue",  # 'queue' | 'webhook' | 'fast2sms' | 'msg91' | 'twilio'
    "quiet_hours_enabled": "0",
    "quiet_start": "22:00",
    "quiet_end": "08:00",
    "browser_sound_alert": "1",
    "auto_report_3hr_enabled": "1",
    "auto_report_6pm_enabled": "1",
    "report_hours": "9,12,15,18,21",
    "admin_report_phone": "",
    "send_admin_report_sms": "0",
    "last_3hr_report_key": "",
    "last_6pm_report_key": "",
    "msg_template_grouped": (
        "Namaste {name} ({usc_id}), aapke paas {count} pending ticket hain "
        "({breached_count} Breached):\n{tickets_list}\n"
        "Kripya jaldi close karein. Reminder har {interval} min mein aayega."
    ),
    "msg_template_single": (
        "Namaste {name} ({usc_id}), Pending Ticket: {slug} | "
        "Driver: {complainant_id} | Type: {category} | Kaam: {issue} | "
        "Zone: {zone} | Status: {status} ({remaining}). "
        "Kripya jaldi close karein."
    ),
    "msg_template_baas": (
        "PRIORITY BaaS/COCO SMART TICKET ALERT!\n"
        "Namaste {name} ({usc_id}), yeh URGENT BaaS/COCO Smart ticket pending hai:\n"
        "{tickets_list}\n"
        "Kripya TURANT action lekar ise CLOSE karein! (Special reminder har {interval} min mein)"
    ),
    "fast2sms_api_key": "",
    "fast2sms_route": "q",
    "msg91_auth_key": "",
    "msg91_template_id": "",
    "msg91_sender_id": "",
    "twilio_account_sid": "",
    "twilio_auth_token": "",
    "twilio_from_number": "",
    "webhook_url": "",
    "webhook_api_key": "",
    "webhook_headers_json": "",
    "last_sync_at": "",
    "last_sync_source": "",
    "last_sync_status": "Initial Snapshot Loaded",
    "last_reminder_run_at": "",
    "next_reminder_run_at": "",
}

DEFAULT_DATA_SOURCES: List[Dict[str, Any]] = [
    {
        "slug": "main",
        "name": "Ticket Pendence (NCR Zones DATA)",
        "sheet_url": SOURCE_SHEET_URL,
        "csv_url": "",
        "tab_name": SOURCE_TAB_NAME,
        "default_priority_baas": 0,
        "auto_sync_enabled": 1,
        "color": "#2563eb",
    },
    {
        "slug": "coco",
        "name": "COCO / BaaS Smart Tickets",
        "sheet_url": "",
        "csv_url": "",
        "tab_name": "COCO Tickets",
        "default_priority_baas": 1,
        "auto_sync_enabled": 1,
        "color": "#d97706",
    },
    {
        "slug": "service",
        "name": "Service Tickets",
        "sheet_url": "",
        "csv_url": "",
        "tab_name": "Service Tickets",
        "default_priority_baas": 0,
        "auto_sync_enabled": 1,
        "color": "#059669",
    },
]

SEED_USCS: List[Tuple[str, str, str, str]] = [
    ("Subhash Nagar", "USC3300", "ANAS", "8920719673"),
    ("Subhash Nagar", "USC-7685", "TISHU", "7070217587"),
    ("Subhash Nagar", "USC-1509", "Mohit Singh", "7982548715"),
    ("Dabri", "USC-4296", "Raja Kumar", "8210356178"),
    ("Dabri", "USC-1568", "Shanni Paswan", "8595223247"),
    ("Dabri", "USC-4509", "Preetesh", "9650965258"),
    ("Nangloi", "USC-7555", "SAURAV", "8810409187"),
    ("Nangloi", "USC-790", "Vishal", "8595791798"),
    ("Dwarka", "USC-3097", "Jyoti", "9122160243"),
    ("Dwarka", "USC-307", "Guddan Kumar", "7782845081"),
    ("Dwarka", "USC-2747", "Satyam", "7070240090"),
    ("Kapashera", "USC-2475", "Vishesh", "9354012576"),
]

SEED_TICKETS: List[Dict[str, Any]] = [
    {"slug": "D261212-4377166", "complainant_id": "D96180", "issue_category": "Deboard", "issue": "Deboarding Assets and Consumables Collection", "zone": "DNG02", "created_at": "2026-12-12 13:49:43", "assignee_employee_id": "USC-1244", "tat_limit": "2026-12-24 13:49:43", "assigned_at": "2026-12-12 13:49:43", "no_of_efforts": 0, "fom": "Ritesh Mahato", "status": "In TAT", "remaining_time": "- 1d 16h 44m"},
    {"slug": "D261212-4377337", "complainant_id": "D178479", "issue_category": "Deboard", "issue": "Deboarding Assets and Consumables Collection", "zone": "NWD04", "created_at": "2026-12-12 14:09:42", "assignee_employee_id": "USC-295", "tat_limit": "2026-12-24 14:09:42", "assigned_at": "2026-12-12 14:09:44", "no_of_efforts": 0, "fom": "Mayank", "status": "In TAT", "remaining_time": "- 1d 17h 4m"},
    {"slug": "D261214-4392293", "complainant_id": "D210041", "issue_category": "Deboard", "issue": "Deboarding Assets and Consumables Collection", "zone": "DNG02", "created_at": "2026-12-14 16:31:16", "assignee_employee_id": "USC-4676", "tat_limit": "2026-12-26 16:31:16", "assigned_at": "2026-12-14 16:31:17", "no_of_efforts": 0, "fom": "Ritesh Mahato", "status": "In TAT", "remaining_time": "- 3d 19h 25m"},
    {"slug": "D261216-4403596", "complainant_id": "D31038", "issue_category": "Deboard", "issue": "Deboarding Assets and Consumables Collection", "zone": "DNG02", "created_at": "2026-12-16 11:06:51", "assignee_employee_id": "USC-1755", "tat_limit": "2026-12-28 11:06:51", "assigned_at": "2026-12-16 11:06:52", "no_of_efforts": 0, "fom": "Ritesh Mahato", "status": "In TAT", "remaining_time": "- 5d 14h 1m"},
    {"slug": "D261216-4404806", "complainant_id": "D46223", "issue_category": "Deboard", "issue": "Deboarding Assets and Consumables Collection", "zone": "NWD04", "created_at": "2026-12-16 13:10:27", "assignee_employee_id": "USC-295", "tat_limit": "2026-12-28 13:18:27", "assigned_at": "2026-12-16 13:18:29", "no_of_efforts": 0, "fom": "Mayank", "status": "In TAT", "remaining_time": "- 5d 16h 12m"},
    {"slug": "D261217-4413715", "complainant_id": "D23726", "issue_category": "Deboard", "issue": "Deboarding Assets and Consumables Collection", "zone": "NWD04", "created_at": "2026-12-17 16:33:15", "assignee_employee_id": "USC-4131", "tat_limit": "2026-12-29 16:33:15", "assigned_at": "2026-12-17 16:33:17", "no_of_efforts": 0, "fom": "Mayank", "status": "In TAT", "remaining_time": "- 6d 19h 27m"},
    {"slug": "D261218-4421738", "complainant_id": "D230368", "issue_category": "BaaS - Battery", "issue": "Battery Not Working", "zone": "NMV02", "created_at": "2026-12-18 17:05:29", "assignee_employee_id": "USC-4469", "tat_limit": "2026-12-19 17:05:29", "assigned_at": "2026-12-18 17:05:46", "no_of_efforts": 1, "fom": "Dilip Singh", "status": "Breached", "remaining_time": "+ 3d 4h 0m"},
    {"slug": "D261219-4429299", "complainant_id": "D230368", "issue_category": "BaaS - Request", "issue": "Smart Card Lost Replacement Requested", "zone": "NMV02", "created_at": "2026-12-19 17:23:45", "assignee_employee_id": "USC-2075", "tat_limit": "2026-12-23 17:23:45", "assigned_at": "2026-12-19 17:23:45", "no_of_efforts": 0, "fom": "Dilip Singh", "status": "In TAT", "remaining_time": "- 0d 20h 18m"},
    {"slug": "D261220-4432355", "complainant_id": "D201833", "issue_category": "BaaS - Charger", "issue": "Charger Stolen", "zone": "NMV02", "created_at": "2026-12-20 09:43:13", "assignee_employee_id": "USC-1926", "tat_limit": "2026-12-24 09:43:13", "assigned_at": "2026-12-20 09:43:14", "no_of_efforts": 0, "fom": "Dilip Singh", "status": "In TAT", "remaining_time": "- 1d 12h 37m"},
    {"slug": "D261220-4437971", "complainant_id": "D38455", "issue_category": "Wire Issue", "issue": "Wire Broken", "zone": "NWD03", "created_at": "2026-12-20 21:50:09", "assignee_employee_id": "USP-1324", "tat_limit": "2026-12-21 21:50:09", "assigned_at": "2026-12-20 21:50:09", "no_of_efforts": 0, "fom": "Sanjay Kumar", "status": "Breached", "remaining_time": "+ 0d 23h 15m"},
    {"slug": "D261220-4438051", "complainant_id": "D340304", "issue_category": "Meter Issue", "issue": "Meter: Wrong Reading", "zone": "DNG01", "created_at": "2026-12-20 22:14:42", "assignee_employee_id": "USC-3097", "tat_limit": "2026-12-21 22:14:42", "assigned_at": "2026-12-20 22:14:43", "no_of_efforts": 1, "fom": "Sanjay Kumar", "status": "Breached", "remaining_time": "+ 0d 22h 50m"},
    {"slug": "D261221-4439870", "complainant_id": "D155622", "issue_category": "BaaS - Charger", "issue": "Out Tenure - Charger Issue", "zone": "DNG01", "created_at": "2026-12-21 10:51:23", "assignee_employee_id": "USC-2475", "tat_limit": "2026-12-22 11:12:01", "assigned_at": "2026-12-21 11:12:01", "no_of_efforts": 1, "fom": "Sanjay Kumar", "status": "Breached", "remaining_time": "+ 0d 9h 53m"},
    {"slug": "D261221-4440570", "complainant_id": "D88210", "issue_category": "ID Card", "issue": "Smart Card Not Working / Damaged : Status of Smart Card", "zone": "DNG02", "created_at": "2026-12-21 11:57:08", "assignee_employee_id": "USC-1755", "tat_limit": "2026-12-24 11:57:08", "assigned_at": "2026-12-21 11:57:08", "no_of_efforts": 0, "fom": "Ritesh Mahato", "status": "In TAT", "remaining_time": "- 1d 14h 51m"},
    {"slug": "D261221-4441039", "complainant_id": "D335394", "issue_category": "Meter Issue", "issue": "Meter: Wrong Reading", "zone": "NWD03", "created_at": "2026-12-21 12:37:22", "assignee_employee_id": "USC-7685", "tat_limit": "2026-12-22 12:37:22", "assigned_at": "2026-12-21 12:37:23", "no_of_efforts": 1, "fom": "Sanjay Kumar", "status": "Breached", "remaining_time": "+ 0d 8h 28m"},
    {"slug": "D261221-4441574", "complainant_id": "D230368", "issue_category": "BaaS - Charger", "issue": "No Charging", "zone": "NMV02", "created_at": "2026-12-21 13:25:30", "assignee_employee_id": "USC-2075", "tat_limit": "2026-12-22 13:25:30", "assigned_at": "2026-12-21 13:25:31", "no_of_efforts": 0, "fom": "Dilip Singh", "status": "Breached", "remaining_time": "+ 0d 7h 40m"},
    {"slug": "D261221-4442807", "complainant_id": "D46284", "issue_category": "Deboard", "issue": "Deboarding Assets and Consumables Collection", "zone": "NWD04", "created_at": "2026-12-21 15:30:35", "assignee_employee_id": "USC-4131", "tat_limit": "2027-01-02 15:30:35", "assigned_at": "2026-12-21 15:30:36", "no_of_efforts": 0, "fom": "Mayank", "status": "In TAT", "remaining_time": "- 10d 10h 24m"},
    {"slug": "D261221-4445263", "complainant_id": "D343205", "issue_category": "Service Hub Issues", "issue": "Service Hub Refused Service", "zone": "FSD02", "created_at": "2026-12-21 20:28:05", "assignee_employee_id": "USP-1242", "tat_limit": "2026-12-23 20:28:05", "assigned_at": "2026-12-21 20:28:05", "no_of_efforts": 0, "fom": "Dilip Singh", "status": "In TAT", "remaining_time": "- 0d 23h 22m"},
    {"slug": "D261221-4445592", "complainant_id": "D23560", "issue_category": "Meter Issue", "issue": "Meter: Wrong Reading", "zone": "NWD03", "created_at": "2026-12-21 21:19:43", "assignee_employee_id": "USC-790", "tat_limit": "2026-12-22 21:19:43", "assigned_at": "2026-12-21 21:19:43", "no_of_efforts": 0, "fom": "Sanjay Kumar", "status": "In TAT", "remaining_time": "- 0d 0h 14m"},
    {"slug": "D261222-4446876", "complainant_id": "D76353", "issue_category": "Meter Issue", "issue": "Meter: Wrong Reading", "zone": "DNG02", "created_at": "2026-12-22 09:24:26", "assignee_employee_id": "USP-249", "tat_limit": "2026-12-23 09:24:26", "assigned_at": "2026-12-22 09:24:27", "no_of_efforts": 0, "fom": "Ritesh Mahato", "status": "In TAT", "remaining_time": "- 0d 12h 18m"},
]


def init_db() -> None:
    with _db_lock:
        conn = get_conn()
        try:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS usc_directory (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    area TEXT DEFAULT '',
                    usc_id TEXT NOT NULL,
                    usc_id_norm TEXT NOT NULL UNIQUE,
                    name TEXT NOT NULL,
                    phone TEXT NOT NULL,
                    sms_enabled INTEGER NOT NULL DEFAULT 1,
                    notes TEXT DEFAULT '',
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS data_sources (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    slug TEXT NOT NULL UNIQUE,
                    name TEXT NOT NULL,
                    sheet_url TEXT DEFAULT '',
                    csv_url TEXT DEFAULT '',
                    tab_name TEXT DEFAULT '',
                    default_priority_baas INTEGER NOT NULL DEFAULT 0,
                    auto_sync_enabled INTEGER NOT NULL DEFAULT 1,
                    color TEXT DEFAULT '#2563eb',
                    last_sync_at TEXT DEFAULT '',
                    last_sync_status TEXT DEFAULT 'Not synced yet',
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS tickets (
                    slug TEXT PRIMARY KEY,
                    complainant_id TEXT DEFAULT '',
                    issue_category TEXT DEFAULT '',
                    issue TEXT DEFAULT '',
                    zone TEXT DEFAULT '',
                    created_at TEXT DEFAULT '',
                    assignee_employee_id TEXT DEFAULT '',
                    usc_id_norm TEXT DEFAULT '',
                    tat_limit TEXT DEFAULT '',
                    assigned_at TEXT DEFAULT '',
                    no_of_efforts INTEGER DEFAULT 0,
                    fom TEXT DEFAULT '',
                    status TEXT DEFAULT '',
                    remaining_time TEXT DEFAULT '',
                    remaining_minutes INTEGER,
                    is_open INTEGER NOT NULL DEFAULT 1,
                    manual_closed INTEGER NOT NULL DEFAULT 0,
                    first_seen_at TEXT NOT NULL,
                    last_seen_at TEXT NOT NULL,
                    closed_at TEXT DEFAULT '',
                    reminder_count INTEGER NOT NULL DEFAULT 0,
                    last_reminded_at TEXT DEFAULT '',
                    source TEXT DEFAULT 'snapshot',
                    source_id TEXT DEFAULT 'main',
                    is_priority_baas INTEGER NOT NULL DEFAULT 0
                );

                CREATE TABLE IF NOT EXISTS reminder_logs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    cycle_id TEXT NOT NULL,
                    usc_id_norm TEXT NOT NULL,
                    usc_name TEXT DEFAULT '',
                    phone TEXT DEFAULT '',
                    ticket_slugs TEXT NOT NULL,
                    ticket_count INTEGER NOT NULL DEFAULT 1,
                    channel TEXT NOT NULL,
                    status TEXT NOT NULL,
                    message TEXT NOT NULL,
                    provider_response TEXT DEFAULT '',
                    is_priority_baas INTEGER NOT NULL DEFAULT 0,
                    created_at TEXT NOT NULL,
                    sent_at TEXT DEFAULT ''
                );

                CREATE TABLE IF NOT EXISTS report_snapshots (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    report_type TEXT NOT NULL,  -- 3HR | 6PM_EOD | MANUAL
                    report_key TEXT DEFAULT '',
                    title TEXT NOT NULL,
                    total_open INTEGER NOT NULL DEFAULT 0,
                    breached_count INTEGER NOT NULL DEFAULT 0,
                    in_tat_count INTEGER NOT NULL DEFAULT 0,
                    closed_today INTEGER NOT NULL DEFAULT 0,
                    new_today INTEGER NOT NULL DEFAULT 0,
                    baas_open INTEGER NOT NULL DEFAULT 0,
                    baas_breached INTEGER NOT NULL DEFAULT 0,
                    service_open INTEGER NOT NULL DEFAULT 0,
                    summary_text TEXT NOT NULL,
                    payload_json TEXT DEFAULT '{}',
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS sync_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    source TEXT NOT NULL,
                    source_id TEXT DEFAULT 'main',
                    total_rows INTEGER NOT NULL DEFAULT 0,
                    new_count INTEGER NOT NULL DEFAULT 0,
                    updated_count INTEGER NOT NULL DEFAULT 0,
                    closed_count INTEGER NOT NULL DEFAULT 0,
                    reopened_count INTEGER NOT NULL DEFAULT 0,
                    status TEXT NOT NULL,
                    message TEXT DEFAULT '',
                    synced_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                );
                """
            )

            # Safe schema migrations for existing DB files
            _ensure_column(conn, "tickets", "source_id", "TEXT DEFAULT 'main'")
            _ensure_column(conn, "tickets", "is_priority_baas", "INTEGER NOT NULL DEFAULT 0")
            _ensure_column(conn, "reminder_logs", "is_priority_baas", "INTEGER NOT NULL DEFAULT 0")
            _ensure_column(conn, "sync_history", "source_id", "TEXT DEFAULT 'main'")

            conn.execute("CREATE INDEX IF NOT EXISTS idx_tickets_usc_norm ON tickets(usc_id_norm);")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_tickets_open ON tickets(is_open);")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_tickets_source ON tickets(source_id);")

            # Seed default settings
            for k, v in DEFAULT_SETTINGS.items():
                conn.execute("INSERT OR IGNORE INTO settings (key, value) VALUES (?, ?)", (k, v))

            # Seed default multi-sheet data sources
            ts = now_str()
            for ds in DEFAULT_DATA_SOURCES:
                conn.execute(
                    """
                    INSERT OR IGNORE INTO data_sources
                    (slug, name, sheet_url, csv_url, tab_name, default_priority_baas, auto_sync_enabled, color, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        ds["slug"], ds["name"], ds["sheet_url"], ds["csv_url"],
                        ds["tab_name"], ds["default_priority_baas"],
                        ds["auto_sync_enabled"], ds["color"], ts,
                    ),
                )

            # Seed USC directory only if empty
            if conn.execute("SELECT COUNT(*) FROM usc_directory").fetchone()[0] == 0:
                for area, usc_id, name, phone in SEED_USCS:
                    norm = normalize_usc_id(usc_id)
                    conn.execute(
                        """
                        INSERT OR IGNORE INTO usc_directory
                        (area, usc_id, usc_id_norm, name, phone, sms_enabled, created_at, updated_at)
                        VALUES (?, ?, ?, ?, ?, 1, ?, ?)
                        """,
                        (area, usc_id, norm, name, normalize_phone(phone), ts, ts),
                    )

            # Seed initial tickets snapshot only if empty
            kw_csv = get_setting(conn, "baas_keywords", DEFAULT_SETTINGS["baas_keywords"])
            if conn.execute("SELECT COUNT(*) FROM tickets").fetchone()[0] == 0:
                for row in SEED_TICKETS:
                    norm = normalize_usc_id(row["assignee_employee_id"])
                    rem_min = parse_remaining_minutes(row["remaining_time"], row["status"])
                    is_baas = detect_priority_baas(row["issue_category"], row["issue"], False, kw_csv)
                    conn.execute(
                        """
                        INSERT INTO tickets (
                            slug, complainant_id, issue_category, issue, zone,
                            created_at, assignee_employee_id, usc_id_norm, tat_limit,
                            assigned_at, no_of_efforts, fom, status, remaining_time,
                            remaining_minutes, is_open, manual_closed, first_seen_at,
                            last_seen_at, source, source_id, is_priority_baas
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, 0, ?, ?, 'screenshot_snapshot', 'main', ?)
                        """,
                        (
                            row["slug"], row["complainant_id"], row["issue_category"], row["issue"],
                            row["zone"], row["created_at"], row["assignee_employee_id"], norm,
                            row["tat_limit"], row["assigned_at"], int(row["no_of_efforts"]),
                            row["fom"], row["status"], row["remaining_time"], rem_min, ts, ts, is_baas,
                        ),
                    )
                conn.execute(
                    """
                    INSERT INTO sync_history (source, source_id, total_rows, new_count, status, message, synced_at)
                    VALUES (?, 'main', ?, ?, 'SUCCESS', ?, ?)
                    """,
                    (
                        "Initial Screenshot Snapshot", len(SEED_TICKETS), len(SEED_TICKETS),
                        "Loaded 19 tickets from Ticket Pendence screenshot. Add Published CSV URLs for Main, COCO/BaaS, and Service sheets for live auto-sync.",
                        ts,
                    ),
                )
                conn.execute("UPDATE settings SET value=? WHERE key='last_sync_at'", (ts,))
                conn.execute("UPDATE settings SET value=? WHERE key='last_sync_source'", ("Initial Snapshot (Screenshot)",))
                conn.execute("UPDATE data_sources SET last_sync_at=?, last_sync_status='Initial Snapshot (19 tickets)' WHERE slug='main'", (ts,))
            else:
                # Re-tag existing tickets for BaaS/COCO keywords during migration
                existing = conn.execute("SELECT slug, issue_category, issue, source_id FROM tickets").fetchall()
                src_defaults = {
                    r["slug"]: bool(r["default_priority_baas"])
                    for r in conn.execute("SELECT slug, default_priority_baas FROM data_sources").fetchall()
                }
                for r in existing:
                    is_baas = detect_priority_baas(
                        r["issue_category"], r["issue"], src_defaults.get(r["source_id"], False), kw_csv
                    )
                    conn.execute("UPDATE tickets SET is_priority_baas=? WHERE slug=?", (is_baas, r["slug"]))

            # Set next reminder time if blank
            row = conn.execute("SELECT value FROM settings WHERE key='next_reminder_run_at'").fetchone()
            if not row or not row["value"]:
                interval = int(get_setting(conn, "reminder_interval_minutes", "30") or 30)
                nxt = (datetime.now() + timedelta(minutes=interval)).strftime("%Y-%m-%d %H:%M:%S")
                conn.execute("UPDATE settings SET value=? WHERE key='next_reminder_run_at'", (nxt,))

            conn.commit()
        finally:
            conn.close()


def get_setting(conn: sqlite3.Connection, key: str, default: str = "") -> str:
    row = conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
    return row["value"] if row else default


def get_all_settings(mask_secrets: bool = False) -> Dict[str, str]:
    with _db_lock:
        conn = get_conn()
        try:
            out = {r["key"]: r["value"] for r in conn.execute("SELECT key, value FROM settings").fetchall()}
            if mask_secrets:
                for sk in ("fast2sms_api_key", "msg91_auth_key", "twilio_auth_token", "webhook_api_key"):
                    if out.get(sk):
                        out[f"{sk}_set"] = "1"
                        out[sk] = "••••••••" + out[sk][-4:] if len(out[sk]) > 4 else "••••"
                    else:
                        out[f"{sk}_set"] = "0"
            return out
        finally:
            conn.close()


def update_settings(updates: Dict[str, Any]) -> Dict[str, str]:
    with _db_lock:
        conn = get_conn()
        try:
            for k, v in updates.items():
                if k.endswith("_set"):
                    continue
                val = str(v) if v is not None else ""
                if val.startswith("••••"):
                    continue
                conn.execute(
                    "INSERT INTO settings (key, value) VALUES (?, ?) "
                    "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    (k, val),
                )
            # If baas_keywords changed, re-tag existing tickets
            if "baas_keywords" in updates:
                kw_csv = str(updates["baas_keywords"] or "")
                src_defaults = {
                    r["slug"]: bool(r["default_priority_baas"])
                    for r in conn.execute("SELECT slug, default_priority_baas FROM data_sources").fetchall()
                }
                for r in conn.execute("SELECT slug, issue_category, issue, source_id FROM tickets").fetchall():
                    flag = detect_priority_baas(
                        r["issue_category"], r["issue"], src_defaults.get(r["source_id"], False), kw_csv
                    )
                    conn.execute("UPDATE tickets SET is_priority_baas=? WHERE slug=?", (flag, r["slug"]))
            conn.commit()
        finally:
            conn.close()
    return get_all_settings(mask_secrets=True)


# ---------------------- Data Sources (Multi-Sheet) ----------------------


def list_data_sources() -> List[Dict[str, Any]]:
    with _db_lock:
        conn = get_conn()
        try:
            rows = conn.execute(
                """
                SELECT d.*,
                    COUNT(t.slug) AS total_tickets,
                    SUM(CASE WHEN t.is_open = 1 THEN 1 ELSE 0 END) AS open_tickets,
                    SUM(CASE WHEN t.is_open = 1 AND LOWER(t.status) LIKE '%breach%' THEN 1 ELSE 0 END) AS breached_tickets
                FROM data_sources d
                LEFT JOIN tickets t ON t.source_id = d.slug
                GROUP BY d.id
                ORDER BY d.id ASC
                """
            ).fetchall()
            return [dict(r) for r in rows]
        finally:
            conn.close()


def get_data_source(source_slug: str) -> Optional[Dict[str, Any]]:
    with _db_lock:
        conn = get_conn()
        try:
            row = conn.execute("SELECT * FROM data_sources WHERE slug=?", (source_slug,)).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


def upsert_data_source(data: Dict[str, Any], source_pk: Optional[int] = None) -> Dict[str, Any]:
    raw_slug = str(data.get("slug", "")).strip().lower()
    slug = re.sub(r"[^a-z0-9_-]", "", raw_slug)
    name = str(data.get("name", "")).strip()
    sheet_url = str(data.get("sheet_url", "")).strip()
    csv_url = str(data.get("csv_url", "")).strip()
    tab_name = str(data.get("tab_name", "")).strip()
    default_baas = 1 if str(data.get("default_priority_baas", "0")).lower() in ("1", "true", "yes", "on") else 0
    auto_sync = 1 if str(data.get("auto_sync_enabled", "1")).lower() in ("1", "true", "yes", "on") else 0
    color = str(data.get("color", "#2563eb")).strip() or "#2563eb"

    if not name:
        raise ValueError("Sheet name is required.")
    if not slug:
        slug = re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_") or f"sheet_{int(datetime.now().timestamp())}"

    ts = now_str()
    with _db_lock:
        conn = get_conn()
        try:
            if source_pk is not None:
                conn.execute(
                    """
                    UPDATE data_sources
                    SET name=?, sheet_url=?, csv_url=?, tab_name=?,
                        default_priority_baas=?, auto_sync_enabled=?, color=?
                    WHERE id=?
                    """,
                    (name, sheet_url, csv_url, tab_name, default_baas, auto_sync, color, source_pk),
                )
                row = conn.execute("SELECT * FROM data_sources WHERE id=?", (source_pk,)).fetchone()
            else:
                conn.execute(
                    """
                    INSERT INTO data_sources
                    (slug, name, sheet_url, csv_url, tab_name, default_priority_baas, auto_sync_enabled, color, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(slug) DO UPDATE SET
                        name=excluded.name,
                        sheet_url=excluded.sheet_url,
                        csv_url=excluded.csv_url,
                        tab_name=excluded.tab_name,
                        default_priority_baas=excluded.default_priority_baas,
                        auto_sync_enabled=excluded.auto_sync_enabled,
                        color=excluded.color
                    """,
                    (slug, name, sheet_url, csv_url, tab_name, default_baas, auto_sync, color, ts),
                )
                row = conn.execute("SELECT * FROM data_sources WHERE slug=?", (slug,)).fetchone()
            conn.commit()
            return dict(row) if row else {}
        finally:
            conn.close()


def delete_data_source(source_pk: int) -> bool:
    with _db_lock:
        conn = get_conn()
        try:
            row = conn.execute("SELECT slug FROM data_sources WHERE id=?", (source_pk,)).fetchone()
            if not row or row["slug"] in ("main", "coco", "service"):
                raise ValueError("Default streams (Main, COCO/BaaS, Service) cannot be deleted — only edited.")
            conn.execute("DELETE FROM data_sources WHERE id=?", (source_pk,))
            conn.commit()
            return True
        finally:
            conn.close()


# ---------------------- USC Directory ----------------------


def list_uscs() -> List[Dict[str, Any]]:
    with _db_lock:
        conn = get_conn()
        try:
            rows = conn.execute(
                """
                SELECT u.*,
                    COUNT(t.slug) AS total_tickets,
                    SUM(CASE WHEN t.is_open = 1 THEN 1 ELSE 0 END) AS open_tickets,
                    SUM(CASE WHEN t.is_open = 1 AND LOWER(t.status) LIKE '%breach%' THEN 1 ELSE 0 END) AS breached_tickets,
                    SUM(CASE WHEN t.is_open = 0 THEN 1 ELSE 0 END) AS closed_tickets
                FROM usc_directory u
                LEFT JOIN tickets t ON t.usc_id_norm = u.usc_id_norm
                GROUP BY u.id
                ORDER BY open_tickets DESC, u.area ASC, u.name ASC
                """
            ).fetchall()
            return [dict(r) for r in rows]
        finally:
            conn.close()


def upsert_usc(data: Dict[str, Any], usc_pk: Optional[int] = None) -> Dict[str, Any]:
    area = str(data.get("area", "")).strip()
    usc_id = str(data.get("usc_id", "")).strip().upper()
    norm = normalize_usc_id(usc_id)
    name = str(data.get("name", "")).strip()
    phone = normalize_phone(data.get("phone", ""))
    sms_enabled = 1 if str(data.get("sms_enabled", "1")).lower() in ("1", "true", "yes", "on") else 0
    notes = str(data.get("notes", "")).strip()

    if not norm:
        raise ValueError("USC-ID is required (e.g., USC-3300).")
    if not name:
        raise ValueError("USC Name is required.")
    if len(phone) < 10:
        raise ValueError("Valid 10-digit Contact Number is required.")

    ts = now_str()
    with _db_lock:
        conn = get_conn()
        try:
            if usc_pk is not None:
                conn.execute(
                    """
                    UPDATE usc_directory
                    SET area=?, usc_id=?, usc_id_norm=?, name=?, phone=?, sms_enabled=?, notes=?, updated_at=?
                    WHERE id=?
                    """,
                    (area, usc_id, norm, name, phone, sms_enabled, notes, ts, usc_pk),
                )
                row = conn.execute("SELECT * FROM usc_directory WHERE id=?", (usc_pk,)).fetchone()
            else:
                conn.execute(
                    """
                    INSERT INTO usc_directory (area, usc_id, usc_id_norm, name, phone, sms_enabled, notes, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(usc_id_norm) DO UPDATE SET
                        area=excluded.area,
                        usc_id=excluded.usc_id,
                        name=excluded.name,
                        phone=excluded.phone,
                        sms_enabled=excluded.sms_enabled,
                        notes=excluded.notes,
                        updated_at=excluded.updated_at
                    """,
                    (area, usc_id, norm, name, phone, sms_enabled, notes, ts, ts),
                )
                row = conn.execute("SELECT * FROM usc_directory WHERE usc_id_norm=?", (norm,)).fetchone()
            conn.commit()
            return dict(row) if row else {}
        finally:
            conn.close()


def delete_usc(usc_pk: int) -> bool:
    with _db_lock:
        conn = get_conn()
        try:
            cur = conn.execute("DELETE FROM usc_directory WHERE id=?", (usc_pk,))
            conn.commit()
            return cur.rowcount > 0
        finally:
            conn.close()


# ---------------------- Sync Engine (Per-Source Safe) ----------------------


def sync_tickets_rows(
    rows: List[Dict[str, Any]],
    source_label: str,
    mark_missing_closed: bool = True,
    source_id: str = "main",
) -> Dict[str, Any]:
    """
    Reconcile incoming pending rows for a specific source_id.
    Auto-close ONLY closes open tickets belonging to THIS source_id so syncing
    'coco' never closes tickets from 'main' or 'service'!
    """
    ts = now_str()
    seen_slugs = set()
    new_count = 0
    updated_count = 0
    reopened_count = 0
    closed_count = 0

    with _db_lock:
        conn = get_conn()
        try:
            ds_row = conn.execute(
                "SELECT default_priority_baas FROM data_sources WHERE slug=?", (source_id,)
            ).fetchone()
            source_default_baas = bool(ds_row["default_priority_baas"]) if ds_row else (source_id == "coco")
            kw_csv = get_setting(conn, "baas_keywords", DEFAULT_SETTINGS["baas_keywords"])

            existing_rows = {
                r["slug"]: dict(r) for r in conn.execute("SELECT * FROM tickets").fetchall()
            }

            for row in rows:
                slug = str(row.get("slug", "")).strip()
                if not slug:
                    continue
                seen_slugs.add(slug)

                emp_id = str(row.get("assignee_employee_id", "")).strip()
                norm = normalize_usc_id(emp_id)
                efforts_raw = str(row.get("no_of_efforts", "0")).strip()
                try:
                    efforts = int(float(efforts_raw)) if efforts_raw else 0
                except ValueError:
                    efforts = 0
                cat = str(row.get("issue_category", "")).strip()
                issue = str(row.get("issue", "")).strip()
                status = str(row.get("status", "In TAT")).strip() or "In TAT"
                rem = str(row.get("remaining_time", "")).strip()
                rem_min = parse_remaining_minutes(rem, status)
                is_baas = detect_priority_baas(cat, issue, source_default_baas, kw_csv)

                if slug not in existing_rows:
                    new_count += 1
                    conn.execute(
                        """
                        INSERT INTO tickets (
                            slug, complainant_id, issue_category, issue, zone,
                            created_at, assignee_employee_id, usc_id_norm, tat_limit,
                            assigned_at, no_of_efforts, fom, status, remaining_time,
                            remaining_minutes, is_open, manual_closed, first_seen_at,
                            last_seen_at, source, source_id, is_priority_baas
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, 0, ?, ?, ?, ?, ?)
                        """,
                        (
                            slug,
                            str(row.get("complainant_id", "")).strip(),
                            cat, issue,
                            str(row.get("zone", "")).strip(),
                            str(row.get("created_at", "")).strip(),
                            emp_id, norm,
                            str(row.get("tat_limit", "")).strip(),
                            str(row.get("assigned_at", "")).strip(),
                            efforts,
                            str(row.get("fom", "")).strip(),
                            status, rem, rem_min, ts, ts, source_label, source_id, is_baas,
                        ),
                    )
                else:
                    ex = existing_rows[slug]
                    was_closed = ex["is_open"] == 0
                    new_open = 0 if ex["manual_closed"] == 1 else 1
                    if was_closed and new_open == 1:
                        reopened_count += 1
                    updated_count += 1
                    merged_baas = 1 if (is_baas or ex.get("is_priority_baas") == 1) else 0
                    conn.execute(
                        """
                        UPDATE tickets SET
                            complainant_id=?, issue_category=?, issue=?, zone=?,
                            created_at=?, assignee_employee_id=?, usc_id_norm=?,
                            tat_limit=?, assigned_at=?, no_of_efforts=?, fom=?,
                            status=?, remaining_time=?, remaining_minutes=?,
                            is_open=?, last_seen_at=?, closed_at=?, source=?,
                            source_id=?, is_priority_baas=?
                        WHERE slug=?
                        """,
                        (
                            str(row.get("complainant_id", "")).strip() or ex["complainant_id"],
                            cat or ex["issue_category"],
                            issue or ex["issue"],
                            str(row.get("zone", "")).strip() or ex["zone"],
                            str(row.get("created_at", "")).strip() or ex["created_at"],
                            emp_id or ex["assignee_employee_id"],
                            norm or ex["usc_id_norm"],
                            str(row.get("tat_limit", "")).strip() or ex["tat_limit"],
                            str(row.get("assigned_at", "")).strip() or ex["assigned_at"],
                            efforts,
                            str(row.get("fom", "")).strip() or ex["fom"],
                            status, rem, rem_min, new_open, ts,
                            "" if new_open == 1 else ex["closed_at"],
                            source_label, source_id, merged_baas, slug,
                        ),
                    )

            if mark_missing_closed and seen_slugs:
                for slug, ex in existing_rows.items():
                    if ex.get("source_id", "main") == source_id and ex["is_open"] == 1 and slug not in seen_slugs:
                        closed_count += 1
                        conn.execute("UPDATE tickets SET is_open=0, closed_at=? WHERE slug=?", (ts, slug))

            msg = (
                f"[{source_id.upper()}] Synced {len(seen_slugs)} tickets: "
                f"{new_count} new, {updated_count} updated, "
                f"{closed_count} auto-closed, {reopened_count} reopened."
            )
            conn.execute(
                """
                INSERT INTO sync_history (source, source_id, total_rows, new_count, updated_count, closed_count, reopened_count, status, message, synced_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, 'SUCCESS', ?, ?)
                """,
                (source_label, source_id, len(seen_slugs), new_count, updated_count, closed_count, reopened_count, msg, ts),
            )
            conn.execute(
                "UPDATE data_sources SET last_sync_at=?, last_sync_status=? WHERE slug=?",
                (ts, msg, source_id),
            )
            conn.execute("UPDATE settings SET value=? WHERE key='last_sync_at'", (ts,))
            conn.execute("UPDATE settings SET value=? WHERE key='last_sync_source'", (f"{source_label} ({source_id})",))
            conn.execute("UPDATE settings SET value=? WHERE key='last_sync_status'", (msg,))
            conn.commit()
            return {
                "ok": True,
                "source_id": source_id,
                "total_rows": len(seen_slugs),
                "new_count": new_count,
                "updated_count": updated_count,
                "closed_count": closed_count,
                "reopened_count": reopened_count,
                "message": msg,
                "synced_at": ts,
            }
        finally:
            conn.close()


def log_sync_error(source_label: str, error_msg: str, source_id: str = "main") -> None:
    ts = now_str()
    with _db_lock:
        conn = get_conn()
        try:
            conn.execute(
                """
                INSERT INTO sync_history (source, source_id, total_rows, status, message, synced_at)
                VALUES (?, ?, 0, 'FAILED', ?, ?)
                """,
                (source_label, source_id, error_msg[:500], ts),
            )
            conn.execute(
                "UPDATE data_sources SET last_sync_status=? WHERE slug=?",
                (f"Error: {error_msg[:180]}", source_id),
            )
            conn.execute(
                "UPDATE settings SET value=? WHERE key='last_sync_status'",
                (f"Error ({source_id}): {error_msg[:160]}",),
            )
            conn.commit()
        finally:
            conn.close()


def set_ticket_closed(slug: str, closed: bool) -> bool:
    ts = now_str()
    with _db_lock:
        conn = get_conn()
        try:
            if closed:
                cur = conn.execute(
                    "UPDATE tickets SET is_open=0, manual_closed=1, closed_at=? WHERE slug=?",
                    (ts, slug),
                )
            else:
                cur = conn.execute(
                    "UPDATE tickets SET is_open=1, manual_closed=0, closed_at='' WHERE slug=?",
                    (slug,),
                )
            conn.commit()
            return cur.rowcount > 0
        finally:
            conn.close()


# ---------------------- 3-Hour & 6:00 PM EOD Work Monitor ----------------------


def generate_work_report(report_type: str = "MANUAL", report_key: str = "") -> Dict[str, Any]:
    """
    Create a timestamped overall work progress report snapshot (for 3-hr monitor,
    6:00 PM EOD closing report, or manual trigger) and persist in report_snapshots.
    """
    now = datetime.now()
    ts = now.strftime("%Y-%m-%d %H:%M:%S")
    today = now.strftime("%Y-%m-%d")

    if report_type == "6PM_EOD":
        title = f"6:00 PM Daily Closing Report ({today})"
    elif report_type == "3HR":
        title = f"3-Hour Work Monitor ({now.strftime('%d %b %I:%M %p')})"
    else:
        title = f"Instant Overall Work Report ({now.strftime('%d %b %I:%M %p')})"

    with _db_lock:
        conn = get_conn()
        try:
            rows = [
                dict(r)
                for r in conn.execute(
                    """
                    SELECT t.*, u.name AS usc_name, u.phone AS usc_phone, u.area AS usc_area
                    FROM tickets t
                    LEFT JOIN usc_directory u ON u.usc_id_norm = t.usc_id_norm
                    """
                ).fetchall()
            ]
            sources = [dict(r) for r in conn.execute("SELECT slug, name FROM data_sources ORDER BY id").fetchall()]

            open_rows = [r for r in rows if r["is_open"] == 1]
            breached_rows = [r for r in open_rows if "breach" in (r["status"] or "").lower()]
            intat_rows = [r for r in open_rows if "breach" not in (r["status"] or "").lower()]
            closed_today = [r for r in rows if r["is_open"] == 0 and (r["closed_at"] or "").startswith(today)]
            new_today = [r for r in rows if (r["first_seen_at"] or "").startswith(today)]
            baas_open = [r for r in open_rows if r.get("is_priority_baas") == 1]
            baas_breached = [r for r in breached_rows if r.get("is_priority_baas") == 1]
            service_open = [r for r in open_rows if r.get("source_id") == "service"]

            by_source: Dict[str, Dict[str, int]] = {}
            for s in sources:
                sl = s["slug"]
                s_open = [r for r in open_rows if (r.get("source_id") or "main") == sl]
                s_br = [r for r in s_open if "breach" in (r["status"] or "").lower()]
                s_cl = [r for r in closed_today if (r.get("source_id") or "main") == sl]
                by_source[s["name"]] = {"open": len(s_open), "breached": len(s_br), "closed_today": len(s_cl)}

            by_cat: Dict[str, int] = {}
            by_usc: Dict[str, Dict[str, Any]] = {}
            for r in open_rows:
                cat = r["issue_category"] or "Other"
                by_cat[cat] = by_cat.get(cat, 0) + 1
                uk = r["usc_id_norm"] or "UNASSIGNED"
                uname = r["usc_name"] or r["assignee_employee_id"] or uk
                by_usc.setdefault(uk, {"name": uname, "usc_id": uk, "open": 0, "breached": 0, "baas": 0})
                by_usc[uk]["open"] += 1
                if "breach" in (r["status"] or "").lower():
                    by_usc[uk]["breached"] += 1
                if r.get("is_priority_baas") == 1:
                    by_usc[uk]["baas"] += 1

            top_cats = sorted(by_cat.items(), key=lambda x: -x[1])[:6]
            top_uscs = sorted(by_usc.values(), key=lambda x: (-x["breached"], -x["open"]))[:8]

            header_emoji = "🕕" if report_type == "6PM_EOD" else "📊"
            lines = [
                f"{header_emoji} {title}",
                f"• Total Open Pending: {len(open_rows)}",
                f"• Breached (Urgent): {len(breached_rows)} | In TAT: {len(intat_rows)}",
                f"• Closed Today: {len(closed_today)} | Added Today: {len(new_today)}",
                f"• ⚡ BaaS/COCO Smart Open: {len(baas_open)} ({len(baas_breached)} Breached)",
                f"• 🛠 Service Sheet Open: {len(service_open)}",
                "",
                "Sheet-wise Summary:",
            ]
            for sname, st in by_source.items():
                if st["open"] or st["closed_today"]:
                    lines.append(f"  - {sname}: {st['open']} open ({st['breached']}B) | {st['closed_today']} closed today")
            if top_cats:
                lines.append("")
                lines.append("Top Ticket Types:")
                for k, v in top_cats:
                    lines.append(f"  - {k}: {v}")
            if top_uscs:
                lines.append("")
                lines.append("Top Pending USCs:")
                for u in top_uscs:
                    b_tag = f" | ⚡{u['baas']} BaaS" if u["baas"] else ""
                    lines.append(f"  - {u['name']} ({u['usc_id']}): {u['open']} open ({u['breached']}B){b_tag}")

            summary_text = "\n".join(lines)
            payload = {
                "by_source": by_source,
                "top_categories": top_cats,
                "top_uscs": top_uscs,
            }

            cur = conn.execute(
                """
                INSERT INTO report_snapshots (
                    report_type, report_key, title, total_open, breached_count,
                    in_tat_count, closed_today, new_today, baas_open, baas_breached,
                    service_open, summary_text, payload_json, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    report_type, report_key, title, len(open_rows), len(breached_rows),
                    len(intat_rows), len(closed_today), len(new_today), len(baas_open),
                    len(baas_breached), len(service_open), summary_text,
                    json.dumps(payload, ensure_ascii=False), ts,
                ),
            )
            if report_type == "3HR" and report_key:
                conn.execute("UPDATE settings SET value=? WHERE key='last_3hr_report_key'", (report_key,))
            if report_type == "6PM_EOD" and report_key:
                conn.execute("UPDATE settings SET value=? WHERE key='last_6pm_report_key'", (report_key,))
            conn.commit()
            row = conn.execute("SELECT * FROM report_snapshots WHERE id=?", (cur.lastrowid,)).fetchone()
            return dict(row) if row else {}
        finally:
            conn.close()


# ---------------------- Main Dashboard Payload ----------------------


def get_dashboard_data() -> Dict[str, Any]:
    with _db_lock:
        conn = get_conn()
        try:
            ticket_rows = conn.execute(
                """
                SELECT t.*,
                    u.id AS usc_pk,
                    u.name AS usc_name,
                    u.area AS usc_area,
                    u.phone AS usc_phone,
                    u.sms_enabled AS usc_sms_enabled,
                    d.name AS source_name,
                    d.color AS source_color
                FROM tickets t
                LEFT JOIN usc_directory u ON u.usc_id_norm = t.usc_id_norm
                LEFT JOIN data_sources d ON d.slug = COALESCE(t.source_id, 'main')
                ORDER BY t.is_open DESC,
                    t.is_priority_baas DESC,
                    CASE WHEN LOWER(t.status) LIKE '%breach%' THEN 0 ELSE 1 END,
                    COALESCE(t.remaining_minutes, 999999) ASC,
                    t.created_at ASC
                """
            ).fetchall()
            tickets = [dict(r) for r in ticket_rows]

            usc_rows = [
                dict(r)
                for r in conn.execute("SELECT * FROM usc_directory ORDER BY area ASC, name ASC").fetchall()
            ]
            usc_map = {u["usc_id_norm"]: u for u in usc_rows}

            analytics_map: Dict[str, Dict[str, Any]] = {}
            for u in usc_rows:
                analytics_map[u["usc_id_norm"]] = {
                    "usc_pk": u["id"],
                    "usc_id": u["usc_id"],
                    "usc_id_norm": u["usc_id_norm"],
                    "name": u["name"],
                    "area": u["area"],
                    "phone": u["phone"],
                    "sms_enabled": bool(u["sms_enabled"]),
                    "is_mapped": True,
                    "total_assigned": 0,
                    "open_count": 0,
                    "breached_count": 0,
                    "in_tat_count": 0,
                    "closed_count": 0,
                    "baas_open": 0,
                    "total_efforts": 0,
                    "total_reminders": 0,
                    "last_reminded_at": "",
                    "categories": {},
                    "work_items": {},
                    "zones": {},
                    "sources": {},
                    "tickets": [],
                }

            unmapped_ids: Dict[str, Dict[str, Any]] = {}
            category_totals: Dict[str, Dict[str, int]] = {}
            zone_totals: Dict[str, Dict[str, int]] = {}
            fom_totals: Dict[str, Dict[str, int]] = {}
            work_totals: Dict[str, int] = {}

            open_total = breached_total = in_tat_total = closed_total = mapped_open = 0
            baas_open_total = baas_breached_total = 0

            for t in tickets:
                norm = t["usc_id_norm"] or normalize_usc_id(t["assignee_employee_id"]) or "UNASSIGNED"
                is_open = t["is_open"] == 1
                is_breached = "breach" in (t["status"] or "").lower()
                is_baas = t.get("is_priority_baas") == 1
                cat = t["issue_category"] or "Uncategorized"
                work = t["issue"] or "No description"
                zone = t["zone"] or "Unknown"
                fom = t["fom"] or "Unassigned"
                src = t.get("source_id") or "main"

                if is_open:
                    open_total += 1
                    if is_breached:
                        breached_total += 1
                    else:
                        in_tat_total += 1
                    if norm in usc_map:
                        mapped_open += 1
                    if is_baas:
                        baas_open_total += 1
                        if is_breached:
                            baas_breached_total += 1
                else:
                    closed_total += 1

                category_totals.setdefault(cat, {"open": 0, "breached": 0, "closed": 0, "total": 0})
                category_totals[cat]["total"] += 1
                if is_open:
                    category_totals[cat]["open"] += 1
                    if is_breached:
                        category_totals[cat]["breached"] += 1
                else:
                    category_totals[cat]["closed"] += 1

                zone_totals.setdefault(zone, {"open": 0, "breached": 0, "closed": 0, "total": 0})
                zone_totals[zone]["total"] += 1
                if is_open:
                    zone_totals[zone]["open"] += 1
                    if is_breached:
                        zone_totals[zone]["breached"] += 1
                else:
                    zone_totals[zone]["closed"] += 1

                fom_totals.setdefault(fom, {"open": 0, "breached": 0, "closed": 0, "total": 0})
                fom_totals[fom]["total"] += 1
                if is_open:
                    fom_totals[fom]["open"] += 1
                    if is_breached:
                        fom_totals[fom]["breached"] += 1
                else:
                    fom_totals[fom]["closed"] += 1

                work_totals[work] = work_totals.get(work, 0) + 1

                if norm not in analytics_map:
                    analytics_map[norm] = {
                        "usc_pk": None,
                        "usc_id": t["assignee_employee_id"] or norm,
                        "usc_id_norm": norm,
                        "name": "Not Saved (Add Number)",
                        "area": zone,
                        "phone": "",
                        "sms_enabled": False,
                        "is_mapped": False,
                        "total_assigned": 0,
                        "open_count": 0,
                        "breached_count": 0,
                        "in_tat_count": 0,
                        "closed_count": 0,
                        "baas_open": 0,
                        "total_efforts": 0,
                        "total_reminders": 0,
                        "last_reminded_at": "",
                        "categories": {},
                        "work_items": {},
                        "zones": {},
                        "sources": {},
                        "tickets": [],
                    }
                bucket = analytics_map[norm]
                bucket["total_assigned"] += 1
                if is_open:
                    bucket["open_count"] += 1
                    if is_breached:
                        bucket["breached_count"] += 1
                    else:
                        bucket["in_tat_count"] += 1
                    if is_baas:
                        bucket["baas_open"] += 1
                else:
                    bucket["closed_count"] += 1
                bucket["total_efforts"] += int(t["no_of_efforts"] or 0)
                bucket["total_reminders"] += int(t["reminder_count"] or 0)
                if t["last_reminded_at"] and t["last_reminded_at"] > bucket["last_reminded_at"]:
                    bucket["last_reminded_at"] = t["last_reminded_at"]
                bucket["categories"][cat] = bucket["categories"].get(cat, 0) + 1
                bucket["work_items"][work] = bucket["work_items"].get(work, 0) + 1
                bucket["zones"][zone] = bucket["zones"].get(zone, 0) + 1
                bucket["sources"][src] = bucket["sources"].get(src, 0) + 1
                bucket["tickets"].append({
                    "slug": t["slug"],
                    "complainant_id": t["complainant_id"],
                    "issue_category": cat,
                    "issue": work,
                    "zone": zone,
                    "fom": fom,
                    "source_id": src,
                    "is_priority_baas": is_baas,
                    "status": t["status"],
                    "remaining_time": t["remaining_time"],
                    "remaining_minutes": t["remaining_minutes"],
                    "is_open": is_open,
                    "no_of_efforts": t["no_of_efforts"],
                    "created_at": t["created_at"],
                    "assigned_at": t["assigned_at"],
                    "tat_limit": t["tat_limit"],
                    "closed_at": t["closed_at"],
                    "reminder_count": t["reminder_count"],
                    "last_reminded_at": t["last_reminded_at"],
                })

                if norm not in usc_map and is_open:
                    unmapped_ids.setdefault(norm, {
                        "usc_id": t["assignee_employee_id"] or norm,
                        "usc_id_norm": norm,
                        "zone": zone,
                        "fom": fom,
                        "open_count": 0,
                        "breached_count": 0,
                        "baas_open": 0,
                    })
                    unmapped_ids[norm]["open_count"] += 1
                    if is_breached:
                        unmapped_ids[norm]["breached_count"] += 1
                    if is_baas:
                        unmapped_ids[norm]["baas_open"] += 1

            usc_analytics = sorted(
                analytics_map.values(),
                key=lambda x: (-x["open_count"], -x["baas_open"], -x["breached_count"], -x["total_assigned"], 0 if x["is_mapped"] else 1, x["name"]),
            )

            data_sources = [
                dict(r)
                for r in conn.execute(
                    """
                    SELECT d.*,
                        COUNT(t.slug) AS total_tickets,
                        SUM(CASE WHEN t.is_open = 1 THEN 1 ELSE 0 END) AS open_tickets,
                        SUM(CASE WHEN t.is_open = 1 AND LOWER(t.status) LIKE '%breach%' THEN 1 ELSE 0 END) AS breached_tickets
                    FROM data_sources d
                    LEFT JOIN tickets t ON t.source_id = d.slug
                    GROUP BY d.id
                    ORDER BY d.id ASC
                    """
                ).fetchall()
            ]

            rem_logs = [dict(r) for r in conn.execute("SELECT * FROM reminder_logs ORDER BY id DESC LIMIT 120").fetchall()]
            queued_count = conn.execute("SELECT COUNT(*) FROM reminder_logs WHERE status='QUEUED'").fetchone()[0]
            sent_today = conn.execute(
                "SELECT COUNT(*) FROM reminder_logs WHERE status IN ('SENT','MANUAL_SENT') AND substr(created_at,1,10)=?",
                (today_str(),),
            ).fetchone()[0]
            reports = [dict(r) for r in conn.execute("SELECT * FROM report_snapshots ORDER BY id DESC LIMIT 40").fetchall()]
            sync_logs = [dict(r) for r in conn.execute("SELECT * FROM sync_history ORDER BY id DESC LIMIT 30").fetchall()]

            settings = {r["key"]: r["value"] for r in conn.execute("SELECT key, value FROM settings").fetchall()}
            for sk in ("fast2sms_api_key", "msg91_auth_key", "twilio_auth_token", "webhook_api_key"):
                settings[f"{sk}_set"] = "1" if settings.get(sk) else "0"
                if settings.get(sk):
                    settings[sk] = "••••••••" + settings[sk][-4:] if len(settings[sk]) > 4 else "••••"

            return {
                "summary": {
                    "total_tickets": len(tickets),
                    "open_tickets": open_total,
                    "breached_tickets": breached_total,
                    "in_tat_tickets": in_tat_total,
                    "closed_tickets": closed_total,
                    "baas_open_tickets": baas_open_total,
                    "baas_breached_tickets": baas_breached_total,
                    "mapped_open_tickets": mapped_open,
                    "unmapped_open_tickets": open_total - mapped_open,
                    "total_uscs": len(usc_rows),
                    "active_sms_uscs": sum(1 for u in usc_rows if u["sms_enabled"]),
                    "unmapped_usc_count": len(unmapped_ids),
                    "queued_reminders": queued_count,
                    "sent_today": sent_today,
                    "reports_count": len(reports),
                },
                "data_sources": data_sources,
                "tickets": tickets,
                "uscs": usc_rows,
                "usc_analytics": usc_analytics,
                "unmapped_uscs": sorted(unmapped_ids.values(), key=lambda x: (-x["baas_open"], -x["breached_count"], -x["open_count"])),
                "category_totals": [{"name": k, **v} for k, v in sorted(category_totals.items(), key=lambda x: -x[1]["total"])],
                "zone_totals": [{"name": k, **v} for k, v in sorted(zone_totals.items(), key=lambda x: -x[1]["open"])],
                "fom_totals": [{"name": k, **v} for k, v in sorted(fom_totals.items(), key=lambda x: -x[1]["open"])],
                "work_totals": [{"name": k, "count": v} for k, v in sorted(work_totals.items(), key=lambda x: -x[1])],
                "reminder_logs": rem_logs,
                "reports": reports,
                "sync_logs": sync_logs,
                "settings": settings,
                "server_time": now_str(),
            }
        finally:
            conn.close()
