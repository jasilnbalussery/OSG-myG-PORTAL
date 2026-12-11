"""
services/email_rejection_bp.py
---------------------------------------------------------------------------
Flask Blueprint integrating the myG Warranty Rejection Mail Portal inside
the main OSG myG Portal under `/email-rejection`.

Key capabilities:
- Unified auth using OSG Portal's existing session (`user_logged_in`, `role`).
- Persistent DigitalOcean PostgreSQL storage (`rej_*` tables, including
  `BYTEA` image attachments and branch email directory — safe on Render).
- Hybrid live data fetch: reads Main Google Sheet (read-only) AND pulls from
  PostgreSQL `claims` + `osid_data` tables (auto-enriching missing OSIDs,
  serials, models, and merging any PG-only SR Rejected claims).
- 10-second Undoable Send Queue, Preview & Edit, Physical Damage photo
  attachments, Gmail Relay / SMTP transport, Reports, Audit Log, Export.
"""

import base64
import csv
import functools
import html
import io
import logging
import mimetypes
import os
import re
import smtplib
import threading
import time
import uuid
from collections import Counter, defaultdict
from datetime import date, datetime
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import formataddr
from urllib.parse import parse_qs, quote, urlparse

import openpyxl
import psycopg2
import psycopg2.extras
import pytz
import requests
from dateutil import parser as date_parser
from flask import (
    Blueprint,
    Response,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from werkzeug.utils import secure_filename

from services.pg_sync import _get_connection, fetch_claims_from_postgres, upsert_claim_to_postgres

logger = logging.getLogger(__name__)

_portal_cache_invalidator = None


def register_cache_invalidator(fn):
    """Allow the main OG Portal app to register its CLAIMS_CACHE invalidator without circular imports."""
    global _portal_cache_invalidator
    _portal_cache_invalidator = fn

SERVICE_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_DIR = os.path.abspath(os.path.join(SERVICE_DIR, ".."))
SEED_STORE_CSV_PATH = os.path.join(SERVICE_DIR, "email_rejection_store_emails.csv")
RELAY_SCRIPT_PATH = os.path.join(SERVICE_DIR, "gmail_sender_relay.js")
IST_TZ = pytz.timezone("Asia/Kolkata")

email_rej_bp = Blueprint(
    "email_rejection",
    __name__,
    url_prefix="/email-rejection",
    static_folder=os.path.join(BASE_DIR, "static", "email_rejection"),
    static_url_path="/static",
)

db_lock = threading.RLock()
sync_lock = threading.Lock()
queue_lock = threading.Lock()
_init_lock = threading.Lock()
_db_initialized = False

# In-memory 10-second Undoable Send Queue: job_id -> job dict (including threading.Timer)
pending_send_jobs: dict[str, dict] = {}

ALLOWED_IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp", ".heic", ".heif"}
MAX_ATTACHMENT_BYTES = 8 * 1024 * 1024        # 8 MB per image
MAX_TOTAL_ATTACHMENT_BYTES = 18 * 1024 * 1024  # 18 MB total per email
MAX_ATTACHMENTS_PER_CLAIM = 10
relay_attachment_verified: dict[str, bool] = {}

latest_sync_state = {
    "last_sync_at": None,
    "last_error": None,
    "last_warning": None,
    "sources": "",
    "pg_enriched_count": 0,
    "syncing": False,
    "items": [],
    "counts": {
        "total_rejected": 0,
        "ready_to_send": 0,
        "waiting_info": 0,
        "sent": 0,
        "skipped": 0,
        "failed": 0,
    },
}

DEFAULT_TEMPLATE_SUBJECT = "Warranty Claim Rejected - OSID: {osid} - {customer}"
DEFAULT_TEMPLATE_BODY = """Dear Team,

Please be informed that the Extended Warranty claim submitted for customer {customer} (SR: {sr_no}) has been rejected by the service provider (Onsitego).

Customer Information:
Name: {customer}
Mobile No: {mobile}
Model: {model}
Serial: {serial}
Branch: {branch}

Reason for Rejection:
{remarks}

{claim_link}
Kindly update the store records and communicate this status to the customer accordingly."""

REJECTION_CATEGORIES = [
    "Physical Damage",
    "Burn / Liquid Damage",
    "Third-Party Attended",
    "Plastic / Consumable Parts",
    "Serial Mismatch / Missing Sticker",
    "Eligibility / Limit Exceeded",
    "Not Covered / Other",
]

DEFAULT_SETTINGS = {
    "main_sheet_url": os.getenv(
        "REJ_MAIN_SHEET_URL",
        os.getenv(
            "MAIN_SHEET_URL",
            "https://docs.google.com/spreadsheets/d/1YcsT-GebXLxsIOntzJlcOz441Arvy1LWjqaeWx7Jbps/edit?pli=1&gid=1505768379#gid=1505768379",
        ),
    ),
    "main_sheet_tab": os.getenv("REJ_MAIN_SHEET_TAB", os.getenv("MAIN_SHEET_TAB", "myG-OSG CUSTOMER COMPLAINT DATA")),
    "details_sheet_url": os.getenv("REJ_DETAILS_SHEET_URL", ""),
    "details_sheet_tab": os.getenv("REJ_DETAILS_SHEET_TAB", ""),
    "store_sheet_url": os.getenv("REJ_STORE_SHEET_URL", ""),
    "store_sheet_tab": os.getenv("REJ_STORE_SHEET_TAB", ""),
    "manual_store_emails": os.getenv("REJ_MANUAL_STORE_EMAILS", ""),
    # Mail transport (dedicated env vars so OG Portal SMTP credentials never clash)
    "gmail_relay_url": os.getenv("REJ_GMAIL_RELAY_URL", os.getenv("GMAIL_RELAY_URL", "")),
    "gmail_relay_secret": os.getenv("REJ_GMAIL_RELAY_SECRET", os.getenv("GMAIL_RELAY_SECRET", "myg-rejection-mailer-2026")),
    "smtp_server": os.getenv("REJ_SMTP_SERVER", "smtp.gmail.com"),
    "smtp_port": os.getenv("REJ_SMTP_PORT", "587"),
    "sender_email": os.getenv("REJ_SENDER_EMAIL", "adeed.krishna@myg.in"),
    "sender_name": os.getenv("REJ_SENDER_NAME", "Adeed Krishna ENGAGEMENT AND LOYALTY OPERATIONS"),
    "sender_password": "",  # Loaded strictly from REJ_SENDER_PASSWORD env var at runtime
    # Recipients & filters
    "always_to_emails": os.getenv("REJ_ALWAYS_TO_EMAILS", ""),
    "always_cc_emails": os.getenv(
        "REJ_ALWAYS_CC_EMAILS",
        "sarath.k@myg.in, aniketh@myg.in, jasil@myg.in, akhilmp@myg.in",
    ),
    "test_recipient_email": os.getenv("REJ_TEST_RECIPIENT_EMAIL", "adeed.krishna@myg.in"),
    "default_plan_type": os.getenv("REJ_DEFAULT_PLAN_TYPE", "HAEW"),
    "min_submitted_date": os.getenv("REJ_MIN_SUBMITTED_DATE", "2026-11-01"),
    "trigger_statuses": os.getenv("REJ_TRIGGER_STATUSES", "SR Rejected, SR Rejection"),
    "ignored_remarks": os.getenv("REJ_IGNORED_REMARKS", "visit pending, pending, na, n/a, -"),
    "claim_link_template": os.getenv("REJ_CLAIM_LINK_TEMPLATE", ""),
    # Automation & Safety controls
    "dry_run": False,
    "auto_send_enabled": os.getenv("REJ_AUTO_SEND_ENABLED", "false").lower() in ("1", "true", "yes"),
    "auto_sync_interval_minutes": int(os.getenv("REJ_AUTO_SYNC_INTERVAL_MINUTES", "10")),
    "undo_delay_seconds": int(os.getenv("REJ_UNDO_DELAY_SECONDS", "10")),
}

MAIN_HEADER_ALIASES = {
    "sr_no": ["SR No", "SR Number", "SR", "Service Request No"],
    "submitted_date": ["Submitted Date", "Date"],
    "customer_name": ["Customer Name", "Name", "Customer"],
    "mobile": ["Mobile", "Mobile No", "Mobile Number", "Phone", "Contact No"],
    "branch": ["Branch", "Branch Name", "Store", "Store Name", "Showroom"],
    "product": ["Product", "Model", "Product Model", "Model Name", "Item Name"],
    "remarks": ["REMARKS", "Rejection Reason", "Inspection Remarks"],
    "status": ["ONSITEGO - STATUS", "ONSITEGO STATUS", "Onsitego - Status"],
    "claim_id": ["Claim ID", "Claim_ID", "ClaimID", "Claim No"],
    "mail_sent_sheet": ["Mail Sent To Store (Yes/No)", "Rejection Mail Sent"],
    "osid": ["OSID", "OS ID", "Onsitego ID", "Plan ID"],
    "serial": ["Serial Number", "Serial", "Serial No", "IMEI"],
    "address": ["Address", "Customer Address", "Full Address"],
    "plan_type": ["Plan Type", "Warranty Plan", "Warranty Type"],
}

DETAILS_HEADER_ALIASES = {
    "claim_id": ["Claim ID", "claim_id", "ClaimID", "Claim No", "ID"],
    "sr_no": ["SR No", "sr_no", "SR Number", "SR"],
    "customer_name": ["Customer Name", "customer_name", "Name", "Customer"],
    "mobile": ["Mobile", "Mobile No", "mobile", "Phone", "Contact No"],
    "osid": ["OSID", "osid", "OS ID", "Onsitego ID", "Plan ID"],
    "plan_type": ["Plan Type", "plan_type", "Plan", "Warranty Plan", "Warranty Type", "Category"],
    "address": ["Address", "Customer Address", "customer_address", "Full Address", "Billing Address"],
    "model": ["Model", "Product Model", "Model Name", "Item Name", "Product", "Appliance Model"],
    "serial": ["Serial", "Serial No", "Serial Number", "serial_no", "IMEI", "IMEI / Serial No"],
    "branch": ["Branch", "Branch Name", "Store", "Store Name", "Showroom", "Location", "Outlet"],
}

STORE_BRANCH_ALIASES = ["Branch", "Branch Name", "Store", "Store Name", "Showroom", "Location", "Outlet"]
EMAIL_REGEX = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")


def _ist_now() -> datetime:
    return datetime.now(IST_TZ)


def _ist_now_str() -> str:
    return _ist_now().strftime("%Y-%m-%d %H:%M:%S")


def _ist_today() -> date:
    return _ist_now().date()


# ============================================================================
# POSTGRESQL INITIALIZATION & PERSISTENCE (rej_* tables)
# ============================================================================


def init_rej_db():
    """Ensure all `rej_*` tables exist in DigitalOcean PostgreSQL and seed defaults."""
    global _db_initialized
    if _db_initialized:
        return
    with _init_lock:
        if _db_initialized:
            return
        conn = _get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS rej_settings (
                        key TEXT PRIMARY KEY,
                        value TEXT NOT NULL
                    );
                    """
                )
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS rej_processed_claims (
                        dedup_key TEXT PRIMARY KEY,
                        claim_id TEXT,
                        sr_no TEXT,
                        osid TEXT,
                        customer_name TEXT,
                        branch TEXT,
                        state TEXT NOT NULL,
                        recipients_to TEXT DEFAULT '',
                        recipients_cc TEXT DEFAULT '',
                        subject TEXT DEFAULT '',
                        remarks TEXT DEFAULT '',
                        error_message TEXT DEFAULT '',
                        template_name TEXT DEFAULT 'Default Rejection Template',
                        sent_by TEXT DEFAULT '',
                        processed_at TEXT NOT NULL
                    );
                    """
                )
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS rej_claim_overrides (
                        dedup_key TEXT PRIMARY KEY,
                        osid TEXT DEFAULT '',
                        custom_remarks TEXT DEFAULT '',
                        updated_by TEXT DEFAULT '',
                        updated_at TEXT NOT NULL
                    );
                    """
                )
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS rej_claim_attachments (
                        id SERIAL PRIMARY KEY,
                        dedup_key TEXT NOT NULL,
                        original_name TEXT NOT NULL,
                        stored_name TEXT NOT NULL,
                        mime_type TEXT NOT NULL,
                        size_bytes INTEGER NOT NULL,
                        file_data BYTEA,
                        uploaded_by TEXT DEFAULT '',
                        created_at TEXT NOT NULL
                    );
                    """
                )
                cur.execute(
                    "CREATE INDEX IF NOT EXISTS idx_rej_claim_attachments_key ON rej_claim_attachments(dedup_key);"
                )
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS rej_sent_logs (
                        id SERIAL PRIMARY KEY,
                        dedup_key TEXT,
                        claim_id TEXT,
                        sr_no TEXT,
                        osid TEXT,
                        customer_name TEXT,
                        customer_mobile TEXT DEFAULT '',
                        settled_date TEXT DEFAULT '',
                        branch TEXT,
                        category TEXT,
                        template_name TEXT,
                        recipients_to TEXT,
                        recipients_cc TEXT,
                        subject TEXT,
                        status TEXT NOT NULL,
                        error_message TEXT DEFAULT '',
                        sent_by TEXT DEFAULT '',
                        created_at TEXT NOT NULL
                    );
                    """
                )
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS rej_email_templates (
                        name TEXT PRIMARY KEY,
                        subject_tpl TEXT NOT NULL,
                        body_tpl TEXT NOT NULL,
                        updated_at TEXT NOT NULL
                    );
                    """
                )
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS rej_category_rules (
                        category TEXT PRIMARY KEY,
                        extra_cc TEXT DEFAULT '',
                        updated_at TEXT NOT NULL
                    );
                    """
                )
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS rej_store_emails (
                        branch_name TEXT PRIMARY KEY,
                        rbm TEXT DEFAULT '',
                        rbm_email TEXT DEFAULT '',
                        bdm TEXT DEFAULT '',
                        bdm_email TEXT DEFAULT '',
                        email TEXT DEFAULT '',
                        service_coordinator_email TEXT DEFAULT '',
                        abm_operation_email TEXT DEFAULT '',
                        updated_at TEXT NOT NULL
                    );
                    """
                )

                now_str = _ist_now_str()

                # Seed default template if missing
                cur.execute(
                    """
                    INSERT INTO rej_email_templates (name, subject_tpl, body_tpl, updated_at)
                    VALUES (%s, %s, %s, %s)
                    ON CONFLICT (name) DO NOTHING;
                    """,
                    ("Default Rejection Template", DEFAULT_TEMPLATE_SUBJECT, DEFAULT_TEMPLATE_BODY, now_str),
                )

                # Seed default category rules
                for cat in REJECTION_CATEGORIES:
                    cur.execute(
                        """
                        INSERT INTO rej_category_rules (category, extra_cc, updated_at)
                        VALUES (%s, '', %s)
                        ON CONFLICT (category) DO NOTHING;
                        """,
                        (cat, now_str),
                    )

                # Seed store emails from bundled CSV if table is empty
                cur.execute("SELECT COUNT(*) FROM rej_store_emails;")
                store_cnt = cur.fetchone()[0]
                if store_cnt == 0 and os.path.isfile(SEED_STORE_CSV_PATH):
                    with open(SEED_STORE_CSV_PATH, "r", encoding="utf-8-sig", newline="") as f:
                        reader = csv.DictReader(f)
                        for r in reader:
                            bname = (r.get("Branch Name") or "").strip().upper()
                            if not bname:
                                continue
                            cur.execute(
                                """
                                INSERT INTO rej_store_emails (
                                    branch_name, rbm, rbm_email, bdm, bdm_email,
                                    email, service_coordinator_email, abm_operation_email, updated_at
                                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
                                ON CONFLICT (branch_name) DO NOTHING;
                                """,
                                (
                                    bname,
                                    (r.get("RBM") or "").strip(),
                                    (r.get("RBM EMAIL") or "").strip(),
                                    (r.get("BDM") or "").strip(),
                                    (r.get("BDM EMAIL") or "").strip(),
                                    (r.get("Email") or "").strip(),
                                    (r.get("Service coordinator email") or "").strip(),
                                    (r.get("ABM Operation Email") or "").strip(),
                                    now_str,
                                ),
                            )
            conn.commit()
            _db_initialized = True
            logger.info("[EMAIL_REJ] PostgreSQL rej_* tables initialized.")
        except Exception as e:
            conn.rollback()
            logger.error(f"[EMAIL_REJ] Failed to initialize PostgreSQL tables: {e}", exc_info=True)
            raise
        finally:
            conn.close()


# ============================================================================
# UNIFIED AUTHENTICATION (Uses OG Portal Session)
# ============================================================================


def current_user() -> dict | None:
    if not session.get("user_logged_in"):
        return None
    username = session.get("username") or "admin"
    role = (session.get("role") or "viewer").lower()
    display = session.get("display_name") or username
    return {
        "id": 1,
        "username": username,
        "full_name": display,
        "email": "",
        "role": role,
    }


def rej_login_required(roles: tuple[str, ...] | None = ("admin",)):
    def decorator(fn):
        @functools.wraps(fn)
        def wrapper(*args, **kwargs):
            user = current_user()
            if not user:
                if "/api/" in request.path:
                    return jsonify({"ok": False, "error": "Authentication required. Please log in."}), 401
                return redirect(url_for("login", next=request.path))
            if roles and user["role"] not in roles:
                if "/api/" in request.path:
                    return jsonify(
                        {
                            "ok": False,
                            "error": f"Permission denied. Your role ({user['role']}) cannot perform this action.",
                        }
                    ), 403
                return redirect(url_for("claim_status"))
            return fn(*args, **kwargs)

        return wrapper

    return decorator


# ============================================================================
# SETTINGS, TEMPLATES, OVERRIDES & AUDIT HELPERS (PostgreSQL)
# ============================================================================


def load_settings() -> dict:
    init_rej_db()
    settings = dict(DEFAULT_SETTINGS)
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute("SELECT key, value FROM rej_settings;")
                rows = cur.fetchall()
            for r in rows:
                k, v = r["key"], r["value"]
                if k in ("sender_password", "dry_run"):
                    continue
                if k == "auto_send_enabled":
                    settings[k] = str(v).lower() in ("1", "true", "yes")
                elif k in ("auto_sync_interval_minutes", "undo_delay_seconds"):
                    try:
                        settings[k] = max(1, int(v))
                    except ValueError:
                        pass
                elif k == "store_sheet_url":
                    # Ignore stale local Windows paths migrated from SQLite; DB rej_store_emails is primary
                    vs = str(v or "").strip()
                    if vs.startswith(("http://", "https://")):
                        settings[k] = vs
                else:
                    settings[k] = v
        finally:
            conn.close()

    if not (settings.get("gmail_relay_url") or "").strip():
        env_relay = (os.getenv("REJ_GMAIL_RELAY_URL") or os.getenv("GMAIL_RELAY_URL") or "").strip()
        if env_relay:
            settings["gmail_relay_url"] = env_relay

    # Dedicated env var so OG Portal's sarath.k@myg.in SMTP password is never mixed up
    env_pwd = (os.getenv("REJ_SENDER_PASSWORD") or "").strip()
    settings["sender_password"] = env_pwd
    settings["env_password_configured"] = bool(env_pwd)
    return settings


def save_settings(updates: dict):
    init_rej_db()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor() as cur:
                for k, v in updates.items():
                    if k not in DEFAULT_SETTINGS or k == "sender_password":
                        continue
                    val_str = ("true" if v else "false") if isinstance(v, bool) else str(v)
                    cur.execute(
                        """
                        INSERT INTO rej_settings (key, value) VALUES (%s, %s)
                        ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
                        """,
                        (k, val_str),
                    )
            conn.commit()
        finally:
            conn.close()


def load_active_template() -> dict:
    init_rej_db()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute(
                    "SELECT name, subject_tpl, body_tpl, updated_at FROM rej_email_templates WHERE name = %s;",
                    ("Default Rejection Template",),
                )
                row = cur.fetchone()
                if row:
                    return dict(row)
        finally:
            conn.close()
    return {
        "name": "Default Rejection Template",
        "subject_tpl": DEFAULT_TEMPLATE_SUBJECT,
        "body_tpl": DEFAULT_TEMPLATE_BODY,
    }


def load_category_rules() -> dict[str, str]:
    init_rej_db()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute("SELECT category, extra_cc FROM rej_category_rules;")
                return {r["category"]: (r["extra_cc"] or "") for r in cur.fetchall()}
        finally:
            conn.close()


def load_claim_overrides() -> dict[str, dict]:
    init_rej_db()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute("SELECT * FROM rej_claim_overrides;")
                return {r["dedup_key"]: dict(r) for r in cur.fetchall()}
        finally:
            conn.close()


def save_claim_override(dedup_key: str, osid: str, updated_by: str = ""):
    init_rej_db()
    now_str = _ist_now_str()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO rej_claim_overrides (dedup_key, osid, updated_by, updated_at)
                    VALUES (%s, %s, %s, %s)
                    ON CONFLICT (dedup_key) DO UPDATE SET
                        osid = EXCLUDED.osid,
                        updated_by = EXCLUDED.updated_by,
                        updated_at = EXCLUDED.updated_at;
                    """,
                    (dedup_key, osid.strip(), updated_by, now_str),
                )
            conn.commit()
        finally:
            conn.close()


def _serialize_attachment(row: dict, include_data: bool = False) -> dict | None:
    obj = {
        "id": row["id"],
        "dedup_key": row["dedup_key"],
        "original_name": row["original_name"],
        "mime_type": row["mime_type"],
        "size_bytes": row["size_bytes"],
        "uploaded_by": row.get("uploaded_by") or "",
        "created_at": row["created_at"],
        "url": f"/email-rejection/api/attachments/{row['id']}",
    }
    if include_data:
        raw_bytes = row.get("file_data")
        if raw_bytes is None:
            return None
        obj["file_data"] = bytes(raw_bytes)
    return obj


def get_claim_attachments(dedup_key: str, include_data: bool = False) -> list[dict]:
    if not dedup_key:
        return []
    init_rej_db()
    cols = (
        "id, dedup_key, original_name, stored_name, mime_type, size_bytes, file_data, uploaded_by, created_at"
        if include_data
        else "id, dedup_key, original_name, stored_name, mime_type, size_bytes, uploaded_by, created_at"
    )
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute(
                    f"SELECT {cols} FROM rej_claim_attachments WHERE dedup_key = %s ORDER BY id ASC;",
                    (dedup_key,),
                )
                rows = cur.fetchall()
        finally:
            conn.close()
    out = []
    for r in rows:
        ser = _serialize_attachment(dict(r), include_data=include_data)
        if ser:
            out.append(ser)
    return out


def get_all_attachments_map() -> dict[str, list[dict]]:
    init_rej_db()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute(
                    """
                    SELECT id, dedup_key, original_name, stored_name, mime_type, size_bytes, uploaded_by, created_at
                    FROM rej_claim_attachments
                    ORDER BY id ASC;
                    """
                )
                rows = cur.fetchall()
        finally:
            conn.close()
    by_key: dict[str, list[dict]] = defaultdict(list)
    for r in rows:
        ser = _serialize_attachment(dict(r), include_data=False)
        if ser:
            by_key[ser["dedup_key"]].append(ser)
    return dict(by_key)


def _refresh_claim_attachments_in_state(dedup_key: str):
    atts = get_claim_attachments(dedup_key, include_data=False)
    for it in latest_sync_state.get("items", []):
        if it.get("dedup_key") == dedup_key:
            it["attachments"] = atts
    return atts


def get_processed_claims_map() -> dict[str, dict]:
    init_rej_db()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute("SELECT * FROM rej_processed_claims;")
                return {r["dedup_key"]: dict(r) for r in cur.fetchall()}
        finally:
            conn.close()


def record_processed_claim(
    dedup_key: str,
    claim_id: str,
    sr_no: str,
    osid: str,
    customer_name: str,
    branch: str,
    state: str,
    recipients_to: str = "",
    recipients_cc: str = "",
    subject: str = "",
    remarks: str = "",
    error_message: str = "",
    template_name: str = "Default Rejection Template",
    sent_by: str = "",
):
    init_rej_db()
    now_str = _ist_now_str()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO rej_processed_claims (
                        dedup_key, claim_id, sr_no, osid, customer_name, branch,
                        state, recipients_to, recipients_cc, subject, remarks,
                        error_message, template_name, sent_by, processed_at
                    ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    ON CONFLICT (dedup_key) DO UPDATE SET
                        state = EXCLUDED.state,
                        osid = EXCLUDED.osid,
                        recipients_to = EXCLUDED.recipients_to,
                        recipients_cc = EXCLUDED.recipients_cc,
                        subject = EXCLUDED.subject,
                        remarks = EXCLUDED.remarks,
                        error_message = EXCLUDED.error_message,
                        template_name = EXCLUDED.template_name,
                        sent_by = EXCLUDED.sent_by,
                        processed_at = EXCLUDED.processed_at;
                    """,
                    (
                        dedup_key,
                        claim_id,
                        sr_no,
                        osid,
                        customer_name,
                        branch,
                        state,
                        recipients_to,
                        recipients_cc,
                        subject,
                        remarks,
                        error_message,
                        template_name,
                        sent_by,
                        now_str,
                    ),
                )
            conn.commit()
        finally:
            conn.close()


def record_sent_log(
    dedup_key: str,
    claim_id: str,
    sr_no: str,
    osid: str,
    customer_name: str,
    customer_mobile: str,
    settled_date: str,
    branch: str,
    category: str,
    template_name: str,
    recipients_to: str,
    recipients_cc: str,
    subject: str,
    status: str,
    error_message: str = "",
    sent_by: str = "",
):
    init_rej_db()
    now_str = _ist_now_str()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO rej_sent_logs (
                        dedup_key, claim_id, sr_no, osid, customer_name, customer_mobile, settled_date, branch,
                        category, template_name, recipients_to, recipients_cc,
                        subject, status, error_message, sent_by, created_at
                    ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s);
                    """,
                    (
                        dedup_key,
                        claim_id,
                        sr_no,
                        osid,
                        customer_name,
                        customer_mobile,
                        settled_date,
                        branch,
                        category,
                        template_name,
                        recipients_to,
                        recipients_cc,
                        subject,
                        status,
                        error_message,
                        sent_by,
                        now_str,
                    ),
                )
            conn.commit()
        finally:
            conn.close()


def delete_processed_claim(dedup_key: str):
    init_rej_db()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("DELETE FROM rej_processed_claims WHERE dedup_key = %s;", (dedup_key,))
                if "|sr:" in dedup_key:
                    legacy_cid = dedup_key.split("|sr:", 1)[0]
                    cur.execute("DELETE FROM rej_processed_claims WHERE dedup_key = %s;", (legacy_cid,))
            conn.commit()
        finally:
            conn.close()


# ============================================================================
# READ-ONLY GOOGLE SHEET & LOCAL FILE READER
# ============================================================================


def build_google_sheet_csv_url(url_or_id: str, tab_name: str = "") -> str:
    raw = (url_or_id or "").strip()
    if not raw:
        raise ValueError("Sheet URL is blank.")

    if "/spreadsheets/d/e/" in raw:
        if "pubhtml" in raw:
            return raw.split("pubhtml")[0] + "pub?output=csv"
        if "output=csv" in raw:
            return raw
        sep = "&" if "?" in raw else "?"
        return f"{raw}{sep}output=csv"

    sheet_id = raw
    gid = None
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", raw)
    if m:
        sheet_id = m.group(1)
        parsed = urlparse(raw)
        qs = parse_qs(parsed.query)
        if "gid" in qs and qs["gid"]:
            gid = qs["gid"][0]
        elif parsed.fragment:
            frag_m = re.search(r"gid=(\d+)", parsed.fragment)
            if frag_m:
                gid = frag_m.group(1)

    if gid is not None:
        return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"
    if tab_name and tab_name.strip():
        return f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq?tqx=out:csv&sheet={quote(tab_name.strip())}"
    return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv"


def fetch_sheet_table(url_or_path: str, tab_name: str = "", label: str = "Sheet") -> tuple[list[str], list[list[str]]]:
    raw = (url_or_path or "").strip()
    if not raw:
        raise ValueError(f"{label} URL/path is not configured.")

    if not os.path.isabs(raw) and os.path.isfile(os.path.join(BASE_DIR, raw)):
        raw = os.path.join(BASE_DIR, raw)

    if os.path.isfile(raw):
        ext = os.path.splitext(raw)[1].lower()
        if ext in (".xlsx", ".xlsm"):
            wb = openpyxl.load_workbook(raw, data_only=True, read_only=True)
            ws = wb[tab_name] if (tab_name and tab_name in wb.sheetnames) else wb.active
            all_rows = [
                ["" if cell is None else str(cell).strip() for cell in row]
                for row in ws.iter_rows(values_only=True)
            ]
            wb.close()
        else:
            with open(raw, "r", encoding="utf-8-sig", newline="") as f:
                all_rows = [[c.strip() for c in r] for r in csv.reader(f)]
        if not all_rows:
            return [], []
        return all_rows[0], all_rows[1:]

    csv_url = build_google_sheet_csv_url(raw, tab_name) if ("docs.google.com" in raw or "/" not in raw) else raw
    resp = requests.get(csv_url, timeout=(8, 20), headers={"User-Agent": "Mozilla/5.0"})
    if resp.status_code in (401, 403):
        raise ValueError(f"{label} access denied (HTTP {resp.status_code}). Check Google Sheet link sharing.")
    resp.raise_for_status()

    text = resp.content.decode("utf-8-sig", errors="replace")
    prefix = text.lstrip()[:200].lower()
    if "accounts.google.com" in resp.url or prefix.startswith(("<!doctype html", "<html")):
        raise ValueError(f"{label} requires Google Sign-In. Set link sharing to Viewer or Publish CSV.")

    reader = csv.reader(io.StringIO(text))
    all_rows = [[c.strip() for c in r] for r in reader if any(c.strip() for c in r)]
    if not all_rows:
        return [], []
    return all_rows[0], all_rows[1:]


# ============================================================================
# NORMALIZATION, VALIDATION & REJECTION CATEGORIZATION
# ============================================================================


def norm_text(s: str) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def norm_key(s: str) -> str:
    return str(s or "").strip().lower()


def clean_mobile(val: str) -> str:
    s = str(val or "").strip()
    if s.endswith(".0"):
        s = s[:-2]
    digits = re.sub(r"\D", "", s)
    if len(digits) > 10:
        digits = digits[-10:]
    return digits


def _clean_pg_val(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if s.lower() in ("nan", "none", "nat"):
        return ""
    return s


def norm_branch(s: str) -> str:
    cleaned = re.sub(r"[^a-z0-9\s]", " ", str(s or "").lower())
    return re.sub(r"\s+", " ", cleaned).strip()


def strip_myg_prefix(norm_b: str) -> str:
    s = re.sub(r"^(myg\s+future|myg\s+care|myg)\s+", "", norm_b, flags=re.I).strip()
    s = re.sub(r"\s+(myg\s+future|future|care|myg|branch|store|showroom)$", "", s, flags=re.I).strip()
    return s


def phonetic_branch_key(norm_b: str) -> str:
    s = strip_myg_prefix(norm_b).replace(" ", "")
    s = s.replace("y", "i")
    s = re.sub(r"([bcdfghjklmnpqrstvwxz])\1+", r"\1", s)
    return s


def extract_emails_with_invalid(raw: str) -> tuple[list[str], list[str]]:
    tokens = [t.strip() for t in re.split(r"[,;\s\n]+", str(raw or "")) if t.strip()]
    valid, invalid = [], []
    for t in tokens:
        if EMAIL_REGEX.match(t):
            valid.append(t)
        else:
            invalid.append(t)
    return dedupe_emails(valid), invalid


def extract_emails(raw: str) -> list[str]:
    valid, _ = extract_emails_with_invalid(raw)
    return valid


def dedupe_emails(emails: list[str]) -> list[str]:
    seen = set()
    out = []
    for e in emails:
        clean = str(e or "").strip()
        if not clean:
            continue
        low = clean.lower()
        if low not in seen:
            seen.add(low)
            out.append(clean)
    return out


def find_header_idx(headers: list[str], aliases: list[str], required: bool = False, label: str = "") -> int:
    norm_aliases = {norm_text(a) for a in aliases}
    for i, h in enumerate(headers):
        if norm_text(h) in norm_aliases:
            return i
    if required:
        found = ", ".join([h for h in headers if h])
        raise ValueError(f"Missing column for {label}. Expected one of {aliases}, found: [{found}]")
    return -1


def get_cell(row: list[str], idx: int) -> str:
    if idx < 0 or idx >= len(row):
        return ""
    return str(row[idx] or "").strip()


def clean_leading_colon(val: str) -> str:
    return re.sub(r"^:\s*", "", str(val or "")).strip()


def parse_sheet_date(raw: str) -> date | None:
    s = str(raw or "").strip()
    if not s:
        return None
    if re.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}", s):
        try:
            return date_parser.parse(s[:10], yearfirst=True, dayfirst=False).date()
        except Exception:
            return None
    try:
        return date_parser.parse(s, dayfirst=True).date()
    except Exception:
        return None


def classify_rejection_category(raw_remark: str) -> str:
    low = norm_text(raw_remark)
    if any(k in low for k in ("physical", "broken", "panel damage", "tray damage", "freezer damage", "crack")):
        return "Physical Damage"
    if any(k in low for k in ("burn", "burnt", "liquid", "water damage", "moisture")):
        return "Burn / Liquid Damage"
    if any(k in low for k in ("thirdparty", "third party", "locally", "local repair", "unauthorized")):
        return "Third-Party Attended"
    if any(k in low for k in ("brush", "plastic", "gasket", "filter", "battery", "remote", "rust", "accessor")):
        return "Plastic / Consumable Parts"
    if any(k in low for k in ("serial", "sn mismatch", "no sn", "sticker", "swap letter")):
        return "Serial Mismatch / Missing Sticker"
    if any(k in low for k in ("eligib", "limit", "lapsed")):
        return "Eligibility / Limit Exceeded"
    return "Not Covered / Other"


def format_rejection_reason(raw_remark: str) -> str:
    text = str(raw_remark or "").strip()
    low = text.lower()
    if not text:
        return ""
    if len(text) > 130 and "." in text:
        return text
    if any(k in low for k in ("physical", "broken", "panel damage", "tray damage", "freezer damage")):
        return (
            "Upon inspection by the service technician, physical damage was found on the product. "
            "As per the Extended Warranty policy guidelines, physical damage is not covered under the plan; "
            "hence, the claim has been rejected."
        )
    if "burn" in low or "burnt" in low:
        return (
            "Upon inspection by the service technician, burn damage was found on the unit. "
            "As per the Extended Warranty policy guidelines, physical or burn damage is not covered under the plan; "
            "hence, the claim has been rejected."
        )
    if any(k in low for k in ("liquid", "water damage", "moisture")):
        return (
            "Upon inspection by the service technician, liquid damage was found on the product. "
            "As per the Extended Warranty policy guidelines, liquid or accidental damage is not covered under the plan; "
            "hence, the claim has been rejected."
        )
    if any(k in low for k in ("thirdparty", "third party", "locally")):
        return (
            "Upon inspection by the service technician, it was found that the product had been attended to by an "
            "unauthorized third-party technician. As per the Extended Warranty policy guidelines, units serviced or "
            "tampered with by unauthorized third parties are not covered under the plan; hence, the claim has been rejected."
        )
    if any(k in low for k in ("brush", "plastic", "gasket")):
        return (
            "Upon inspection by the service technician, it was found that a plastic or consumable accessory part "
            f"({text}) requires replacement. As per the Extended Warranty policy guidelines, plastic parts and "
            "consumable accessories are not covered under the plan; hence, the claim has been rejected."
        )
    if "filter" in low:
        return (
            "Upon inspection by the service technician, a filter-related issue was identified. "
            "As per the Extended Warranty policy guidelines, filters and consumable parts are not covered under the plan; "
            "hence, the claim has been rejected."
        )
    if "battery" in low:
        return (
            "Upon inspection by the service technician, it was found that the battery requires replacement. "
            "As per the Extended Warranty policy guidelines, batteries and consumable parts are not covered under the plan; "
            "hence, the claim has been rejected."
        )
    if "remote" in low:
        return (
            "Upon inspection by the service technician, the issue was found to be with the remote control. "
            "As per the Extended Warranty policy guidelines, accessories such as remote controls are not covered under the plan; "
            "hence, the claim has been rejected."
        )
    if "rust" in low:
        return (
            "Upon inspection by the service technician, body rust/corrosion was observed on the product. "
            "As per the Extended Warranty policy guidelines, rust or cosmetic body damage is not covered under the plan; "
            "hence, the claim has been rejected."
        )
    if any(k in low for k in ("serial", "sn mismatch", "no sn")):
        return (
            "Upon inspection by the service technician, a serial number discrepancy or missing serial sticker was observed "
            f"({text}). As per the Extended Warranty policy guidelines, claims cannot be processed without a matching "
            "product serial number; hence, the claim has been rejected."
        )
    if "eligib" in low:
        return (
            "Upon review of the claim history, it was found that the unit has exceeded its eligible repair limit "
            "under the Extended Warranty plan; hence, the claim has been rejected."
        )
    return (
        f"Upon inspection by the service technician, the claim was declined with the following observation: {text}. "
        "As per the Extended Warranty policy guidelines, this issue is not covered under the plan; hence, the claim has been rejected."
    )


# ============================================================================
# BRANCH -> STORE EMAIL ROUTING & CRUD (PostgreSQL `rej_store_emails`)
# ============================================================================


def read_store_rows() -> list[dict]:
    init_rej_db()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute(
                    """
                    SELECT branch_name, rbm, rbm_email, bdm, bdm_email,
                           email, service_coordinator_email, abm_operation_email
                    FROM rej_store_emails
                    ORDER BY UPPER(branch_name) ASC;
                    """
                )
                return [
                    {
                        "branch_name": (r["branch_name"] or "").strip(),
                        "rbm": (r["rbm"] or "").strip(),
                        "rbm_email": (r["rbm_email"] or "").strip(),
                        "bdm": (r["bdm"] or "").strip(),
                        "bdm_email": (r["bdm_email"] or "").strip(),
                        "email": (r["email"] or "").strip(),
                        "service_coordinator_email": (r["service_coordinator_email"] or "").strip(),
                        "abm_operation_email": (r["abm_operation_email"] or "").strip(),
                    }
                    for r in cur.fetchall()
                ]
        finally:
            conn.close()


def _add_branch_record_to_lookup(
    by_branch: dict[str, dict],
    b_raw: str,
    main_email: str,
    sc_email: str,
    abm_email: str,
    rbm_name: str,
    rbm_email: str,
    bdm_name: str,
    bdm_email: str,
):
    b_key = norm_branch(b_raw)
    if not b_key:
        return
    is_future = "future" in b_key.split()

    to_emails = []
    invalid_emails = []
    v, inv = extract_emails_with_invalid(main_email)
    to_emails.extend(v)
    invalid_emails.extend(inv)
    if is_future:
        for raw_e in (sc_email, abm_email):
            v2, inv2 = extract_emails_with_invalid(raw_e)
            to_emails.extend(v2)
            invalid_emails.extend(inv2)

    cc_emails = []
    for raw_e in (rbm_email, bdm_email):
        v3, inv3 = extract_emails_with_invalid(raw_e)
        cc_emails.extend(v3)
        invalid_emails.extend(inv3)

    if to_emails or invalid_emails:
        prev = by_branch.get(b_key, {"to": [], "cc": [], "invalid": [], "rbm": "", "bdm": ""})
        by_branch[b_key] = {
            "to": dedupe_emails(prev["to"] + to_emails),
            "cc": dedupe_emails(prev["cc"] + cc_emails),
            "invalid": list(set(prev["invalid"] + invalid_emails)),
            "rbm": (rbm_name or "").strip() or prev["rbm"],
            "bdm": (bdm_name or "").strip() or prev["bdm"],
        }


def load_store_email_lookup(settings: dict) -> dict[str, dict]:
    by_branch: dict[str, dict] = {}

    # 1. Primary source: PostgreSQL `rej_store_emails`
    for r in read_store_rows():
        _add_branch_record_to_lookup(
            by_branch,
            r["branch_name"],
            r["email"],
            r["service_coordinator_email"],
            r["abm_operation_email"],
            r["rbm"],
            r["rbm_email"],
            r["bdm"],
            r["bdm_email"],
        )

    # 2. Optional remote Google Sheet override if an http(s) URL is configured
    store_url = (settings.get("store_sheet_url") or "").strip()
    if store_url.startswith(("http://", "https://")):
        try:
            headers, rows = fetch_sheet_table(store_url, settings.get("store_sheet_tab", ""), label="Store Email Sheet")
            if headers:
                col_branch = find_header_idx(headers, STORE_BRANCH_ALIASES, required=False)
                if col_branch != -1:
                    col_rbm_name = find_header_idx(headers, ["RBM", "RBM Name"], required=False)
                    col_rbm_email = find_header_idx(headers, ["RBM EMAIL", "RBM Mail", "RBM Email ID"], required=False)
                    col_bdm_name = find_header_idx(headers, ["BDM", "BDM Name"], required=False)
                    col_bdm_email = find_header_idx(headers, ["BDM EMAIL", "BDM Mail", "BDM Email ID"], required=False)
                    col_main_email = find_header_idx(
                        headers,
                        ["Email", "Store Email", "Email ID", "Mail ID", "Branch Email", "To Email"],
                        required=False,
                    )
                    col_sc_email = find_header_idx(
                        headers, ["Service coordinator email", "Service Coordinator Mail", "SC Email"], required=False
                    )
                    col_abm_email = find_header_idx(
                        headers, ["ABM Operation Email", "ABM Email", "Operations Email", "Ops Email"], required=False
                    )
                    for row in rows:
                        _add_branch_record_to_lookup(
                            by_branch,
                            get_cell(row, col_branch),
                            get_cell(row, col_main_email),
                            get_cell(row, col_sc_email),
                            get_cell(row, col_abm_email),
                            get_cell(row, col_rbm_name),
                            get_cell(row, col_rbm_email),
                            get_cell(row, col_bdm_name),
                            get_cell(row, col_bdm_email),
                        )
        except Exception as exc:
            logger.warning(f"[EMAIL_REJ] Optional remote store sheet skipped: {exc}")

    # 3. Manual branch lines from Settings
    manual_raw = (settings.get("manual_store_emails") or "").strip()
    if manual_raw:
        for line in manual_raw.splitlines():
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            parts = re.split(r"[:,\t]", line, maxsplit=1)
            if len(parts) < 2:
                continue
            b_key = norm_branch(parts[0])
            emails = extract_emails(parts[1])
            if b_key and emails:
                prev = by_branch.get(b_key, {"to": [], "cc": [], "invalid": [], "rbm": "", "bdm": ""})
                by_branch[b_key] = {
                    "to": dedupe_emails(prev["to"] + emails),
                    "cc": prev["cc"],
                    "invalid": prev["invalid"],
                    "rbm": prev["rbm"],
                    "bdm": prev["bdm"],
                }

    return by_branch


def lookup_branch_routing(branch_raw: str, by_branch: dict[str, dict]) -> dict:
    empty = {"to": [], "cc": [], "invalid": [], "rbm": "", "bdm": ""}
    if not branch_raw:
        return empty
    exact = norm_branch(branch_raw)
    if exact in by_branch:
        return by_branch[exact]

    want_future = "future" in exact.split()
    stripped = strip_myg_prefix(exact)
    if len(stripped) >= 3:
        for map_key, routing in by_branch.items():
            if ("future" in map_key.split()) == want_future and strip_myg_prefix(map_key) == stripped:
                return routing

    phonetic = phonetic_branch_key(exact)
    if len(phonetic) >= 4:
        for map_key, routing in by_branch.items():
            if ("future" in map_key.split()) == want_future and phonetic_branch_key(map_key) == phonetic:
                return routing

    if len(phonetic) >= 4:
        candidates = [routing for map_key, routing in by_branch.items() if phonetic_branch_key(map_key) == phonetic]
        if len(candidates) == 1:
            return candidates[0]
    return empty


# ============================================================================
# TEMPLATE RENDERING & EMAIL TRANSPORT
# ============================================================================


def render_claim_email(
    claim: dict,
    settings: dict,
    is_test_preview: bool = False,
    custom_subject: str = "",
    custom_reason: str = "",
) -> dict:
    tpl = load_active_template()
    reason_text = custom_reason.strip() if custom_reason.strip() else format_rejection_reason(claim["remarks"])

    link_tpl = (settings.get("claim_link_template") or "").strip()
    claim_link_plain = ""
    claim_link_html = ""
    if link_tpl:
        resolved_link = (
            link_tpl.replace("{claim_id}", claim.get("claim_id") or "")
            .replace("{sr_no}", claim.get("sr_no") or "")
            .replace("{osid}", claim.get("osid") or "")
        )
        if resolved_link.startswith(("http://", "https://")):
            claim_link_plain = f"Claim Portal Link: {resolved_link}\n"
            claim_link_html = (
                f'<p style="margin:0 0 12px 0;"><b>Claim Link:</b> '
                f'<a href="{html.escape(resolved_link)}">{html.escape(resolved_link)}</a></p>'
            )

    ctx = {
        "customer": claim.get("customer_name") or "Customer",
        "claim_id": claim.get("claim_id") or "N/A",
        "sr_no": claim.get("sr_no") or "N/A",
        "osid": claim.get("osid") or "N/A",
        "remarks": reason_text,
        "raw_remarks": claim.get("remarks") or "",
        "branch": claim.get("branch") or "N/A",
        "mobile": claim.get("mobile") or "N/A",
        "model": claim.get("model") or "N/A",
        "serial": claim.get("serial") or "N/A",
        "address": claim.get("address") or "",
        "claim_link": claim_link_plain.strip(),
    }

    def safe_sub(template_str: str, mapping: dict) -> str:
        out = template_str
        for k, v in mapping.items():
            out = out.replace("{" + k + "}", str(v))
        return out

    subject = custom_subject.strip() if custom_subject.strip() else safe_sub(tpl["subject_tpl"], ctx)
    if is_test_preview and not subject.startswith("[TEST MODE]"):
        subject = f"[TEST MODE] {subject}"

    plain_core = safe_sub(tpl["body_tpl"], ctx).strip()
    paragraphs = re.split(r"\r?\n\r?\n+", plain_core)
    html_parts = []
    for p in paragraphs:
        p = p.strip()
        if not p:
            continue
        if claim_link_plain.strip() and p == claim_link_plain.strip():
            html_parts.append(claim_link_html)
            continue
        lines = p.splitlines()
        if len(lines) > 1:
            line_html = []
            for ln in lines:
                if ":" in ln:
                    lbl, val = ln.split(":", 1)
                    if len(lbl) <= 28:
                        line_html.append(f"<div><b>{html.escape(lbl.strip())}:</b> {html.escape(val.strip())}</div>")
                        continue
                line_html.append(f"<div>{html.escape(ln)}</div>")
            html_parts.append(f'<div style="margin:0 0 14px 0;">{"".join(line_html)}</div>')
        else:
            esc = html.escape(p)
            if p.endswith(":") and len(p) <= 32:
                html_parts.append(f'<p style="margin:0 0 6px 0;"><b>{esc}</b></p>')
            else:
                if ctx["customer"] in p:
                    esc = esc.replace(html.escape(ctx["customer"]), f"<b>{html.escape(ctx['customer'])}</b>", 1)
                if ctx["sr_no"] != "N/A" and ctx["sr_no"] in p:
                    esc = esc.replace(html.escape(ctx["sr_no"]), f"<b>{html.escape(ctx['sr_no'])}</b>", 1)
                html_parts.append(f'<p style="margin:0 0 14px 0;">{esc}</p>')

    banner_html = ""
    banner_text = ""
    if is_test_preview:
        banner_html = (
            '<div style="background:#fff4ee;border:1px solid #ffd5c2;padding:10px 14px;'
            'margin-bottom:16px;font-family:Arial,sans-serif;font-size:13px;color:#9a3412;border-radius:8px;">'
            "<b>TEST MODE REDIRECT (Not sent to store)</b><br>"
            f"<b>Branch:</b> {html.escape(ctx['branch'])} | <b>Claim ID:</b> {html.escape(ctx['claim_id'])} | <b>Category:</b> {html.escape(claim.get('category', ''))}<br>"
            f"<b>Intended To:</b> {html.escape(', '.join(claim.get('to_emails', [])))}<br>"
            f"<b>Intended CC:</b> {html.escape(', '.join(claim.get('cc_emails', [])) or '(none)')}"
            "</div>"
        )
        banner_text = (
            f"[TEST MODE REDIRECT]\nBranch: {ctx['branch']} | Claim ID: {ctx['claim_id']}\n"
            f"Intended To: {', '.join(claim.get('to_emails', []))}\n"
            f"Intended CC: {', '.join(claim.get('cc_emails', [])) or '(none)'}\n"
            f"----------------------------------------\n\n"
        )

    html_body = (
        f"{banner_html}"
        '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#222222;line-height:1.55;">'
        f'{"".join(html_parts)}'
        "</div>"
    )
    plain_body = f"{banner_text}{plain_core}"

    return {
        "subject": subject,
        "html_body": html_body,
        "plain_body": plain_body,
        "formatted_reason": reason_text,
        "template_name": tpl["name"],
    }


def send_email_transport(
    settings: dict,
    to_emails: list[str],
    cc_emails: list[str],
    subject: str,
    html_body: str,
    plain_body: str,
    attachments: list[dict] | None = None,
):
    valid_to, bad_to = extract_emails_with_invalid(", ".join(to_emails))
    valid_cc, bad_cc = extract_emails_with_invalid(", ".join(cc_emails))
    if bad_to or bad_cc:
        raise ValueError(f"Invalid email address detected: {', '.join(bad_to + bad_cc)}")
    if not valid_to:
        raise ValueError("Recipient 'To' email list is empty.")

    att_list = attachments or []
    sender_name = (settings.get("sender_name") or "").strip()
    relay_url = (settings.get("gmail_relay_url") or "").strip()

    if relay_url:
        relay_secret = (settings.get("gmail_relay_secret") or "myg-rejection-mailer-2026").strip()

        if att_list and not relay_attachment_verified.get(relay_url):
            try:
                probe = requests.post(
                    relay_url,
                    json={"secret": relay_secret, "action": "ping"},
                    timeout=20,
                )
                probe_json = probe.json() if probe.text.strip().startswith("{") else {}
            except Exception:
                probe_json = {}
            if probe_json.get("ok") and probe_json.get("supportsAttachments"):
                relay_attachment_verified[relay_url] = True
            else:
                raise ValueError(
                    "Your Gmail Relay script on script.google.com needs a quick 1-time update to send image attachments. "
                    "Open Settings -> Copy Relay Script -> paste in script.google.com -> Deploy -> Manage deployments -> Edit -> New version -> Deploy."
                )

        encoded_atts = []
        for att in att_list:
            raw_bytes = att.get("file_data")
            if raw_bytes:
                b64 = base64.b64encode(raw_bytes).decode("ascii")
                encoded_atts.append(
                    {
                        "filename": att.get("original_name") or "damage_photo.jpg",
                        "mimeType": att.get("mime_type") or "image/jpeg",
                        "data": b64,
                    }
                )

        payload = {
            "secret": relay_secret,
            "to": ", ".join(valid_to),
            "cc": ", ".join(valid_cc),
            "subject": subject,
            "htmlBody": html_body,
            "plainBody": plain_body,
            "senderName": sender_name,
        }
        if encoded_atts:
            payload["attachments"] = encoded_atts

        resp = requests.post(relay_url, json=payload, timeout=60 if encoded_atts else 35)
        text = resp.text.strip()
        if "accounts.google.com" in resp.url or text.lower().startswith(("<!doctype html", "<html")):
            raise ValueError(
                "Gmail Relay URL asked for Google Sign-In. Deploy the Web App with 'Who has access: Anyone'."
            )
        try:
            res_json = resp.json()
        except Exception:
            raise ValueError(f"Unexpected response from Gmail Relay: {text[:220]}")
        if not res_json.get("ok"):
            raise ValueError(f"Gmail Relay error: {res_json.get('error', 'Unknown error')}")
        return

    smtp_server = (settings.get("smtp_server") or "smtp.gmail.com").strip()
    smtp_port = int(settings.get("smtp_port") or 587)
    sender_email = (settings.get("sender_email") or "").strip()
    sender_password = (settings.get("sender_password") or "").replace(" ", "").strip()

    if not sender_email or not sender_password:
        raise ValueError(
            "Email sender is not configured yet. Open Settings and paste your Gmail Relay Web App URL "
            "(no App Password needed) OR set REJ_SENDER_PASSWORD in the environment."
        )

    alt = MIMEMultipart("alternative")
    alt.attach(MIMEText(plain_body, "plain", "utf-8"))
    alt.attach(MIMEText(html_body, "html", "utf-8"))

    if att_list:
        msg = MIMEMultipart("mixed")
        msg.attach(alt)
        for att in att_list:
            raw_bytes = att.get("file_data")
            if not raw_bytes:
                continue
            fname = att.get("original_name") or "damage_photo.jpg"
            mime_t = att.get("mime_type") or mimetypes.guess_type(fname)[0] or "application/octet-stream"
            maintype, _, subtype = mime_t.partition("/")
            part = MIMEBase(maintype or "application", subtype or "octet-stream")
            part.set_payload(raw_bytes)
            encoders.encode_base64(part)
            part.add_header("Content-Disposition", "attachment", filename=fname)
            msg.attach(part)
    else:
        msg = alt

    msg["From"] = formataddr((sender_name, sender_email)) if sender_name else sender_email
    msg["To"] = ", ".join(valid_to)
    if valid_cc:
        msg["Cc"] = ", ".join(valid_cc)
    msg["Subject"] = subject

    all_rcpts = dedupe_emails(valid_to + valid_cc)
    with smtplib.SMTP(smtp_server, smtp_port, timeout=45) as server:
        server.ehlo()
        server.starttls()
        server.ehlo()
        server.login(sender_email, sender_password)
        server.sendmail(sender_email, all_rcpts, msg.as_string())


# ============================================================================
# POST-SEND SYNC: UPDATE OG PORTAL (SETTLED DATE + REJECTED) & SHEET (CLOSED)
# ============================================================================

SHEET_UPDATE_CUTOFF_DATE = date(2026, 7, 9)


def _sync_portal_and_sheet_after_rejection(claim: dict, sent_to: list[str], sent_by: str = "") -> dict:
    """
    After a rejection email is successfully sent:
      1. Set `Claim Settled Date` in OG Portal (PostgreSQL `claims`) to Google Sheet Column J (`DATE`),
         set `Status` -> `Rejected`, `Complete (Yes/No)` -> `Yes`, and log a note in `Follow Up - Notes`.
      2. Invalidate OG Portal's in-memory claims cache so the update shows immediately.
      3. Update Google Sheet Column L (`STATUS`) -> `CLOSED` and Column AC (`Status`) -> `Rejected`
         via the existing Apps Script Web App (`WEB_APP_URL`).
    Never raises — failures are returned cleanly so an already-sent email is never marked failed.
    """
    rej_dt = parse_sheet_date(claim.get("rejection_date") or "")
    settled_date_iso = rej_dt.isoformat() if rej_dt else _ist_today().isoformat()

    raw_cid = str(claim.get("claim_id") or "").strip()
    if raw_cid.lower().startswith("#error"):
        raw_cid = ""
    raw_sr = str(claim.get("sr_no") or "").strip()
    if raw_sr.upper() == "N/A":
        raw_sr = ""

    portal_updated = False
    portal_detail = ""
    sheet_updated = False
    sheet_detail = ""

    target_claim_id = raw_cid
    effective_sr = raw_sr
    existing_sub_date = parse_sheet_date(claim.get("submitted_date") or "")
    existing_notes = ""
    found_in_pg = False

    # 1. Resolve matching claim in PostgreSQL `claims` and update Settled Date + Status = Rejected
    try:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                row = None
                if raw_cid:
                    cur.execute(
                        """
                        SELECT claim_id, sr_no, date, follow_up_notes
                        FROM claims
                        WHERE claim_id = %s
                        LIMIT 1;
                        """,
                        (raw_cid,),
                    )
                    row = cur.fetchone()
                if not row and raw_sr:
                    cur.execute(
                        """
                        SELECT claim_id, sr_no, date, follow_up_notes
                        FROM claims
                        WHERE TRIM(COALESCE(sr_no, '')) = %s
                        ORDER BY synced_at DESC
                        LIMIT 1;
                        """,
                        (raw_sr,),
                    )
                    row = cur.fetchone()
                if row:
                    found_in_pg = True
                    target_claim_id = _clean_pg_val(row.get("claim_id")) or target_claim_id
                    effective_sr = _clean_pg_val(row.get("sr_no")) or effective_sr
                    existing_notes = _clean_pg_val(row.get("follow_up_notes"))
                    db_dt = parse_sheet_date(_clean_pg_val(row.get("date")))
                    if db_dt:
                        existing_sub_date = db_dt
        finally:
            conn.close()

        if found_in_pg and target_claim_id:
            ts_note = _ist_now().strftime("%d-%m-%Y %I:%M %p")
            rcpt_str = ", ".join(sent_to) if sent_to else "store"
            actor = sent_by or "system"
            new_line = (
                f"[{ts_note}] Rejection email sent to {rcpt_str} (by {actor}). "
                f"Claim Settled Date -> {settled_date_iso}, Status -> Rejected, Sheet STATUS -> CLOSED."
            )
            old_hist = existing_notes
            if len(old_hist) > 40000:
                old_hist = "\n".join(old_hist.splitlines()[-200:])
            combined_notes = f"{old_hist}\n{new_line}" if old_hist.strip() else new_line

            pg_payload = {
                "Claim ID": target_claim_id,
                "Claim Settled Date": settled_date_iso,
                "Status": "Rejected",
                "Complete (Yes/No)": "Yes",
                "Follow Up - Notes": combined_notes,
                "Last Updated Timestamp": _ist_now_str(),
            }
            pg_res = upsert_claim_to_postgres(pg_payload, source="portal")
            if pg_res.get("success"):
                portal_updated = True
                portal_detail = f"Portal: Settled {settled_date_iso}, Status -> Rejected"
                if _portal_cache_invalidator:
                    try:
                        _portal_cache_invalidator()
                    except Exception:
                        pass
                logger.info(
                    f"[EMAIL_REJ_SYNC] Updated PostgreSQL claim {target_claim_id}: "
                    f"Claim Settled Date={settled_date_iso}, Status=Rejected, Complete=Yes"
                )
            else:
                portal_detail = f"Portal DB update failed ({pg_res.get('error')})"
                logger.warning(f"[EMAIL_REJ_SYNC] PG upsert failed for {target_claim_id}: {pg_res.get('error')}")
        else:
            portal_detail = "Claim not found in OG Portal DB"
            logger.warning(f"[EMAIL_REJ_SYNC] Could not match claim in PG claims (cid={raw_cid!r}, sr={raw_sr!r})")
    except Exception as pg_err:
        portal_detail = f"Portal DB error ({pg_err})"
        logger.error(f"[EMAIL_REJ_SYNC] PostgreSQL update error for {raw_cid or raw_sr}: {pg_err}", exc_info=True)

    # 2. Update Google Sheet Column L (`STATUS`) -> `CLOSED` and Column AC (`Status`) -> `Rejected`
    web_app_url = (os.environ.get("WEB_APP_URL") or "").strip()
    if not web_app_url:
        sheet_detail = "WEB_APP_URL not configured"
    elif existing_sub_date and existing_sub_date < SHEET_UPDATE_CUTOFF_DATE:
        sheet_detail = "Pre-cutoff claim skipped"
    elif not target_claim_id and not effective_sr:
        sheet_detail = "Missing Claim ID & SR No for sheet lookup"
    else:
        sheet_payload = {
            "STATUS": "CLOSED",
            "Status": "Rejected",
        }
        if target_claim_id:
            sheet_payload["Claim ID"] = target_claim_id
        if effective_sr:
            if effective_sr.startswith("CLM-"):
                sheet_payload["_legacy_sr_lookup"] = effective_sr
            else:
                sheet_payload["SR No"] = effective_sr

        try:
            logger.info(
                f"[EMAIL_REJ_SHEET] Posting STATUS='CLOSED' & Status='Rejected' to Sheet "
                f"for Claim ID={target_claim_id!r}, SR={effective_sr!r}"
            )
            resp = requests.post(web_app_url, json=sheet_payload, timeout=15)
            logger.info(f"[EMAIL_REJ_SHEET] Response: {resp.status_code} - {resp.text[:200]}")
            if resp.status_code in (200, 201, 202):
                try:
                    body = resp.json()
                    if body.get("status") in ("updated", "created"):
                        sheet_updated = True
                        row_num = body.get("row", "?")
                        sheet_detail = f"Sheet STATUS -> CLOSED (row {row_num})"
                    elif body.get("status") == "error":
                        sheet_detail = f"Sheet script error: {body.get('message', resp.text[:120])}"
                    else:
                        sheet_updated = True
                        sheet_detail = "Sheet STATUS -> CLOSED"
                except Exception:
                    sheet_updated = True
                    sheet_detail = "Sheet STATUS -> CLOSED"
            else:
                sheet_detail = f"Sheet HTTP {resp.status_code}"
        except Exception as sh_err:
            sheet_detail = f"Sheet sync error ({sh_err})"
            logger.error(f"[EMAIL_REJ_SHEET] Failed updating sheet for {target_claim_id or effective_sr}: {sh_err}")

    return {
        "settled_date": settled_date_iso,
        "portal_updated": portal_updated,
        "portal_detail": portal_detail,
        "sheet_updated": sheet_updated,
        "sheet_detail": sheet_detail,
    }


# ============================================================================
# EXECUTE SINGLE CLAIM SEND (Records Sent / Failed + Audit Log in PostgreSQL)
# ============================================================================


def execute_claim_send(
    claim: dict,
    settings: dict,
    sent_by: str = "system",
    test_override: bool = False,
    custom_to: list[str] | None = None,
    custom_cc: list[str] | None = None,
    custom_subject: str = "",
    custom_reason: str = "",
) -> dict:
    is_test = bool(test_override)
    to_list = custom_to if custom_to is not None else claim["to_emails"]
    cc_list = custom_cc if custom_cc is not None else claim["cc_emails"]
    to_lower = {e.lower() for e in to_list}
    cc_list = dedupe_emails([e for e in cc_list if e.lower() not in to_lower])

    working = dict(claim)
    working["to_emails"] = to_list
    working["cc_emails"] = cc_list

    pkg = render_claim_email(
        working,
        settings,
        is_test_preview=is_test,
        custom_subject=custom_subject,
        custom_reason=custom_reason,
    )

    if is_test:
        test_rcpt = (settings.get("test_recipient_email") or settings.get("sender_email") or "").strip()
        if not test_rcpt or not EMAIL_REGEX.match(test_rcpt):
            raise ValueError("Valid Test Recipient Email is required in Test Mode.")
        final_to = [test_rcpt]
        final_cc = []
    else:
        final_to = to_list
        final_cc = cc_list

    claim_attachments = get_claim_attachments(claim["dedup_key"], include_data=True)

    try:
        send_email_transport(
            settings,
            final_to,
            final_cc,
            pkg["subject"],
            pkg["html_body"],
            pkg["plain_body"],
            attachments=claim_attachments,
        )
        att_suffix = (
            f" (with {len(claim_attachments)} image{'s' if len(claim_attachments) != 1 else ''})"
            if claim_attachments
            else ""
        )
        status_label = "test_sent" if is_test else "sent"
        sync_res = None
        if not is_test:
            sync_res = _sync_portal_and_sheet_after_rejection(claim, final_to, sent_by=sent_by)

        effective_settled_date = (
            sync_res["settled_date"] if sync_res else (claim.get("rejection_date") or "")
        )
        record_sent_log(
            dedup_key=claim["dedup_key"],
            claim_id=claim["claim_id"],
            sr_no=claim["sr_no"],
            osid=claim["osid"],
            customer_name=claim["customer_name"],
            customer_mobile=claim.get("mobile", ""),
            settled_date=effective_settled_date,
            branch=claim["branch"],
            category=claim["category"],
            template_name=pkg["template_name"],
            recipients_to=", ".join(final_to),
            recipients_cc=", ".join(final_cc),
            subject=pkg["subject"],
            status=status_label,
            error_message="",
            sent_by=sent_by,
        )
        if not is_test:
            record_processed_claim(
                dedup_key=claim["dedup_key"],
                claim_id=claim["claim_id"],
                sr_no=claim["sr_no"],
                osid=claim["osid"],
                customer_name=claim["customer_name"],
                branch=claim["branch"],
                state="sent",
                recipients_to=", ".join(final_to),
                recipients_cc=", ".join(final_cc),
                subject=pkg["subject"],
                remarks=pkg["formatted_reason"],
                error_message="",
                template_name=pkg["template_name"],
                sent_by=sent_by,
            )

        sync_suffix = ""
        if sync_res:
            parts = [p for p in (sync_res.get("portal_detail"), sync_res.get("sheet_detail")) if p]
            if parts:
                sync_suffix = " · " + " · ".join(parts)

        return {
            "ok": True,
            "is_test": is_test,
            "to": final_to,
            "portal_sync": sync_res,
            "message": (
                f"Test email redirected to {final_to[0]} (Test Mode is ON)."
                if is_test
                else f"Email sent to {', '.join(final_to)}{att_suffix}{sync_suffix}"
            ),
        }
    except Exception as exc:
        err_msg = str(exc)
        record_sent_log(
            dedup_key=claim["dedup_key"],
            claim_id=claim["claim_id"],
            sr_no=claim["sr_no"],
            osid=claim["osid"],
            customer_name=claim["customer_name"],
            customer_mobile=claim.get("mobile", ""),
            settled_date=claim.get("rejection_date", ""),
            branch=claim["branch"],
            category=claim["category"],
            template_name=pkg["template_name"],
            recipients_to=", ".join(final_to),
            recipients_cc=", ".join(final_cc),
            subject=pkg["subject"],
            status="failed",
            error_message=err_msg,
            sent_by=sent_by,
        )
        if not is_test:
            record_processed_claim(
                dedup_key=claim["dedup_key"],
                claim_id=claim["claim_id"],
                sr_no=claim["sr_no"],
                osid=claim["osid"],
                customer_name=claim["customer_name"],
                branch=claim["branch"],
                state="failed",
                recipients_to=", ".join(final_to),
                recipients_cc=", ".join(final_cc),
                subject=pkg["subject"],
                remarks=pkg["formatted_reason"],
                error_message=err_msg,
                template_name=pkg["template_name"],
                sent_by=sent_by,
            )
        return {"ok": False, "error": err_msg}


# ============================================================================
# POSTGRESQL ENRICHMENT HELPERS (`claims` + `osid_data`)
# ============================================================================


def _extract_pg_onsitego_status(pg_row: dict) -> str:
    val = _clean_pg_val(pg_row.get("onsitego_status"))
    if val:
        return val
    for k, v in pg_row.items():
        kl = str(k).lower()
        if "onsitego" in kl and "status" in kl and "___" not in kl:
            cv = _clean_pg_val(v)
            if cv:
                return cv
    return ""


def _extract_pg_field(pg_row: dict, *keys: str) -> str:
    for k in keys:
        cv = _clean_pg_val(pg_row.get(k))
        if cv:
            return cv
    return ""


def _load_pg_claims_index() -> tuple[list[dict], dict[str, dict], dict[str, dict], dict[tuple[str, str], dict], bool]:
    """Fetch all claims from PostgreSQL `claims` table and index them for fast lookup."""
    try:
        rows = fetch_claims_from_postgres()
    except Exception as exc:
        logger.warning(f"[EMAIL_REJ] PostgreSQL claims fetch failed: {exc}")
        return [], {}, {}, {}, False

    by_cid: dict[str, dict] = {}
    by_sr: dict[str, dict] = {}
    by_mob_name: dict[tuple[str, str], dict] = {}

    for r in rows:
        cid = norm_key(_extract_pg_field(r, "Claim ID", "claim_id"))
        sr = norm_key(_extract_pg_field(r, "SR No", "sr_no"))
        mob = clean_mobile(_extract_pg_field(r, "Mobile Number", "mobile_number"))
        cname = norm_text(_extract_pg_field(r, "Customer Name", "customer_name"))
        if cid and cid not in by_cid:
            by_cid[cid] = r
        if sr and sr not in by_sr:
            by_sr[sr] = r
        if mob and cname and (mob, cname) not in by_mob_name:
            by_mob_name[(mob, cname)] = r

    return rows, by_cid, by_sr, by_mob_name, True


def _batch_lookup_osid_data(mobiles: set[str]) -> dict[str, list[dict]]:
    """Batch-query PostgreSQL `osid_data` table for a set of 10-digit mobile numbers."""
    clean_list = sorted({m for m in mobiles if len(m) == 10})
    if not clean_list:
        return {}
    by_mobile: dict[str, list[dict]] = defaultdict(list)
    try:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                # Query exact trimmed 10-digit strings + +91/91 variants cleanly
                query_vals = list(clean_list) + [f"91{m}" for m in clean_list] + [f"+91{m}" for m in clean_list]
                cur.execute(
                    """
                    SELECT TRIM(mobile_no) AS mobile_no, customer, invoice_no, model,
                           serial_no, osid, store_name, date, plan_type
                    FROM osid_data
                    WHERE TRIM(mobile_no) = ANY(%s)
                    ORDER BY date DESC;
                    """,
                    (query_vals,),
                )
                for r in cur.fetchall():
                    m10 = clean_mobile(r.get("mobile_no") or "")
                    if m10:
                        by_mobile[m10].append(dict(r))
        finally:
            conn.close()
    except Exception as exc:
        logger.warning(f"[EMAIL_REJ] Batch osid_data lookup skipped: {exc}")
    return dict(by_mobile)


def _pick_best_osid_record(
    records: list[dict],
    model: str,
    serial: str,
    branch: str,
) -> dict | None:
    """Pick the best matching `osid_data` record for a customer mobile without guessing blindly."""
    valid = [r for r in records if _clean_pg_val(r.get("osid"))]
    if not valid:
        return None
    unique_osids = {_clean_pg_val(r.get("osid")).upper() for r in valid}
    if len(unique_osids) == 1:
        return valid[0]

    norm_ser = norm_key(serial)
    model_tokens = {w for w in re.findall(r"[a-z0-9]{3,}", norm_text(model))}
    branch_key = strip_myg_prefix(norm_branch(branch))

    best_rec = None
    best_score = 0
    for r in valid:
        score = 0
        r_ser = norm_key(_clean_pg_val(r.get("serial_no")))
        if norm_ser and r_ser and norm_ser == r_ser:
            score += 10
        r_tokens = {w for w in re.findall(r"[a-z0-9]{3,}", norm_text(_clean_pg_val(r.get("model"))))}
        score += len(model_tokens & r_tokens) * 2
        r_branch = strip_myg_prefix(norm_branch(_clean_pg_val(r.get("store_name"))))
        if branch_key and r_branch and (branch_key in r_branch or r_branch in branch_key):
            score += 2
        if score > best_score:
            best_score = score
            best_rec = r

    return best_rec if best_score >= 2 else None


# ============================================================================
# HYBRID SYNC & EVALUATION ENGINE (Google Sheets + PostgreSQL `claims` + `osid_data`)
# ============================================================================


def sync_and_evaluate(auto_send_if_enabled: bool = False) -> dict:
    with sync_lock:
        latest_sync_state["syncing"] = True
        settings = load_settings()
        now_iso = _ist_now_str()
        today_date = _ist_today()

        try:
            trigger_set = {
                norm_text(s) for s in (settings.get("trigger_statuses") or "SR Rejected").split(",") if s.strip()
            }
            ignored_remarks = {
                norm_text(s) for s in (settings.get("ignored_remarks") or "").split(",") if s.strip()
            }
            ignored_remarks.add("")
            min_date_obj = parse_sheet_date(settings.get("min_submitted_date", "2026-11-01"))

            def _is_rejected_status(st_raw: str) -> bool:
                nst = norm_text(st_raw)
                return bool(nst and (nst in trigger_set or nst.endswith("sr rejected")))

            # --- 1. Fetch Main Google Sheet (Read-Only) ---
            sheet_ok = False
            sheet_err = None
            sheet_candidates: list[dict] = []

            if (settings.get("main_sheet_url") or "").strip():
                try:
                    main_headers, main_rows = fetch_sheet_table(
                        settings["main_sheet_url"],
                        settings["main_sheet_tab"],
                        label="Main Complaint Sheet",
                    )
                    if main_headers:
                        m_sr = find_header_idx(main_headers, MAIN_HEADER_ALIASES["sr_no"], False)
                        if (m_sr == -1 or m_sr > 5) and main_rows and re.match(r"^\d{6}-\d+", get_cell(main_rows[0], 0)):
                            m_sr = 0
                        m_sub_date = find_header_idx(main_headers, MAIN_HEADER_ALIASES["submitted_date"], False)
                        m_status_date = find_header_idx(main_headers, ["DATE", "Rejection Date", "Status Date"], False)
                        m_name = find_header_idx(main_headers, MAIN_HEADER_ALIASES["customer_name"], True, "Main Sheet (Customer Name)")
                        m_mob = find_header_idx(main_headers, MAIN_HEADER_ALIASES["mobile"], False)
                        m_br = find_header_idx(main_headers, MAIN_HEADER_ALIASES["branch"], False)
                        m_prod = find_header_idx(main_headers, MAIN_HEADER_ALIASES["product"], False)
                        m_rem = find_header_idx(main_headers, MAIN_HEADER_ALIASES["remarks"], True, "Main Sheet (REMARKS)")
                        m_stat = find_header_idx(main_headers, MAIN_HEADER_ALIASES["status"], True, "Main Sheet (ONSITEGO - STATUS)")
                        m_cid = find_header_idx(main_headers, MAIN_HEADER_ALIASES["claim_id"], False)
                        m_mail_sent = find_header_idx(main_headers, MAIN_HEADER_ALIASES["mail_sent_sheet"], False)
                        m_osid = find_header_idx(main_headers, MAIN_HEADER_ALIASES["osid"], False)
                        m_ser = find_header_idx(main_headers, MAIN_HEADER_ALIASES["serial"], False)
                        m_addr = find_header_idx(main_headers, MAIN_HEADER_ALIASES["address"], False)
                        m_plan = find_header_idx(main_headers, MAIN_HEADER_ALIASES["plan_type"], False)

                        for idx, r in enumerate(main_rows, start=2):
                            if not _is_rejected_status(get_cell(r, m_stat)):
                                continue
                            sheet_candidates.append(
                                {
                                    "row_number": idx,
                                    "source": "Sheet",
                                    "submitted_raw": get_cell(r, m_sub_date),
                                    "status_date_raw": get_cell(r, m_status_date),
                                    "claim_id": get_cell(r, m_cid),
                                    "sr_no": get_cell(r, m_sr),
                                    "customer_name": get_cell(r, m_name),
                                    "mobile": get_cell(r, m_mob),
                                    "branch": get_cell(r, m_br),
                                    "product": get_cell(r, m_prod),
                                    "osid": get_cell(r, m_osid),
                                    "serial": get_cell(r, m_ser),
                                    "address": get_cell(r, m_addr),
                                    "plan_type": get_cell(r, m_plan),
                                    "mail_sent_sheet": norm_text(get_cell(r, m_mail_sent)),
                                    "remarks": get_cell(r, m_rem),
                                }
                            )
                        sheet_ok = True
                except Exception as exc:
                    sheet_err = str(exc)
                    logger.warning(f"[EMAIL_REJ] Google Sheet read failed (falling back to PostgreSQL): {exc}")

            # --- 2. Optional Second Details Google Sheet ---
            details_by_cid: dict[str, dict] = {}
            details_by_sr: dict[str, dict] = {}
            details_url = (settings.get("details_sheet_url") or "").strip()
            if details_url:
                try:
                    det_headers, det_rows = fetch_sheet_table(
                        details_url, settings["details_sheet_tab"], label="Second Details Sheet"
                    )
                    if det_headers:
                        d_cid = find_header_idx(det_headers, DETAILS_HEADER_ALIASES["claim_id"], False)
                        d_sr = find_header_idx(det_headers, DETAILS_HEADER_ALIASES["sr_no"], False)
                        d_name = find_header_idx(det_headers, DETAILS_HEADER_ALIASES["customer_name"], False)
                        d_mob = find_header_idx(det_headers, DETAILS_HEADER_ALIASES["mobile"], False)
                        d_osid = find_header_idx(det_headers, DETAILS_HEADER_ALIASES["osid"], False)
                        d_plan = find_header_idx(det_headers, DETAILS_HEADER_ALIASES["plan_type"], False)
                        d_addr = find_header_idx(det_headers, DETAILS_HEADER_ALIASES["address"], False)
                        d_mod = find_header_idx(det_headers, DETAILS_HEADER_ALIASES["model"], False)
                        d_ser = find_header_idx(det_headers, DETAILS_HEADER_ALIASES["serial"], False)
                        d_br = find_header_idx(det_headers, DETAILS_HEADER_ALIASES["branch"], False)
                        for r in det_rows:
                            rec = {
                                "claim_id": get_cell(r, d_cid),
                                "sr_no": get_cell(r, d_sr),
                                "customer_name": get_cell(r, d_name),
                                "mobile": get_cell(r, d_mob),
                                "osid": get_cell(r, d_osid),
                                "plan_type": get_cell(r, d_plan),
                                "address": get_cell(r, d_addr),
                                "model": get_cell(r, d_mod),
                                "serial": get_cell(r, d_ser),
                                "branch": get_cell(r, d_br),
                            }
                            if rec["claim_id"]:
                                details_by_cid[norm_key(rec["claim_id"])] = rec
                            if rec["sr_no"]:
                                details_by_sr[norm_key(rec["sr_no"])] = rec
                except Exception as exc:
                    logger.warning(f"[EMAIL_REJ] Optional Details Sheet skipped: {exc}")

            # --- 3. Pull & Index OG Portal PostgreSQL `claims` Table ---
            pg_rows, pg_by_cid, pg_by_sr, pg_by_mob_name, pg_ok = _load_pg_claims_index()
            if not sheet_ok and not pg_ok:
                raise ValueError(sheet_err or "Could not fetch claims from Google Sheet or PostgreSQL.")

            # Track identifiers already present from Google Sheet so PG merge never creates duplicates
            seen_cids: set[str] = set()
            seen_srs: set[str] = set()
            seen_mob_names: set[tuple[str, str]] = set()
            for cand in sheet_candidates:
                c_cid = norm_key(cand["claim_id"])
                c_sr = norm_key(cand["sr_no"])
                c_mob = clean_mobile(cand["mobile"])
                c_name = norm_text(cand["customer_name"])
                if c_cid and not c_cid.startswith("#error"):
                    seen_cids.add(c_cid)
                if c_sr:
                    seen_srs.add(c_sr)
                if c_mob and c_name:
                    seen_mob_names.add((c_mob, c_name))

            # Merge any SR Rejected rows that exist in PostgreSQL `claims` but weren't in the Google Sheet
            next_pg_row_num = max((c["row_number"] for c in sheet_candidates), default=1) + 1
            for r in pg_rows:
                osg_st = _extract_pg_onsitego_status(r)
                if not _is_rejected_status(osg_st):
                    continue
                pg_cid = _extract_pg_field(r, "Claim ID", "claim_id")
                pg_sr = _extract_pg_field(r, "SR No", "sr_no")
                pg_mob = _extract_pg_field(r, "Mobile Number", "mobile_number")
                pg_name = _extract_pg_field(r, "Customer Name", "customer_name")

                k_cid = norm_key(pg_cid)
                k_sr = norm_key(pg_sr)
                k_mn = (clean_mobile(pg_mob), norm_text(pg_name))
                if (k_cid and k_cid in seen_cids) or (k_sr and k_sr in seen_srs) or (k_mn[0] and k_mn[1] and k_mn in seen_mob_names):
                    continue

                if k_cid:
                    seen_cids.add(k_cid)
                if k_sr:
                    seen_srs.add(k_sr)
                if k_mn[0] and k_mn[1]:
                    seen_mob_names.add(k_mn)

                sheet_candidates.append(
                    {
                        "row_number": next_pg_row_num,
                        "source": "PostgreSQL",
                        "submitted_raw": _extract_pg_field(r, "Date", "date"),
                        "status_date_raw": _extract_pg_field(r, "Claim Settled Date", "claim_settled_date"),
                        "claim_id": pg_cid,
                        "sr_no": pg_sr,
                        "customer_name": pg_name,
                        "mobile": clean_mobile(pg_mob) or pg_mob,
                        "branch": _extract_pg_field(r, "Branch", "branch"),
                        "product": _extract_pg_field(r, "Model", "model", "Product", "product"),
                        "osid": _extract_pg_field(r, "OSID", "osid"),
                        "serial": _extract_pg_field(r, "Serial Number", "serial_number"),
                        "address": _extract_pg_field(r, "Address", "address"),
                        "plan_type": _extract_pg_field(r, "Plan Type", "plan_type"),
                        "mail_sent_sheet": norm_text(_extract_pg_field(r, "Mail Sent To Store (Yes/No)", "mail_sent_to_store_yes_no")),
                        "remarks": _extract_pg_field(r, "Remarks", "remarks"),
                    }
                )
                next_pg_row_num += 1

            # --- 4. Enrich every candidate with PostgreSQL `claims` + Batch `osid_data` ---
            store_map = load_store_email_lookup(settings)
            category_rules = load_category_rules()
            overrides_map = load_claim_overrides()
            processed_map = get_processed_claims_map()
            attachments_map = get_all_attachments_map()

            always_to = extract_emails(settings.get("always_to_emails", ""))
            always_cc = extract_emails(settings.get("always_cc_emails", ""))

            # First pass: apply cutoff date and enrich from PG `claims`, collect mobiles needing `osid_data`
            filtered_candidates = []
            mobiles_for_osid: set[str] = set()
            pg_enriched_count = 0

            for cand in sheet_candidates:
                sub_date_obj = parse_sheet_date(cand["submitted_raw"])
                rej_date_obj = parse_sheet_date(cand["status_date_raw"])
                row_date = sub_date_obj or rej_date_obj
                if min_date_obj and (not row_date or row_date < min_date_obj):
                    continue

                clean_cid = norm_key(cand["claim_id"])
                clean_sr = norm_key(cand["sr_no"])
                has_valid_cid = bool(clean_cid and not clean_cid.startswith("#error"))
                mob10 = clean_mobile(cand["mobile"])
                cname_norm = norm_text(cand["customer_name"])

                pg_match = (
                    (pg_by_cid.get(clean_cid) if has_valid_cid else None)
                    or (pg_by_sr.get(clean_sr) if clean_sr else None)
                    or (pg_by_mob_name.get((mob10, cname_norm)) if (mob10 and cname_norm) else None)
                )

                pg_touched = cand["source"] == "PostgreSQL"
                if pg_match and cand["source"] == "Sheet":
                    for field_key, pg_keys in [
                        ("claim_id", ("Claim ID", "claim_id")),
                        ("sr_no", ("SR No", "sr_no")),
                        ("osid", ("OSID", "osid")),
                        ("serial", ("Serial Number", "serial_number")),
                        ("address", ("Address", "address")),
                        ("product", ("Model", "model", "Product", "product")),
                        ("branch", ("Branch", "branch")),
                        ("mobile", ("Mobile Number", "mobile_number")),
                        ("remarks", ("Remarks", "remarks")),
                    ]:
                        if not cand[field_key]:
                            pg_v = _extract_pg_field(pg_match, *pg_keys)
                            if pg_v:
                                cand[field_key] = clean_mobile(pg_v) if field_key == "mobile" else pg_v
                                pg_touched = True
                    if not cand["mail_sent_sheet"]:
                        pg_ms = norm_text(_extract_pg_field(pg_match, "Mail Sent To Store (Yes/No)", "mail_sent_to_store_yes_no"))
                        if pg_ms:
                            cand["mail_sent_sheet"] = pg_ms

                cand["_sub_date_obj"] = sub_date_obj
                cand["_rej_date_obj"] = rej_date_obj
                cand["_pg_touched"] = pg_touched

                mob10 = clean_mobile(cand["mobile"])
                if mob10 and (not cand["osid"] or not cand["serial"] or not cand["plan_type"]):
                    mobiles_for_osid.add(mob10)

                filtered_candidates.append(cand)

            osid_by_mobile = _batch_lookup_osid_data(mobiles_for_osid) if pg_ok else {}

            items = []
            counts = {
                "total_rejected": 0,
                "ready_to_send": 0,
                "waiting_info": 0,
                "sent": 0,
                "skipped": 0,
                "failed": 0,
            }

            for cand in filtered_candidates:
                counts["total_rejected"] += 1
                idx = cand["row_number"]
                sub_date_obj = cand["_sub_date_obj"]
                rej_date_obj = cand["_rej_date_obj"]
                submitted_raw = cand["submitted_raw"]
                status_date_raw = cand["status_date_raw"]

                claim_id = cand["claim_id"]
                sr_no = cand["sr_no"]
                cust_name_main = cand["customer_name"]
                mob_main = cand["mobile"]
                br_main = cand["branch"]
                prod_main = cand["product"]
                osid_main = cand["osid"]
                ser_main = cand["serial"]
                addr_main = cand["address"]
                plan_main = cand["plan_type"]
                mail_sent_sheet = cand["mail_sent_sheet"]
                remarks = cand["remarks"]

                clean_cid = norm_key(claim_id)
                clean_sr = norm_key(sr_no)
                has_valid_cid = bool(clean_cid and not clean_cid.startswith("#error"))

                if has_valid_cid and clean_sr:
                    dedup_key = f"cid:{clean_cid}|sr:{clean_sr}"
                    legacy_key = f"cid:{clean_cid}"
                elif has_valid_cid:
                    dedup_key = f"cid:{clean_cid}"
                    legacy_key = dedup_key
                else:
                    dedup_key = f"sr:{clean_sr or f'row-{idx}'}|osid:{norm_key(osid_main or f'row-{idx}')}"
                    legacy_key = dedup_key

                detail = (details_by_cid.get(clean_cid) if has_valid_cid else None) or (
                    details_by_sr.get(clean_sr) if clean_sr else None
                )

                # PostgreSQL `osid_data` lookup if OSID / Serial / Plan Type still missing
                mob10 = clean_mobile(mob_main or (detail["mobile"] if detail else ""))
                osid_rec = None
                if mob10 and mob10 in osid_by_mobile:
                    osid_rec = _pick_best_osid_record(
                        osid_by_mobile[mob10],
                        prod_main or (detail["model"] if detail else ""),
                        ser_main or (detail["serial"] if detail else ""),
                        br_main or (detail["branch"] if detail else ""),
                    )

                ov = overrides_map.get(dedup_key) or overrides_map.get(legacy_key)
                osid_override = (ov["osid"] if ov else "").strip()

                pg_osid = _clean_pg_val(osid_rec.get("osid")) if osid_rec else ""
                pg_serial = _clean_pg_val(osid_rec.get("serial_no")) if osid_rec else ""
                pg_plan = _clean_pg_val(osid_rec.get("plan_type")) if osid_rec else ""
                pg_model = _clean_pg_val(osid_rec.get("model")) if osid_rec else ""

                enriched_here = bool(cand["_pg_touched"] or (not osid_main and pg_osid))
                if enriched_here:
                    pg_enriched_count += 1

                customer_name = cust_name_main or (detail["customer_name"] if detail else "") or "Customer"
                final_sr = sr_no or (detail["sr_no"] if detail else "") or "N/A"
                mobile = mob_main or (detail["mobile"] if detail else "") or "N/A"
                osid = osid_main or osid_override or (detail["osid"] if detail else "") or pg_osid or ""
                osid_from_override = bool(not osid_main and osid_override)
                plan_type = plan_main or (detail["plan_type"] if detail else "") or pg_plan or settings.get("default_plan_type", "HAEW")
                address = clean_leading_colon(addr_main or (detail["address"] if detail else ""))
                model = prod_main or (detail["model"] if detail else "") or pg_model or "N/A"
                serial = ser_main or (detail["serial"] if detail else "") or pg_serial or "N/A"
                branch = br_main or (detail["branch"] if detail else "") or ""

                category = classify_rejection_category(remarks)
                cat_extra_cc = extract_emails(category_rules.get(category, ""))

                routing = lookup_branch_routing(branch, store_map) if branch else {"to": [], "cc": [], "invalid": [], "rbm": "", "bdm": ""}
                store_emails = routing["to"]
                branch_cc = routing["cc"]
                to_emails = dedupe_emails(store_emails + always_to)
                to_lower = {e.lower() for e in to_emails}
                cc_emails = dedupe_emails([e for e in (branch_cc + cat_extra_cc + always_cc) if e.lower() not in to_lower])

                missing_reasons = []
                if norm_text(remarks) in ignored_remarks:
                    missing_reasons.append(f'REMARKS blank/placeholder ("{remarks or "empty"}")')
                if not osid:
                    missing_reasons.append("Blank OSID — enter inline below")
                if not branch:
                    missing_reasons.append("Branch is blank")
                elif not store_emails:
                    missing_reasons.append(f'No store email mapped for "{branch}"')
                if routing.get("invalid"):
                    missing_reasons.append(f"Invalid email format in branch mapping: {', '.join(routing['invalid'])}")

                proc = processed_map.get(dedup_key) or processed_map.get(legacy_key)
                proc_state = proc["state"] if proc else None
                if not proc_state and mail_sent_sheet in ("yes", "sent", "true"):
                    proc_state = "sent"

                age_anchor = rej_date_obj or sub_date_obj
                age_days = max(0, (today_date - age_anchor).days) if age_anchor else 0

                is_done = proc_state in ("sent", "skipped_historical", "skipped_manual")
                effective_state = (
                    proc_state
                    if proc_state in ("sent", "skipped_historical", "skipped_manual", "failed")
                    else ("ready" if len(missing_reasons) == 0 else "waiting")
                )

                claim_item = {
                    "row_number": idx,
                    "source": cand["source"],
                    "submitted_date": sub_date_obj.isoformat() if sub_date_obj else submitted_raw,
                    "rejection_date": rej_date_obj.isoformat() if rej_date_obj else status_date_raw,
                    "age_days": age_days,
                    "dedup_key": dedup_key,
                    "claim_id": claim_id,
                    "sr_no": final_sr,
                    "customer_name": customer_name,
                    "mobile": mobile,
                    "remarks": remarks,
                    "formatted_reason": format_rejection_reason(remarks),
                    "category": category,
                    "osid": osid,
                    "osid_missing": not bool(osid),
                    "osid_from_override": osid_from_override,
                    "plan_type": plan_type,
                    "address": address,
                    "model": model,
                    "serial": serial,
                    "branch": branch,
                    "rbm": routing.get("rbm", ""),
                    "bdm": routing.get("bdm", ""),
                    "store_emails": store_emails,
                    "to_emails": to_emails,
                    "cc_emails": cc_emails,
                    "missing_reasons": missing_reasons,
                    "ready": len(missing_reasons) == 0,
                    "state": effective_state,
                    "error_message": (proc.get("error_message") or "") if proc and proc_state == "failed" else "",
                    "processed_at": proc["processed_at"] if proc else None,
                    "sent_by": proc.get("sent_by", "") if proc else "",
                    "attachments": attachments_map.get(dedup_key, []),
                }

                if auto_send_if_enabled and settings["auto_send_enabled"] and not is_done and claim_item["ready"] and effective_state != "failed":
                    res = execute_claim_send(claim_item, settings, sent_by="auto-poller")
                    if res["ok"] and not res.get("is_test"):
                        claim_item["state"] = "sent"
                        claim_item["processed_at"] = _ist_now_str()
                    elif not res["ok"]:
                        claim_item["state"] = "failed"
                        claim_item["error_message"] = res.get("error", "")

                st = claim_item["state"]
                if st == "sent":
                    counts["sent"] += 1
                elif st == "failed":
                    counts["failed"] += 1
                elif st in ("skipped_historical", "skipped_manual"):
                    counts["skipped"] += 1
                elif claim_item["ready"]:
                    counts["ready_to_send"] += 1
                else:
                    counts["waiting_info"] += 1

                items.append(claim_item)

            order_rank = {"failed": 0, "ready": 1, "waiting": 2, "sent": 3, "skipped_manual": 4, "skipped_historical": 5}
            items.sort(key=lambda x: (order_rank.get(x["state"], 9), -x["row_number"]))

            sources_parts = []
            if sheet_ok:
                sources_parts.append("Google Sheet")
            if pg_ok:
                sources_parts.append("PostgreSQL")
            latest_sync_state["last_sync_at"] = now_iso
            latest_sync_state["last_error"] = None
            latest_sync_state["last_warning"] = f"Google Sheet unavailable ({sheet_err}); loaded from PostgreSQL." if (not sheet_ok and pg_ok and sheet_err) else None
            latest_sync_state["sources"] = " + ".join(sources_parts)
            latest_sync_state["pg_enriched_count"] = pg_enriched_count
            latest_sync_state["items"] = items
            latest_sync_state["counts"] = counts
            return latest_sync_state
        except Exception as exc:
            logger.error(f"[EMAIL_REJ] Sync failed: {exc}", exc_info=True)
            latest_sync_state["last_sync_at"] = now_iso
            latest_sync_state["last_error"] = str(exc)
            return latest_sync_state
        finally:
            latest_sync_state["syncing"] = False


def background_auto_sync_loop():
    while True:
        try:
            settings = load_settings()
            mins = max(1, int(settings.get("auto_sync_interval_minutes", 10)))
        except Exception:
            mins = 10
        time.sleep(mins * 60)
        try:
            settings = load_settings()
            sync_and_evaluate(auto_send_if_enabled=bool(settings.get("auto_send_enabled")))
        except Exception:
            pass


_worker_bg_lock = threading.Lock()
_worker_bg_pid = None


def ensure_worker_threads():
    global _worker_bg_pid
    pid = os.getpid()
    if _worker_bg_pid == pid:
        return
    with _worker_bg_lock:
        if _worker_bg_pid == pid:
            return
        _worker_bg_pid = pid
        if not latest_sync_state["syncing"] and not latest_sync_state["last_sync_at"]:
            threading.Thread(target=sync_and_evaluate, daemon=True).start()
        threading.Thread(target=background_auto_sync_loop, daemon=True).start()


# ============================================================================
# BLUEPRINT ROUTES (All mounted under `/email-rejection`)
# ============================================================================


@email_rej_bp.route("", strict_slashes=False)
@email_rej_bp.route("/")
@rej_login_required(roles=("admin",))
def index():
    init_rej_db()
    ensure_worker_threads()
    return render_template("email_rejection.html", user=current_user())


@email_rej_bp.route("/api/state", methods=["GET"])
@rej_login_required(roles=("admin",))
def api_state():
    init_rej_db()
    ensure_worker_threads()
    settings = load_settings()
    safe_settings = dict(settings)
    safe_settings["has_sender_configured"] = bool(settings.get("env_password_configured") or settings.get("gmail_relay_url"))
    safe_settings["sender_password"] = ""

    with queue_lock:
        active_jobs = [
            {
                "job_id": jid,
                "count": len(j["claims"]),
                "status": j["status"],
                "execute_at": j["execute_at"],
                "summary": j["summary"],
            }
            for jid, j in pending_send_jobs.items()
            if j["status"] in ("queued", "sending")
        ]

    return jsonify(
        {
            "user": current_user(),
            "settings": safe_settings,
            "sync": latest_sync_state,
            "pending_jobs": active_jobs,
        }
    )


@email_rej_bp.route("/healthz", methods=["GET"])
def healthz():
    return jsonify(
        {
            "ok": True,
            "pid": os.getpid(),
            "syncing": latest_sync_state["syncing"],
            "last_sync_at": latest_sync_state["last_sync_at"],
            "sources": latest_sync_state.get("sources", ""),
            "items": len(latest_sync_state["items"]),
            "last_error": latest_sync_state["last_error"],
        }
    )


@email_rej_bp.route("/api/settings", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_save_settings():
    payload = request.get_json(force=True) or {}
    payload.pop("sender_password", None)
    prev = load_settings()
    save_settings(payload)
    relay_attachment_verified.clear()
    updated = load_settings()

    sheet_changed = any(
        (updated.get(k) or "") != (prev.get(k) or "")
        for k in ("main_sheet_url", "details_sheet_url", "min_submitted_date", "always_cc_emails")
    )
    if (sheet_changed or not latest_sync_state.get("last_sync_at")) and not latest_sync_state.get("syncing"):
        threading.Thread(target=sync_and_evaluate, kwargs={"auto_send_if_enabled": False}, daemon=True).start()

    safe_settings = dict(updated)
    safe_settings["has_sender_configured"] = bool(updated.get("env_password_configured") or updated.get("gmail_relay_url"))
    safe_settings["sender_password"] = ""
    return jsonify({"ok": True, "settings": safe_settings, "sync": latest_sync_state})


@email_rej_bp.route("/api/quick-toggle", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_quick_toggle():
    payload = request.get_json(force=True) or {}
    allowed = {}
    if "dry_run" in payload:
        allowed["dry_run"] = bool(payload["dry_run"])
    if "auto_send_enabled" in payload:
        allowed["auto_send_enabled"] = bool(payload["auto_send_enabled"])
    save_settings(allowed)
    return jsonify({"ok": True, "settings": allowed})


@email_rej_bp.route("/api/sync", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_sync():
    state = sync_and_evaluate(auto_send_if_enabled=False)
    return jsonify({"ok": state["last_error"] is None, "sync": state})


@email_rej_bp.route("/api/override-osid", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_override_osid():
    body = request.get_json(force=True) or {}
    dedup_key = (body.get("dedup_key") or "").strip()
    osid = (body.get("osid") or "").strip().upper()
    if not dedup_key or not osid:
        return jsonify({"ok": False, "error": "Please enter a valid OSID."}), 400
    if len(osid) < 6:
        return jsonify({"ok": False, "error": "OSID looks too short (e.g. 3F20000019044243)."}), 400
    user = current_user()
    save_claim_override(dedup_key, osid, updated_by=user["username"])
    sync_and_evaluate(auto_send_if_enabled=False)
    return jsonify({"ok": True, "sync": latest_sync_state})


@email_rej_bp.route("/api/preview", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_preview():
    body = request.get_json(force=True) or {}
    dedup_key = body.get("dedup_key")
    claim = next((i for i in latest_sync_state["items"] if i["dedup_key"] == dedup_key), None)
    if not claim:
        return jsonify({"ok": False, "error": "Claim not found. Click Sync first."}), 404
    settings = load_settings()
    pkg = render_claim_email(
        claim,
        settings,
        is_test_preview=bool(settings.get("dry_run")),
        custom_subject=str(body.get("custom_subject") or ""),
        custom_reason=str(body.get("custom_reason") or ""),
    )
    return jsonify(
        {
            "ok": True,
            "subject": pkg["subject"],
            "html_body": pkg["html_body"],
            "to": claim["to_emails"],
            "cc": claim["cc_emails"],
            "formatted_reason": pkg["formatted_reason"],
            "raw_remarks": claim["remarks"],
            "category": claim["category"],
            "missing_reasons": claim["missing_reasons"],
            "is_test_mode": bool(settings.get("dry_run")),
            "attachments": get_claim_attachments(dedup_key, include_data=False),
        }
    )


@email_rej_bp.route("/api/attachments", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_upload_attachments():
    init_rej_db()
    dedup_key = (request.form.get("dedup_key") or "").strip()
    if not dedup_key:
        return jsonify({"ok": False, "error": "Missing claim identifier."}), 400

    files = request.files.getlist("files") or request.files.getlist("file")
    files = [f for f in files if f and f.filename]
    if not files:
        return jsonify({"ok": False, "error": "Please select at least one image file."}), 400

    existing = get_claim_attachments(dedup_key, include_data=False)
    if len(existing) + len(files) > MAX_ATTACHMENTS_PER_CLAIM:
        return jsonify({"ok": False, "error": f"Maximum {MAX_ATTACHMENTS_PER_CLAIM} images allowed per claim."}), 400

    running_total = sum(a["size_bytes"] for a in existing)
    user = current_user()
    now_str = _ist_now_str()
    saved_records = []

    for f in files:
        raw_name = secure_filename(f.filename) or "damage_photo.jpg"
        ext = os.path.splitext(raw_name)[1].lower()
        mime_t = (f.mimetype or mimetypes.guess_type(raw_name)[0] or "").lower()
        if not ext and mime_t.startswith("image/"):
            guessed_ext = mimetypes.guess_extension(mime_t) or ".jpg"
            ext = ".jpg" if guessed_ext == ".jpe" else guessed_ext
            raw_name = raw_name + ext

        if ext not in ALLOWED_IMAGE_EXTS and not mime_t.startswith("image/"):
            return jsonify({"ok": False, "error": f"Unsupported file '{raw_name}'. Please upload image files (JPG, PNG, WEBP, GIF)."}), 400

        data = f.read()
        if not data:
            return jsonify({"ok": False, "error": f"File '{raw_name}' is empty."}), 400
        if len(data) > MAX_ATTACHMENT_BYTES:
            return jsonify({"ok": False, "error": f"Image '{raw_name}' exceeds 8 MB limit."}), 400
        if running_total + len(data) > MAX_TOTAL_ATTACHMENT_BYTES:
            return jsonify({"ok": False, "error": "Total attachments for this email exceed 18 MB limit."}), 400

        running_total += len(data)
        stored_name = f"{uuid.uuid4().hex}{ext or '.jpg'}"
        final_mime = mime_t if mime_t.startswith("image/") else (mimetypes.guess_type(raw_name)[0] or "image/jpeg")
        saved_records.append(
            (dedup_key, raw_name, stored_name, final_mime, len(data), psycopg2.Binary(data), user["username"], now_str)
        )

    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor() as cur:
                cur.executemany(
                    """
                    INSERT INTO rej_claim_attachments (
                        dedup_key, original_name, stored_name, mime_type, size_bytes, file_data, uploaded_by, created_at
                    ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s);
                    """,
                    saved_records,
                )
            conn.commit()
        finally:
            conn.close()

    atts = _refresh_claim_attachments_in_state(dedup_key)
    return jsonify({"ok": True, "attachments": atts})


@email_rej_bp.route("/api/attachments/<int:att_id>", methods=["GET", "DELETE"])
@rej_login_required(roles=("admin",))
def api_attachment_item(att_id: int):
    init_rej_db()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute("SELECT * FROM rej_claim_attachments WHERE id = %s;", (att_id,))
                row = cur.fetchone()
                if not row:
                    return jsonify({"ok": False, "error": "Attachment not found."}), 404
                rec = dict(row)
                if request.method == "DELETE":
                    cur.execute("DELETE FROM rej_claim_attachments WHERE id = %s;", (att_id,))
            if request.method == "DELETE":
                conn.commit()
        finally:
            conn.close()

    if request.method == "DELETE":
        atts = _refresh_claim_attachments_in_state(rec["dedup_key"])
        return jsonify({"ok": True, "attachments": atts})

    raw_bytes = rec.get("file_data")
    if not raw_bytes:
        return jsonify({"ok": False, "error": "Attachment binary data missing."}), 404
    return send_file(
        io.BytesIO(bytes(raw_bytes)),
        mimetype=rec["mime_type"],
        download_name=rec["original_name"],
    )


# ============================================================================
# 10-SECOND UNDOABLE SEND QUEUE
# ============================================================================


def _run_queued_job(job_id: str):
    with queue_lock:
        job = pending_send_jobs.get(job_id)
        if not job or job["status"] != "queued":
            return
        job["status"] = "sending"

    settings = load_settings()
    results = []
    for entry in job["claims"]:
        claim = entry["claim"]
        res = execute_claim_send(
            claim=claim,
            settings=settings,
            sent_by=job["sent_by"],
            test_override=job["test_only"],
            custom_to=entry.get("custom_to"),
            custom_cc=entry.get("custom_cc"),
            custom_subject=entry.get("custom_subject", ""),
            custom_reason=entry.get("custom_reason", ""),
        )
        results.append(
            {
                "customer": claim["customer_name"],
                "branch": claim["branch"],
                "ok": res["ok"],
                "message": res.get("message") or res.get("error", ""),
            }
        )
        with queue_lock:
            job["done_count"] += 1
            job["results"] = results

    sync_and_evaluate(auto_send_if_enabled=False)
    with queue_lock:
        job["status"] = "completed"


@email_rej_bp.route("/api/queue-send", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_queue_send():
    body = request.get_json(force=True) or {}
    dedup_keys = body.get("dedup_keys") or ([] if not body.get("dedup_key") else [body.get("dedup_key")])
    test_only = bool(body.get("test_only", False))
    immediate = bool(body.get("immediate", False))

    if not dedup_keys:
        return jsonify({"ok": False, "error": "No claims selected to send."}), 400

    settings = load_settings()
    user = current_user()
    item_map = {i["dedup_key"]: i for i in latest_sync_state["items"]}
    entries = []

    for dk in dedup_keys:
        claim = item_map.get(dk)
        if not claim:
            continue
        custom_to = None
        custom_cc = None
        if len(dedup_keys) == 1:
            if body.get("custom_to") is not None:
                v_to, bad_to = extract_emails_with_invalid(body.get("custom_to", ""))
                if bad_to:
                    return jsonify({"ok": False, "error": f"Invalid To email(s): {', '.join(bad_to)}"}), 400
                custom_to = v_to
            if body.get("custom_cc") is not None:
                v_cc, bad_cc = extract_emails_with_invalid(body.get("custom_cc", ""))
                if bad_cc:
                    return jsonify({"ok": False, "error": f"Invalid CC email(s): {', '.join(bad_cc)}"}), 400
                custom_cc = v_cc

        eff_to = custom_to if custom_to is not None else claim["to_emails"]
        if not test_only and not settings.get("dry_run") and not eff_to:
            return jsonify({"ok": False, "error": f"No valid store email for {claim['customer_name']} ({claim['branch']})."}), 400
        if not test_only and not claim["osid"]:
            return jsonify({"ok": False, "error": f"OSID missing for {claim['customer_name']}. Enter OSID inline first."}), 400

        entries.append(
            {
                "claim": claim,
                "custom_to": custom_to,
                "custom_cc": custom_cc,
                "custom_subject": (body.get("custom_subject") or "").strip() if len(dedup_keys) == 1 else "",
                "custom_reason": (body.get("custom_reason") or "").strip() if len(dedup_keys) == 1 else "",
            }
        )

    if not entries:
        return jsonify({"ok": False, "error": "No valid claims found in queue."}), 404

    delay_sec = 0 if (immediate or test_only) else max(3, int(settings.get("undo_delay_seconds", 10)))
    job_id = str(uuid.uuid4())[:10]
    branches = sorted({e["claim"]["branch"] for e in entries if e["claim"]["branch"]})
    summary = (
        f"{entries[0]['claim']['customer_name']} ({entries[0]['claim']['branch']})"
        if len(entries) == 1
        else f"{len(entries)} emails across {len(branches)} branch(es)"
    )

    job = {
        "job_id": job_id,
        "claims": entries,
        "total": len(entries),
        "done_count": 0,
        "status": "queued",
        "sent_by": user["username"],
        "test_only": test_only,
        "summary": summary,
        "results": [],
        "execute_at": time.time() + delay_sec,
        "timer": None,
    }

    with queue_lock:
        pending_send_jobs[job_id] = job
        if delay_sec > 0:
            timer = threading.Timer(delay_sec, _run_queued_job, args=(job_id,))
            timer.daemon = True
            job["timer"] = timer
            timer.start()

    if delay_sec == 0:
        _run_queued_job(job_id)
        return jsonify(
            {
                "ok": all(r["ok"] for r in job["results"]),
                "job_id": job_id,
                "status": "completed",
                "results": job["results"],
                "sync": latest_sync_state,
            }
        )

    return jsonify(
        {
            "ok": True,
            "job_id": job_id,
            "delay_seconds": delay_sec,
            "summary": summary,
            "is_test_mode": bool(settings.get("dry_run")),
        }
    )


@email_rej_bp.route("/api/cancel-send/<job_id>", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_cancel_send(job_id: str):
    with queue_lock:
        job = pending_send_jobs.get(job_id)
        if not job:
            return jsonify({"ok": False, "error": "Send job not found."}), 404
        if job["status"] != "queued":
            return jsonify({"ok": False, "error": "Too late to undo — email is already sending or sent."}), 409
        if job.get("timer"):
            job["timer"].cancel()
        job["status"] = "cancelled"
    return jsonify({"ok": True, "message": f"Undone! Cancelled sending to {job['summary']}."})


@email_rej_bp.route("/api/job-status/<job_id>", methods=["GET"])
@rej_login_required(roles=("admin",))
def api_job_status(job_id: str):
    with queue_lock:
        job = pending_send_jobs.get(job_id)
        if not job:
            return jsonify({"ok": False, "error": "Not found"}), 404
        return jsonify(
            {
                "ok": True,
                "status": job["status"],
                "total": job["total"],
                "done_count": job["done_count"],
                "results": job["results"],
                "summary": job["summary"],
            }
        )


@email_rej_bp.route("/api/bulk-skip", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_bulk_skip():
    body = request.get_json(force=True) or {}
    keys = body.get("dedup_keys") or []
    state = body.get("state") or "skipped_manual"
    user = current_user()
    item_map = {i["dedup_key"]: i for i in latest_sync_state["items"]}
    count = 0
    for dk in keys:
        claim = item_map.get(dk)
        if claim:
            record_processed_claim(
                dedup_key=claim["dedup_key"],
                claim_id=claim["claim_id"],
                sr_no=claim["sr_no"],
                osid=claim["osid"],
                customer_name=claim["customer_name"],
                branch=claim["branch"],
                state=state,
                remarks=claim["remarks"],
                sent_by=user["username"],
            )
            count += 1
    sync_and_evaluate(auto_send_if_enabled=False)
    return jsonify({"ok": True, "count": count, "sync": latest_sync_state})


@email_rej_bp.route("/api/mark-historical", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_mark_historical():
    user = current_user()
    count = 0
    for claim in latest_sync_state["items"]:
        if claim["state"] not in ("sent", "skipped_historical", "skipped_manual"):
            record_processed_claim(
                dedup_key=claim["dedup_key"],
                claim_id=claim["claim_id"],
                sr_no=claim["sr_no"],
                osid=claim["osid"],
                customer_name=claim["customer_name"],
                branch=claim["branch"],
                state="skipped_historical",
                remarks=claim["remarks"],
                sent_by=user["username"],
            )
            count += 1
    sync_and_evaluate(auto_send_if_enabled=False)
    return jsonify({"ok": True, "marked_count": count, "sync": latest_sync_state})


@email_rej_bp.route("/api/set-claim-state", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_set_claim_state():
    body = request.get_json(force=True) or {}
    dedup_key = body.get("dedup_key")
    action = body.get("action")
    user = current_user()
    claim = next((i for i in latest_sync_state["items"] if i["dedup_key"] == dedup_key), None)
    if action == "reset":
        delete_processed_claim(dedup_key)
    elif action == "skip" and claim:
        record_processed_claim(
            dedup_key=claim["dedup_key"],
            claim_id=claim["claim_id"],
            sr_no=claim["sr_no"],
            osid=claim["osid"],
            customer_name=claim["customer_name"],
            branch=claim["branch"],
            state="skipped_manual",
            remarks=claim["remarks"],
            sent_by=user["username"],
        )
    sync_and_evaluate(auto_send_if_enabled=False)
    return jsonify({"ok": True, "sync": latest_sync_state})


@email_rej_bp.route("/api/test-smtp", methods=["POST"])
@rej_login_required(roles=("admin",))
def api_test_smtp():
    body = request.get_json(force=True) or {}
    temp = load_settings()
    for k in ("gmail_relay_url", "smtp_server", "smtp_port", "sender_email", "sender_name", "test_recipient_email"):
        if k in body and body[k] is not None:
            temp[k] = str(body[k]).strip()
    target = (temp.get("test_recipient_email") or temp.get("sender_email") or "").strip()
    if not target or not EMAIL_REGEX.match(target):
        return jsonify({"ok": False, "error": "Enter a valid Test Recipient Email first."}), 400
    try:
        send_email_transport(
            temp,
            [target],
            [],
            "Connection Test — myG Rejection Mailer",
            "<div style='font-family:Arial,sans-serif;font-size:14px;'><b>Success!</b> Your myG Rejection Mailer connection is working.</div>",
            "Success! Your myG Rejection Mailer connection is working.",
        )
        return jsonify({"ok": True, "message": f"Success! Test email sent to {target}."})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@email_rej_bp.route("/api/relay-code", methods=["GET"])
@rej_login_required(roles=("admin",))
def api_relay_code():
    if os.path.isfile(RELAY_SCRIPT_PATH):
        with open(RELAY_SCRIPT_PATH, "r", encoding="utf-8") as f:
            return jsonify({"ok": True, "code": f.read()})
    return jsonify({"ok": False, "error": "gmail_sender_relay.js not found"}), 404


# ============================================================================
# TEMPLATES, CATEGORY CC RULES, BRANCHES, AUDIT LOGS, REPORTS & EXPORT
# ============================================================================


@email_rej_bp.route("/api/templates", methods=["GET", "POST"])
@rej_login_required(roles=("admin",))
def api_templates():
    init_rej_db()
    if request.method == "GET":
        return jsonify(
            {
                "ok": True,
                "template": load_active_template(),
                "category_rules": load_category_rules(),
                "categories": REJECTION_CATEGORIES,
                "claim_link_template": load_settings().get("claim_link_template", ""),
            }
        )
    body = request.get_json(force=True) or {}
    now_str = _ist_now_str()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor() as cur:
                if "subject_tpl" in body and "body_tpl" in body:
                    cur.execute(
                        """
                        INSERT INTO rej_email_templates (name, subject_tpl, body_tpl, updated_at)
                        VALUES ('Default Rejection Template', %s, %s, %s)
                        ON CONFLICT (name) DO UPDATE SET
                            subject_tpl = EXCLUDED.subject_tpl,
                            body_tpl = EXCLUDED.body_tpl,
                            updated_at = EXCLUDED.updated_at;
                        """,
                        (body["subject_tpl"].strip(), body["body_tpl"].strip(), now_str),
                    )
                if isinstance(body.get("category_rules"), dict):
                    for cat, cc_val in body["category_rules"].items():
                        valid, bad = extract_emails_with_invalid(cc_val)
                        if bad:
                            return jsonify({"ok": False, "error": f"Invalid CC email in '{cat}': {', '.join(bad)}"}), 400
                        cur.execute(
                            """
                            INSERT INTO rej_category_rules (category, extra_cc, updated_at)
                            VALUES (%s, %s, %s)
                            ON CONFLICT (category) DO UPDATE SET
                                extra_cc = EXCLUDED.extra_cc,
                                updated_at = EXCLUDED.updated_at;
                            """,
                            (cat, ", ".join(valid), now_str),
                        )
            conn.commit()
        finally:
            conn.close()
    if "claim_link_template" in body:
        save_settings({"claim_link_template": str(body["claim_link_template"] or "").strip()})
    sync_and_evaluate(auto_send_if_enabled=False)
    return jsonify({"ok": True})


@email_rej_bp.route("/api/branches", methods=["GET", "POST", "DELETE"])
@rej_login_required(roles=("admin",))
def api_branches():
    init_rej_db()
    if request.method == "GET":
        return jsonify({"ok": True, "branches": read_store_rows()})

    body = request.get_json(force=True) or {}
    if request.method == "DELETE":
        target = (body.get("branch_name") or "").strip().upper()
        with db_lock:
            conn = _get_connection()
            try:
                with conn.cursor() as cur:
                    cur.execute("DELETE FROM rej_store_emails WHERE UPPER(branch_name) = %s;", (target,))
                conn.commit()
            finally:
                conn.close()
        sync_and_evaluate(auto_send_if_enabled=False)
        return jsonify({"ok": True, "branches": read_store_rows()})

    bname = (body.get("branch_name") or "").strip().upper()
    if not bname:
        return jsonify({"ok": False, "error": "Branch Name is required."}), 400

    for field in ("email", "service_coordinator_email", "abm_operation_email", "rbm_email", "bdm_email"):
        val = (body.get(field) or "").strip()
        if val and not EMAIL_REGEX.match(val):
            return jsonify({"ok": False, "error": f"Invalid email in {field}: {val}"}), 400

    orig_name = (body.get("original_branch_name") or bname).strip().upper()
    now_str = _ist_now_str()
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor() as cur:
                if orig_name and orig_name != bname:
                    cur.execute("DELETE FROM rej_store_emails WHERE UPPER(branch_name) = %s;", (orig_name,))
                cur.execute(
                    """
                    INSERT INTO rej_store_emails (
                        branch_name, rbm, rbm_email, bdm, bdm_email,
                        email, service_coordinator_email, abm_operation_email, updated_at
                    ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
                    ON CONFLICT (branch_name) DO UPDATE SET
                        rbm = EXCLUDED.rbm,
                        rbm_email = EXCLUDED.rbm_email,
                        bdm = EXCLUDED.bdm,
                        bdm_email = EXCLUDED.bdm_email,
                        email = EXCLUDED.email,
                        service_coordinator_email = EXCLUDED.service_coordinator_email,
                        abm_operation_email = EXCLUDED.abm_operation_email,
                        updated_at = EXCLUDED.updated_at;
                    """,
                    (
                        bname,
                        (body.get("rbm") or "").strip().upper(),
                        (body.get("rbm_email") or "").strip(),
                        (body.get("bdm") or "").strip().upper(),
                        (body.get("bdm_email") or "").strip(),
                        (body.get("email") or "").strip(),
                        (body.get("service_coordinator_email") or "").strip(),
                        (body.get("abm_operation_email") or "").strip(),
                        now_str,
                    ),
                )
            conn.commit()
        finally:
            conn.close()

    sync_and_evaluate(auto_send_if_enabled=False)
    return jsonify({"ok": True, "branches": read_store_rows()})


@email_rej_bp.route("/api/audit-logs", methods=["GET"])
@rej_login_required(roles=("admin",))
def api_audit_logs():
    init_rej_db()
    q = (request.args.get("q") or "").strip().lower()
    date_from = (request.args.get("date_from") or "").strip()
    date_to = (request.args.get("date_to") or "").strip()
    status_f = (request.args.get("status") or "").strip().lower()

    clauses = []
    params = []
    if status_f:
        clauses.append("LOWER(status) = %s")
        params.append(status_f)

    where_sql = (" WHERE " + " AND ".join(clauses)) if clauses else ""
    with db_lock:
        conn = _get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute(f"SELECT * FROM rej_sent_logs{where_sql} ORDER BY id DESC LIMIT 1000;", params)
                logs = [dict(r) for r in cur.fetchall()]
        finally:
            conn.close()

    items = latest_sync_state.get("items", [])
    by_key = {i["dedup_key"]: i for i in items}
    by_osid = {i["osid"]: i for i in items if i.get("osid")}
    by_cid = {i["claim_id"]: i for i in items if i.get("claim_id")}
    by_sr = {i["sr_no"]: i for i in items if i.get("sr_no")}
    for lg in logs:
        matched = (
            by_key.get(lg.get("dedup_key"))
            or by_osid.get(lg.get("osid"))
            or by_cid.get(lg.get("claim_id"))
            or by_sr.get(lg.get("sr_no"))
        )
        if not lg.get("customer_mobile") and matched:
            lg["customer_mobile"] = matched.get("mobile", "")
        if not lg.get("settled_date") and matched:
            lg["settled_date"] = matched.get("rejection_date", "")

    if date_from or date_to:
        filtered = []
        for lg in logs:
            s_dt = (lg.get("settled_date") or "")[:10]
            c_dt = (lg.get("created_at") or "")[:10]
            cmp_dates = [d for d in (s_dt, c_dt) if len(d) == 10]
            if not cmp_dates:
                continue
            ok_any = any((not date_from or d >= date_from) and (not date_to or d <= date_to) for d in cmp_dates)
            if ok_any:
                filtered.append(lg)
        logs = filtered

    if q:
        logs = [
            lg
            for lg in logs
            if q
            in f"{lg['customer_name']} {lg.get('customer_mobile', '')} {lg.get('settled_date', '')} {lg['branch']} {lg['osid']} {lg['claim_id']} {lg['recipients_to']} {lg['status']} {lg['sent_by']} {lg['created_at']}".lower()
        ]
    return jsonify({"ok": True, "logs": logs})


@email_rej_bp.route("/api/reports", methods=["GET"])
@rej_login_required(roles=("admin",))
def api_reports():
    items = latest_sync_state.get("items", [])
    by_branch = Counter()
    by_category = Counter()
    by_week = Counter()
    turnaround_hours = []

    for it in items:
        by_branch[it["branch"] or "(Unknown)"] += 1
        by_category[it["category"] or "Not Covered / Other"] += 1
        dt = parse_sheet_date(it.get("rejection_date") or it.get("submitted_date"))
        if dt:
            iso_yr, iso_wk, _ = dt.isocalendar()
            by_week[f"{iso_yr}-W{iso_wk:02d}"] += 1
        if it["state"] == "sent" and it.get("processed_at") and dt:
            try:
                sent_dt = datetime.strptime(it["processed_at"][:19], "%Y-%m-%d %H:%M:%S")
                rej_dt = datetime(dt.year, dt.month, dt.day, 10, 0, 0)
                diff_h = max(0.0, (sent_dt - rej_dt).total_seconds() / 3600.0)
                turnaround_hours.append(diff_h)
            except Exception:
                pass

    avg_hours = round(sum(turnaround_hours) / len(turnaround_hours), 1) if turnaround_hours else None
    return jsonify(
        {
            "ok": True,
            "total": len(items),
            "avg_turnaround_hours": avg_hours,
            "by_branch": [{"label": k, "count": v} for k, v in by_branch.most_common(15)],
            "by_category": [{"label": k, "count": v} for k, v in by_category.most_common()],
            "by_week": [{"label": k, "count": v} for k, v in sorted(by_week.items())],
        }
    )


@email_rej_bp.route("/api/export", methods=["GET"])
@rej_login_required(roles=("admin",))
def api_export():
    fmt = (request.args.get("format") or "csv").lower()
    status_f = (request.args.get("status") or "all").lower()
    branch_f = (request.args.get("branch") or "").strip().lower()
    cat_f = (request.args.get("category") or "").strip().lower()
    q = (request.args.get("q") or "").strip().lower()
    date_from = parse_sheet_date(request.args.get("date_from") or "")
    date_to = parse_sheet_date(request.args.get("date_to") or "")

    rows = []
    for it in latest_sync_state.get("items", []):
        if status_f == "ready" and it["state"] != "ready":
            continue
        if status_f == "waiting" and it["state"] != "waiting":
            continue
        if status_f == "sent" and it["state"] != "sent":
            continue
        if status_f == "failed" and it["state"] != "failed":
            continue
        if status_f == "skipped" and not it["state"].startswith("skipped"):
            continue
        if branch_f and it["branch"].lower() != branch_f:
            continue
        if cat_f and it["category"].lower() != cat_f:
            continue
        dt = parse_sheet_date(it.get("submitted_date"))
        if date_from and (not dt or dt < date_from):
            continue
        if date_to and (not dt or dt > date_to):
            continue
        if q:
            hay = f"{it['claim_id']} {it['sr_no']} {it['osid']} {it['customer_name']} {it['branch']} {it['remarks']} {it['mobile']}".lower()
            if q not in hay:
                continue
        rows.append(it)

    cols = [
        "Row #",
        "Source",
        "Submitted Date",
        "Rejection Date",
        "Age (Days)",
        "Claim ID",
        "SR No",
        "OSID",
        "Customer Name",
        "Mobile",
        "Branch",
        "Model",
        "Serial",
        "Category",
        "Remarks",
        "To Emails",
        "CC Emails",
        "Status",
        "Sent At",
        "Error",
    ]

    today_iso = _ist_today().isoformat()
    if fmt == "xlsx":
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Rejected Claims"
        ws.append(cols)
        for it in rows:
            ws.append(
                [
                    it["row_number"],
                    it.get("source", "Sheet"),
                    it["submitted_date"],
                    it["rejection_date"],
                    it["age_days"],
                    it["claim_id"],
                    it["sr_no"],
                    it["osid"],
                    it["customer_name"],
                    it["mobile"],
                    it["branch"],
                    it["model"],
                    it["serial"],
                    it["category"],
                    it["remarks"],
                    ", ".join(it["to_emails"]),
                    ", ".join(it["cc_emails"]),
                    it["state"],
                    it.get("processed_at") or "",
                    it.get("error_message") or "",
                ]
            )
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return send_file(
            buf,
            as_attachment=True,
            download_name=f"myG_rejected_claims_{today_iso}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    out = io.StringIO()
    writer = csv.writer(out)
    writer.writerow(cols)
    for it in rows:
        writer.writerow(
            [
                it["row_number"],
                it.get("source", "Sheet"),
                it["submitted_date"],
                it["rejection_date"],
                it["age_days"],
                it["claim_id"],
                it["sr_no"],
                it["osid"],
                it["customer_name"],
                it["mobile"],
                it["branch"],
                it["model"],
                it["serial"],
                it["category"],
                it["remarks"],
                ", ".join(it["to_emails"]),
                ", ".join(it["cc_emails"]),
                it["state"],
                it.get("processed_at") or "",
                it.get("error_message") or "",
            ]
        )
    return Response(
        out.getvalue(),
        mimetype="text/csv",
        headers={"Content-Disposition": f"attachment; filename=myG_rejected_claims_{today_iso}.csv"},
    )
