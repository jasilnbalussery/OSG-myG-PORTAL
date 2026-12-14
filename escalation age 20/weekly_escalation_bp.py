"""
escalation age 20/weekly_escalation_bp.py
---------------------------------------------------------------------------
Flask Blueprint for Weekly Consolidated OSG Aging Escalation Emails (> 20 Days).

Key capabilities:
- Sends a single consolidated weekly HTML email (+ optional styled Excel attachment)
  every Tuesday (configurable day/time IST) from sarath.k@myg.in via Gmail SMTP.
- Subject includes the red alert symbol (🔴 URGENT ESCALATION: ...).
- Excludes Claim ID, OSID, Branch, and Latest Remarks from the email & Excel report.
- Admin-only Portal UI at /weekly-escalation with:
  * Pending Cases list (with row checkboxes to include/exclude before manual send)
  * Live HTML Email Preview
  * Test Email send (strictly to configured test email, never touches OSG or notes)
  * Manual Live Send Now (with confirmation)
  * Auto-Send ON/OFF toggle (starts OFF by default) + atomic PostgreSQL weekly lock
  * Editable To / CC / Test Email / Subject / Day / Time / Min Age / SR filter / Excel toggle
  * Styled Excel Download + Sent History Log persisted in DigitalOcean PostgreSQL
"""

import datetime
import html as html_lib
import io
import logging
import os
import re
import smtplib
import threading
import time
from email.header import Header
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from functools import wraps

import psycopg2.extras
import pytz
from flask import Blueprint, jsonify, redirect, render_template, request, send_file, session, url_for

from services.pg_sync import _get_connection, upsert_claim_to_postgres

logger = logging.getLogger(__name__)

IST_TZ = pytz.timezone("Asia/Kolkata")
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
SENDER_EMAIL = "sarath.k@myg.in"

OPEN_CLAIM_STATUSES = {"", "submitted", "registered", "follow up"}
DAY_NAMES = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]

DEFAULT_WEEKLY_SETTINGS = {
    "auto_send_enabled": "true",
    "schedule_day": "1",  # 1 = Tuesday (Mon=0 .. Sun=6)
    "schedule_time": "10:00",  # 10:00 AM IST
    "min_age_days": "20",  # strictly > 20 days (21+ days)
    "require_sr_no": "true",
    "attach_excel": "true",
    "to_emails": "heena.khan@onsite.co.in",
    "cc_emails": (
        "anantharaman.balasubramaniam@onsite.co.in, "
        "shine.at@onsite.co.in, "
        "saravana.9@digicare.com, "
        "ganesh.j@onsite.co.in, "
        "akhilmp@myg.in, "
        "aniketh@myg.in, "
        "akhil.chandran@onsite.co.in, "
        "adeed.krishna@myg.in"
    ),
    "test_email": "adeed.krishna@myg.in",
    "subject_template": "\U0001f534 URGENT ESCALATION: Pending EW Claims > {min_age_days} Days ({total_count} Cases) | {date_str}",
}

MODULE_DIR = os.path.dirname(os.path.abspath(__file__))
weekly_esc_bp = Blueprint(
    "weekly_escalation",
    __name__,
    template_folder=os.path.join(MODULE_DIR, "templates"),
)

_fetch_claims_fn = None
_invalidate_cache_fn = None
_tables_ready = False
_tables_lock = threading.Lock()
_send_lock = threading.Lock()
_scheduler_started = False


def register_weekly_escalation_hooks(fetch_claims_fn, invalidate_cache_fn=None):
    """Register main app helpers without circular imports."""
    global _fetch_claims_fn, _invalidate_cache_fn
    _fetch_claims_fn = fetch_claims_fn
    _invalidate_cache_fn = invalidate_cache_fn


def _admin_required(f):
    @wraps(f)
    def wrapper(*args, **kwargs):
        if "user_logged_in" not in session:
            if request.is_json or request.path.startswith("/api/"):
                return jsonify({"success": False, "message": "Session expired. Please log in again."}), 401
            return redirect(url_for("login", next=request.url))
        if session.get("role") != "admin":
            if request.is_json or request.path.startswith("/api/"):
                return jsonify({"success": False, "message": "Admin access required."}), 403
            return redirect(url_for("claim_status"))
        return f(*args, **kwargs)
    return wrapper


def _get_ist_now() -> datetime.datetime:
    return datetime.datetime.now(IST_TZ)


def parse_email_list(raw: str) -> list[str]:
    """Extract, normalize, and deduplicate valid email addresses from a comma/newline/semicolon list."""
    if not raw:
        return []
    found = re.findall(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}", str(raw))
    seen = set()
    cleaned = []
    for addr in found:
        low = addr.strip().lower()
        if low and low not in seen:
            seen.add(low)
            cleaned.append(low)
    return cleaned


def _pg_available() -> bool:
    return bool(os.environ.get("DATABASE_URL"))


def _ensure_tables(conn):
    global _tables_ready
    if _tables_ready:
        return
    with _tables_lock:
        if _tables_ready:
            return
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS weekly_escalation_settings (
                    key TEXT PRIMARY KEY,
                    value TEXT,
                    updated_at TIMESTAMPTZ DEFAULT NOW()
                );
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS weekly_escalation_locks (
                    week_key TEXT PRIMARY KEY,
                    sent_at TIMESTAMPTZ DEFAULT NOW(),
                    case_count INT DEFAULT 0,
                    trigger_mode TEXT DEFAULT 'auto'
                );
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS weekly_escalation_logs (
                    id SERIAL PRIMARY KEY,
                    week_key TEXT,
                    trigger_mode TEXT,
                    delivery_status TEXT,
                    case_count INT DEFAULT 0,
                    to_emails TEXT,
                    cc_emails TEXT,
                    subject TEXT,
                    details TEXT,
                    sr_numbers TEXT,
                    created_at TIMESTAMPTZ DEFAULT NOW()
                );
            """)
            for k, v in DEFAULT_WEEKLY_SETTINGS.items():
                cur.execute("""
                    INSERT INTO weekly_escalation_settings (key, value)
                    VALUES (%s, %s)
                    ON CONFLICT (key) DO NOTHING;
                """, (k, v))
        conn.commit()
        _tables_ready = True


def get_weekly_settings() -> dict:
    """Return merged settings dict from PostgreSQL (falling back to defaults if DB unavailable)."""
    settings = dict(DEFAULT_WEEKLY_SETTINGS)
    if not _pg_available():
        return settings
    try:
        conn = _get_connection()
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                cur.execute("SELECT key, value FROM weekly_escalation_settings;")
                for k, v in cur.fetchall():
                    if k in settings and v is not None:
                        settings[k] = str(v)
        finally:
            conn.close()
    except Exception as e:
        logger.warning(f"[WEEKLY_ESC] Failed to load settings from PostgreSQL: {e}")
    return settings


def save_weekly_settings(updates: dict) -> dict:
    """Validate and persist settings updates into PostgreSQL."""
    current = get_weekly_settings()
    clean_updates = {}

    if "auto_send_enabled" in updates:
        val = updates["auto_send_enabled"]
        clean_updates["auto_send_enabled"] = "true" if str(val).strip().lower() in ("true", "1", "yes", "on") else "false"

    if "schedule_day" in updates:
        try:
            d = int(updates["schedule_day"])
            if 0 <= d <= 6:
                clean_updates["schedule_day"] = str(d)
        except (TypeError, ValueError):
            pass

    if "schedule_time" in updates:
        t_raw = str(updates["schedule_time"] or "").strip()
        m = re.match(r"^(\d{1,2}):(\d{2})$", t_raw)
        if m:
            hh, mm = int(m.group(1)), int(m.group(2))
            if 0 <= hh <= 23 and 0 <= mm <= 59:
                clean_updates["schedule_time"] = f"{hh:02d}:{mm:02d}"

    if "min_age_days" in updates:
        try:
            age_n = max(0, min(365, int(updates["min_age_days"])))
            clean_updates["min_age_days"] = str(age_n)
        except (TypeError, ValueError):
            pass

    if "require_sr_no" in updates:
        val = updates["require_sr_no"]
        clean_updates["require_sr_no"] = "true" if str(val).strip().lower() in ("true", "1", "yes", "on") else "false"

    if "attach_excel" in updates:
        val = updates["attach_excel"]
        clean_updates["attach_excel"] = "true" if str(val).strip().lower() in ("true", "1", "yes", "on") else "false"

    if "to_emails" in updates:
        parsed_to = parse_email_list(str(updates["to_emails"] or ""))
        clean_updates["to_emails"] = ", ".join(parsed_to)

    if "cc_emails" in updates:
        parsed_to = set(parse_email_list(clean_updates.get("to_emails", current.get("to_emails", ""))))
        parsed_cc = [e for e in parse_email_list(str(updates["cc_emails"] or "")) if e not in parsed_to]
        clean_updates["cc_emails"] = ", ".join(parsed_cc)

    if "test_email" in updates:
        parsed_test = parse_email_list(str(updates["test_email"] or ""))
        clean_updates["test_email"] = ", ".join(parsed_test)

    if "subject_template" in updates:
        subj = str(updates["subject_template"] or "").strip()
        if subj:
            clean_updates["subject_template"] = subj[:250]

    if clean_updates and _pg_available():
        conn = _get_connection()
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                for k, v in clean_updates.items():
                    cur.execute("""
                        INSERT INTO weekly_escalation_settings (key, value, updated_at)
                        VALUES (%s, %s, NOW())
                        ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_at = NOW();
                    """, (k, v))
            conn.commit()
        finally:
            conn.close()

    current.update(clean_updates)
    return current


def _next_schedule_info(settings: dict) -> dict:
    """Compute the next scheduled IST datetime for display."""
    now_ist = _get_ist_now()
    try:
        target_day = int(settings.get("schedule_day", "1"))
    except ValueError:
        target_day = 1
    t_parts = str(settings.get("schedule_time", "10:00")).split(":")
    hh = int(t_parts[0]) if len(t_parts) == 2 and t_parts[0].isdigit() else 10
    mm = int(t_parts[1]) if len(t_parts) == 2 and t_parts[1].isdigit() else 0

    days_ahead = (target_day - now_ist.weekday()) % 7
    candidate = now_ist.replace(hour=hh, minute=mm, second=0, microsecond=0) + datetime.timedelta(days=days_ahead)
    if candidate <= now_ist:
        candidate += datetime.timedelta(days=7)

    return {
        "day_name": DAY_NAMES[target_day] if 0 <= target_day <= 6 else "Tuesday",
        "time_24": f"{hh:02d}:{mm:02d}",
        "time_12": candidate.strftime("%I:%M %p IST"),
        "next_run_label": candidate.strftime("%a, %d-%m-%Y · %I:%M %p IST"),
    }


def _enrich_missing_serials(items: list[dict]):
    """Batch-fill missing Serial No from PostgreSQL osid_data table by mobile_no."""
    if not _pg_available():
        return
    missing_mobiles = list({
        it["mobile_no"] for it in items
        if not it.get("serial_no") and it.get("mobile_no")
    })
    if not missing_mobiles:
        return
    try:
        conn = _get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("""
                    SELECT DISTINCT ON (mobile_no) mobile_no, serial_no
                    FROM osid_data
                    WHERE mobile_no = ANY(%s)
                      AND COALESCE(TRIM(serial_no), '') <> ''
                    ORDER BY mobile_no, id DESC;
                """, (missing_mobiles,))
                serial_map = {str(r[0]).strip(): str(r[1]).strip() for r in cur.fetchall() if r[1]}
            for it in items:
                if not it.get("serial_no") and it.get("mobile_no") in serial_map:
                    it["serial_no"] = serial_map[it["mobile_no"]]
        finally:
            conn.close()
    except Exception as e:
        logger.warning(f"[WEEKLY_ESC] Could not enrich serial numbers from osid_data: {e}")


def collect_pending_escalation_claims(
    settings: dict | None = None,
    force_refresh: bool = False,
    selected_claim_ids: list[str] | None = None,
) -> list[dict]:
    """
    Return all eligible open claims exceeding min_age_days (default > 20 days),
    sorted oldest-first. Strictly excludes terminal/closed claims.
    """
    if settings is None:
        settings = get_weekly_settings()
    if _fetch_claims_fn is None:
        return []

    try:
        min_age = int(settings.get("min_age_days", "20"))
    except ValueError:
        min_age = 20
    require_sr = str(settings.get("require_sr_no", "true")).strip().lower() == "true"
    selected_set = {str(x).strip() for x in selected_claim_ids} if selected_claim_ids is not None else None

    claims = _fetch_claims_fn(force_refresh=force_refresh)
    today_ist = _get_ist_now().date()
    items = []

    for c in claims:
        status_low = str(c.status or "").strip().lower()
        if status_low not in OPEN_CLAIM_STATUSES:
            continue
        if bool(getattr(c, "complete", False)):
            continue
        complete_str = str((c.data or {}).get("Complete (Yes/No)") or "").strip().lower()
        if complete_str == "yes":
            continue

        created_dt = getattr(c, "created_at", None)
        if not created_dt:
            continue
        submitted_date = created_dt.date() if isinstance(created_dt, datetime.datetime) else created_dt
        age_days = (today_ist - submitted_date).days
        if age_days <= min_age:
            continue

        sr_no = str(getattr(c, "sr_no", "") or "").strip()
        if sr_no.lower() in ("nan", "none", "nat"):
            sr_no = ""
        has_real_sr = bool(sr_no and not sr_no.upper().startswith("CLM-"))
        if require_sr and not has_real_sr:
            continue

        claim_id = str(getattr(c, "claim_id", "") or "").strip()
        if selected_set is not None and claim_id not in selected_set:
            continue

        mobile = str(getattr(c, "mobile_no", "") or "").strip()
        if "." in mobile:
            mobile = mobile.split(".")[0]
        if mobile.lower() in ("nan", "none", "nat"):
            mobile = ""

        serial_no = str(getattr(c, "serial_no", "") or "").strip().lstrip("'")
        if serial_no.lower() in ("nan", "none", "nat"):
            serial_no = ""

        model = str(getattr(c, "model", "") or getattr(c, "product", "") or "").strip()
        if model.lower() in ("nan", "none", "nat"):
            model = ""

        issue = str(getattr(c, "issue", "") or "").strip()
        if issue.lower() in ("nan", "none", "nat"):
            issue = ""

        onsitego_status = str(getattr(c, "onsitego_status", "") or "").strip()
        if onsitego_status.lower() in ("nan", "none", "nat"):
            onsitego_status = ""

        customer_name = str(getattr(c, "customer_name", "") or "").strip()
        if customer_name.lower() in ("nan", "none", "nat"):
            customer_name = ""

        items.append({
            # Internal key only for checkbox selection & audit notes (NEVER placed in email or Excel)
            "claim_id": claim_id,
            # Approved escalation columns (Claim ID, OSID, Branch, Latest Remarks strictly excluded)
            "sr_no": sr_no if has_real_sr else "-",
            "customer_name": customer_name or "-",
            "mobile_no": mobile or "-",
            "model": model or "-",
            "serial_no": serial_no,
            "issue": issue or "-",
            "submitted_date": submitted_date.strftime("%d-%m-%Y"),
            "submitted_date_iso": submitted_date.isoformat(),
            "age_days": age_days,
            "onsitego_status": onsitego_status or "-",
            "portal_status": str(c.status or "Follow Up").strip() or "Follow Up",
            "follow_up_notes": str(getattr(c, "follow_up_notes", "") or ""),
        })

    _enrich_missing_serials(items)
    for it in items:
        if not it.get("serial_no"):
            it["serial_no"] = "-"

    items.sort(key=lambda x: (-x["age_days"], x["submitted_date_iso"], x["sr_no"]))
    return items


def build_weekly_escalation_subject(items: list[dict], settings: dict, now_ist: datetime.datetime | None = None) -> str:
    now_ist = now_ist or _get_ist_now()
    tpl = settings.get("subject_template") or DEFAULT_WEEKLY_SETTINGS["subject_template"]
    min_age = settings.get("min_age_days", "20")
    date_str = now_ist.strftime("%d-%m-%Y")
    day_name = DAY_NAMES[now_ist.weekday()]
    try:
        return tpl.format(
            min_age_days=min_age,
            total_count=len(items),
            date_str=date_str,
            tuesday_date=date_str,
            today_date=date_str,
            day_name=day_name,
        )
    except Exception:
        return f"\U0001f534 URGENT ESCALATION: Pending EW Claims > {min_age} Days ({len(items)} Cases) | {date_str}"


def build_weekly_escalation_email_bodies(
    items: list[dict],
    settings: dict,
    now_ist: datetime.datetime | None = None,
) -> tuple[str, str]:
    """Build (plain_text_body, html_body) excluding Claim ID, OSID, Branch, and Latest Remarks."""
    now_ist = now_ist or _get_ist_now()
    date_str = now_ist.strftime("%d-%m-%Y")
    day_name = DAY_NAMES[now_ist.weekday()]
    min_age = settings.get("min_age_days", "20")
    total = len(items)
    attach_excel = str(settings.get("attach_excel", "true")).strip().lower() == "true"

    # Plain-text version
    text_lines = [
        "Dear Onsitego Team,",
        "",
        f"Please find below the weekly summary of {total} pending Extended Warranty claim(s) aging more than {min_age} days as of {day_name}, {date_str} (sorted oldest to newest). Kindly prioritize closure / confirmed ETA / replacement updates for these cases at the earliest.",
        "",
    ]
    for idx, it in enumerate(items, start=1):
        text_lines.append(
            f"{idx}. SR: {it['sr_no']} | {it['customer_name']} ({it['mobile_no']}) | "
            f"Model: {it['model']} | Serial: {it['serial_no']} | Issue: {it['issue']} | "
            f"Submitted: {it['submitted_date']} ({it['age_days']} Days) | OSG Status: {it['onsitego_status']}"
        )
    text_lines.extend([
        "",
        "We request your team to share an updated status / action plan against each SR today so we can communicate accurately with the waiting customers.",
        "",
        "Regards,",
        "myG Engagement & Loyalty Operations",
    ])
    plain_body = "\n".join(text_lines)

    # HTML version (clean, inline-styled for Gmail / Outlook compatibility)
    rows_html = []
    for idx, it in enumerate(items, start=1):
        bg = "#ffffff" if idx % 2 == 1 else "#f9fafb"
        age = it["age_days"]
        if age >= 30:
            age_bg, age_fg = "#fee2e2", "#991b1b"
        else:
            age_bg, age_fg = "#fef3c7", "#92400e"

        rows_html.append(
            f'<tr style="background:{bg};">'
            f'<td style="padding:8px 9px;border:1px solid #e5e7eb;text-align:center;color:#374151;font-size:12px;">{idx}</td>'
            f'<td style="padding:8px 9px;border:1px solid #e5e7eb;font-weight:700;color:#1d4ed8;white-space:nowrap;font-size:12px;">{html_lib.escape(it["sr_no"])}</td>'
            f'<td style="padding:8px 9px;border:1px solid #e5e7eb;font-weight:600;color:#111827;font-size:12px;">{html_lib.escape(it["customer_name"])}</td>'
            f'<td style="padding:8px 9px;border:1px solid #e5e7eb;white-space:nowrap;color:#1f2937;font-size:12px;">{html_lib.escape(it["mobile_no"])}</td>'
            f'<td style="padding:8px 9px;border:1px solid #e5e7eb;color:#1f2937;font-size:12px;">{html_lib.escape(it["model"])}</td>'
            f'<td style="padding:8px 9px;border:1px solid #e5e7eb;color:#374151;font-family:monospace;font-size:12px;">{html_lib.escape(it["serial_no"])}</td>'
            f'<td style="padding:8px 9px;border:1px solid #e5e7eb;color:#374151;font-size:12px;">{html_lib.escape(it["issue"])}</td>'
            f'<td style="padding:8px 9px;border:1px solid #e5e7eb;text-align:center;white-space:nowrap;color:#374151;font-size:12px;">{html_lib.escape(it["submitted_date"])}</td>'
            f'<td style="padding:8px 9px;border:1px solid #e5e7eb;text-align:center;white-space:nowrap;">'
            f'<span style="display:inline-block;padding:2px 8px;border-radius:12px;background:{age_bg};color:{age_fg};font-weight:700;font-size:12px;">{age} Days</span>'
            f'</td>'
            f'<td style="padding:8px 9px;border:1px solid #e5e7eb;color:#1e40af;font-weight:600;font-size:12px;">{html_lib.escape(it["onsitego_status"])}</td>'
            f'</tr>'
        )

    attach_note = (
        '<p style="margin:14px 0 0;font-size:12.5px;color:#4b5563;">'
        '<em>Note: An Excel sheet containing this same pending claims list is attached for your team\'s tracking.</em>'
        '</p>'
    ) if attach_excel else ""

    html_body = f"""<!DOCTYPE html>
<html>
<body style="margin:0;padding:16px;background:#f3f4f6;font-family:Arial,Helvetica,sans-serif;color:#1f2937;">
  <div style="max-width:1040px;margin:0 auto;background:#ffffff;border-radius:10px;overflow:hidden;border:1px solid #e5e7eb;">
    <div style="background:#b91c1c;color:#ffffff;padding:16px 22px;">
      <div style="font-size:16px;font-weight:700;letter-spacing:0.2px;">
        &#128308; URGENT ESCALATION: Pending EW Claims &gt; {html_lib.escape(str(min_age))} Days
      </div>
      <div style="font-size:12.5px;color:#fee2e2;margin-top:4px;">
        Weekly Summary &middot; {html_lib.escape(day_name)}, {html_lib.escape(date_str)} &middot; <strong>{total} Pending Case(s)</strong>
      </div>
    </div>

    <div style="padding:20px 22px;">
      <p style="margin:0 0 12px;font-size:14px;line-height:1.6;">Dear Onsitego Team,</p>
      <p style="margin:0 0 16px;font-size:14px;line-height:1.6;">
        Please find below the weekly summary of <strong>{total} pending Extended Warranty claim(s)</strong>
        that have crossed <strong>{html_lib.escape(str(min_age))} days of aging</strong> as of
        <strong>{html_lib.escape(day_name)}, {html_lib.escape(date_str)}</strong> (sorted from oldest to newest).
        Kindly prioritize closure, confirmed ETA, or replacement updates for these cases at the earliest.
      </p>

      <div style="overflow-x:auto;">
        <table cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;border:1px solid #e5e7eb;">
          <thead>
            <tr style="background:#1e3a8a;color:#ffffff;">
              <th style="padding:9px 8px;border:1px solid #1d4ed8;font-size:12px;text-align:center;">Sl. No</th>
              <th style="padding:9px 8px;border:1px solid #1d4ed8;font-size:12px;text-align:left;">SR No</th>
              <th style="padding:9px 8px;border:1px solid #1d4ed8;font-size:12px;text-align:left;">Customer Name</th>
              <th style="padding:9px 8px;border:1px solid #1d4ed8;font-size:12px;text-align:left;">Mobile No</th>
              <th style="padding:9px 8px;border:1px solid #1d4ed8;font-size:12px;text-align:left;">Product / Model</th>
              <th style="padding:9px 8px;border:1px solid #1d4ed8;font-size:12px;text-align:left;">Serial No</th>
              <th style="padding:9px 8px;border:1px solid #1d4ed8;font-size:12px;text-align:left;">Reported Issue</th>
              <th style="padding:9px 8px;border:1px solid #1d4ed8;font-size:12px;text-align:center;">Submitted Date</th>
              <th style="padding:9px 8px;border:1px solid #1d4ed8;font-size:12px;text-align:center;">Aging (Days)</th>
              <th style="padding:9px 8px;border:1px solid #1d4ed8;font-size:12px;text-align:left;">Current Onsitego Status</th>
            </tr>
          </thead>
          <tbody>
            {''.join(rows_html)}
          </tbody>
        </table>
      </div>

      {attach_note}

      <p style="margin:16px 0 14px;font-size:14px;line-height:1.6;">
        We request your team to share an updated status / action plan against each SR today so we can communicate accurately with the waiting customers.
      </p>
      <p style="margin:0;font-size:14px;line-height:1.6;">
        Regards,<br>
        <strong>myG Engagement &amp; Loyalty Operations</strong>
      </p>
    </div>
  </div>
</body>
</html>"""
    return plain_body, html_body


def build_weekly_escalation_excel(
    items: list[dict],
    settings: dict,
    now_ist: datetime.datetime | None = None,
) -> tuple[bytes, str]:
    """Generate a styled Excel (.xlsx) workbook with ONLY the approved escalation columns."""
    import xlsxwriter

    now_ist = now_ist or _get_ist_now()
    date_str = now_ist.strftime("%d-%m-%Y")
    generated_str = now_ist.strftime("%d-%m-%Y %I:%M %p IST")
    min_age = settings.get("min_age_days", "20")

    output = io.BytesIO()
    workbook = xlsxwriter.Workbook(output, {"in_memory": True})
    ws = workbook.add_worksheet("Pending Over 20 Days")

    fmt_title = workbook.add_format({
        "bold": True, "font_size": 13, "font_name": "Calibri",
        "bg_color": "#B91C1C", "font_color": "#FFFFFF",
        "align": "left", "valign": "vcenter", "indent": 1,
    })
    fmt_subtitle = workbook.add_format({
        "italic": True, "font_size": 10, "font_name": "Calibri",
        "bg_color": "#FEF2F2", "font_color": "#991B1B",
        "align": "left", "valign": "vcenter", "indent": 1,
        "bottom": 1, "bottom_color": "#FECACA",
    })
    fmt_header = workbook.add_format({
        "bold": True, "font_size": 10, "font_name": "Calibri",
        "bg_color": "#1E3A8A", "font_color": "#FFFFFF",
        "align": "center", "valign": "vcenter", "text_wrap": True,
        "border": 1, "border_color": "#1D4ED8",
    })
    fmt_cell = workbook.add_format({
        "font_size": 10, "font_name": "Calibri",
        "align": "left", "valign": "vcenter", "text_wrap": True,
        "border": 1, "border_color": "#E5E7EB",
    })
    fmt_cell_alt = workbook.add_format({
        "font_size": 10, "font_name": "Calibri",
        "bg_color": "#F9FAFB",
        "align": "left", "valign": "vcenter", "text_wrap": True,
        "border": 1, "border_color": "#E5E7EB",
    })
    fmt_center = workbook.add_format({
        "font_size": 10, "font_name": "Calibri",
        "align": "center", "valign": "vcenter",
        "border": 1, "border_color": "#E5E7EB",
    })
    fmt_center_alt = workbook.add_format({
        "font_size": 10, "font_name": "Calibri",
        "bg_color": "#F9FAFB",
        "align": "center", "valign": "vcenter",
        "border": 1, "border_color": "#E5E7EB",
    })
    fmt_sr = workbook.add_format({
        "bold": True, "font_size": 10, "font_name": "Calibri",
        "font_color": "#1D4ED8",
        "align": "center", "valign": "vcenter",
        "border": 1, "border_color": "#E5E7EB",
    })
    fmt_sr_alt = workbook.add_format({
        "bold": True, "font_size": 10, "font_name": "Calibri",
        "font_color": "#1D4ED8", "bg_color": "#F9FAFB",
        "align": "center", "valign": "vcenter",
        "border": 1, "border_color": "#E5E7EB",
    })
    fmt_age_red = workbook.add_format({
        "bold": True, "font_size": 10, "font_name": "Calibri",
        "bg_color": "#FEE2E2", "font_color": "#991B1B",
        "align": "center", "valign": "vcenter",
        "border": 1, "border_color": "#E5E7EB",
    })
    fmt_age_amber = workbook.add_format({
        "bold": True, "font_size": 10, "font_name": "Calibri",
        "bg_color": "#FEF3C7", "font_color": "#92400E",
        "align": "center", "valign": "vcenter",
        "border": 1, "border_color": "#E5E7EB",
    })

    headers = [
        "Sl. No", "SR No", "Customer Name", "Mobile No", "Product / Model",
        "Serial No", "Reported Issue", "Submitted Date", "Aging (Days)", "Current Onsitego Status",
    ]
    widths = [8, 18, 22, 15, 34, 22, 28, 15, 14, 26]
    for idx, w in enumerate(widths):
        ws.set_column(idx, idx, w)

    ws.set_row(0, 26)
    ws.set_row(1, 20)
    ws.set_row(2, 24)
    ws.merge_range(0, 0, 0, len(headers) - 1, f"URGENT ESCALATION — myG Pending EW Claims > {min_age} Days", fmt_title)
    ws.merge_range(1, 0, 1, len(headers) - 1, f"Generated: {generated_str} | Total Pending Cases: {len(items)}", fmt_subtitle)

    for col_idx, h in enumerate(headers):
        ws.write(2, col_idx, h, fmt_header)

    for r_idx, it in enumerate(items, start=3):
        is_alt = (r_idx - 3) % 2 == 1
        f_txt = fmt_cell_alt if is_alt else fmt_cell
        f_ctr = fmt_center_alt if is_alt else fmt_center
        f_sr = fmt_sr_alt if is_alt else fmt_sr
        f_age = fmt_age_red if it["age_days"] >= 30 else fmt_age_amber

        ws.set_row(r_idx, 24)
        ws.write_number(r_idx, 0, r_idx - 2, f_ctr)
        ws.write_string(r_idx, 1, str(it["sr_no"]), f_sr)
        ws.write_string(r_idx, 2, str(it["customer_name"]), f_txt)
        ws.write_string(r_idx, 3, str(it["mobile_no"]), f_ctr)
        ws.write_string(r_idx, 4, str(it["model"]), f_txt)
        ws.write_string(r_idx, 5, str(it["serial_no"]), f_txt)
        ws.write_string(r_idx, 6, str(it["issue"]), f_txt)
        ws.write_string(r_idx, 7, str(it["submitted_date"]), f_ctr)
        ws.write_number(r_idx, 8, int(it["age_days"]), f_age)
        ws.write_string(r_idx, 9, str(it["onsitego_status"]), f_txt)

    ws.freeze_panes(3, 0)
    if items:
        ws.autofilter(2, 0, 2 + len(items), len(headers) - 1)

    workbook.close()
    output.seek(0)
    filename = f"myG_OSG_Pending_Claims_Over_{min_age}_Days_{date_str}.xlsx"
    return output.getvalue(), filename


def _log_weekly_send(
    week_key: str,
    trigger_mode: str,
    delivery_status: str,
    case_count: int,
    to_list: list[str],
    cc_list: list[str],
    subject: str,
    details: str,
    sr_numbers: list[str],
):
    if not _pg_available():
        return
    try:
        conn = _get_connection()
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                cur.execute("""
                    INSERT INTO weekly_escalation_logs
                        (week_key, trigger_mode, delivery_status, case_count, to_emails, cc_emails, subject, details, sr_numbers)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s);
                """, (
                    week_key,
                    trigger_mode,
                    delivery_status,
                    int(case_count),
                    ", ".join(to_list),
                    ", ".join(cc_list),
                    subject[:300],
                    details[:500],
                    ", ".join(sr_numbers)[:2000],
                ))
            conn.commit()
        finally:
            conn.close()
    except Exception as e:
        logger.warning(f"[WEEKLY_ESC] Failed to insert send log: {e}")


def _acquire_weekly_lock(week_key: str, case_count: int, trigger_mode: str = "auto") -> bool:
    if not _pg_available():
        return True
    try:
        conn = _get_connection()
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                cur.execute("""
                    INSERT INTO weekly_escalation_locks (week_key, case_count, trigger_mode)
                    VALUES (%s, %s, %s)
                    ON CONFLICT (week_key) DO NOTHING
                    RETURNING week_key;
                """, (week_key, int(case_count), trigger_mode))
                inserted = cur.fetchone() is not None
            conn.commit()
            return inserted
        finally:
            conn.close()
    except Exception as e:
        logger.warning(f"[WEEKLY_ESC] Failed to acquire weekly lock ({week_key}): {e}")
        return False


def _fetch_weekly_logs(limit: int = 50) -> list[dict]:
    if not _pg_available():
        return []
    try:
        conn = _get_connection()
        try:
            _ensure_tables(conn)
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute("""
                    SELECT id, week_key, trigger_mode, delivery_status, case_count,
                           to_emails, cc_emails, subject, details, sr_numbers,
                           TO_CHAR(created_at AT TIME ZONE 'Asia/Kolkata', 'DD-MM-YYYY HH12:MI AM') AS created_at_ist
                    FROM weekly_escalation_logs
                    ORDER BY id DESC
                    LIMIT %s;
                """, (int(limit),))
                return [dict(r) for r in cur.fetchall()]
        finally:
            conn.close()
    except Exception as e:
        logger.warning(f"[WEEKLY_ESC] Failed to load logs: {e}")
        return []


def _append_escalation_audit_notes(items: list[dict], trigger_mode: str, now_ist: datetime.datetime):
    """Append clean audit note on escalated claims in PostgreSQL (live sends only)."""
    if not _pg_available():
        return
    ts = now_ist.strftime("%d-%m-%Y %I:%M %p")
    mode_lbl = "Auto Tuesday" if trigger_mode == "auto" else "Manual"
    any_updated = False
    for it in items:
        cid = it.get("claim_id")
        if not cid:
            continue
        try:
            old_notes = it.get("follow_up_notes") or ""
            if len(old_notes) > 40000:
                old_notes = "\n".join(old_notes.splitlines()[-200:])
            note_line = f"[{ts}] Weekly OSG Escalation mail sent ({mode_lbl}, Aging: {it['age_days']} Days)."
            new_notes = f"{old_notes}\n{note_line}" if str(old_notes).strip() else note_line
            upsert_claim_to_postgres(
                {
                    "Claim ID": cid,
                    "Follow Up - Notes": new_notes,
                    "Last Updated Timestamp": now_ist.strftime("%Y-%m-%d %H:%M:%S"),
                },
                source="portal",
            )
            any_updated = True
        except Exception as err:
            logger.warning(f"[WEEKLY_ESC] Failed to append audit note on {cid}: {err}")
    if any_updated and _invalidate_cache_fn:
        try:
            _invalidate_cache_fn()
        except Exception:
            pass


def send_weekly_escalation_email(
    trigger_mode: str = "manual",
    test_recipient_override: str | None = None,
    selected_claim_ids: list[str] | None = None,
    force_refresh: bool = True,
) -> dict:
    """
    Send the consolidated Weekly Escalation email via sarath.k@myg.in SMTP.
    trigger_mode: 'test' | 'manual' | 'auto'
    """
    with _send_lock:
        now_ist = _get_ist_now()
        week_key = now_ist.date().isoformat()
        settings = get_weekly_settings()
        items = collect_pending_escalation_claims(
            settings=settings,
            force_refresh=force_refresh,
            selected_claim_ids=selected_claim_ids,
        )

        if not items:
            return {
                "success": False,
                "message": f"No open pending claims aging > {settings.get('min_age_days', '20')} days found.",
                "case_count": 0,
            }

        is_test = trigger_mode == "test"
        if is_test:
            to_list = parse_email_list(test_recipient_override or settings.get("test_email") or "adeed.krishna@myg.in")
            cc_list = []
        else:
            to_list = parse_email_list(settings.get("to_emails") or "")
            cc_list = [e for e in parse_email_list(settings.get("cc_emails") or "") if e not in set(to_list)]

        if not to_list:
            return {"success": False, "message": "No valid 'To' email address configured.", "case_count": len(items)}

        sender_password = os.environ.get("SENDER_PASSWORD")
        if not sender_password:
            return {"success": False, "message": "SENDER_PASSWORD environment variable is not configured.", "case_count": len(items)}

        subject = build_weekly_escalation_subject(items, settings, now_ist)
        if is_test:
            subject = f"[TEST] {subject}"

        plain_body, html_body = build_weekly_escalation_email_bodies(items, settings, now_ist)
        attach_excel = str(settings.get("attach_excel", "true")).strip().lower() == "true"

        # Atomic weekly lock ONLY for auto-scheduled Tuesday sends
        if trigger_mode == "auto":
            if not _acquire_weekly_lock(week_key, len(items), trigger_mode="auto"):
                logger.info(f"[WEEKLY_ESC] Skipping auto-send — lock already claimed for {week_key}.")
                return {"success": False, "skipped": True, "message": f"Already auto-sent for {week_key}.", "case_count": len(items)}

        # Build MIME message
        msg = MIMEMultipart("mixed")
        msg["From"] = f"myG Warranty Escalations <{SENDER_EMAIL}>"
        msg["To"] = ", ".join(to_list)
        if cc_list:
            msg["Cc"] = ", ".join(cc_list)
        msg["Subject"] = Header(subject, "utf-8")

        alt_part = MIMEMultipart("alternative")
        alt_part.attach(MIMEText(plain_body, "plain", "utf-8"))
        alt_part.attach(MIMEText(html_body, "html", "utf-8"))
        msg.attach(alt_part)

        attached_filename = None
        if attach_excel:
            xlsx_bytes, xlsx_name = build_weekly_escalation_excel(items, settings, now_ist)
            part = MIMEApplication(xlsx_bytes, _subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            part.add_header("Content-Disposition", "attachment", filename=xlsx_name)
            msg.attach(part)
            attached_filename = xlsx_name

        all_recipients = to_list + cc_list
        sr_numbers = [it["sr_no"] for it in items]

        try:
            with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=30) as server:
                server.starttls()
                server.login(SENDER_EMAIL, sender_password)
                server.sendmail(SENDER_EMAIL, all_recipients, msg.as_string())

            detail_msg = (
                f"Sent via {SENDER_EMAIL} ({len(items)} cases"
                + (f", attached {attached_filename}" if attached_filename else "")
                + ")"
            )
            _log_weekly_send(week_key, trigger_mode, "SENT", len(items), to_list, cc_list, subject, detail_msg, sr_numbers)

            # Append audit notes ONLY on live sends (manual / auto), never on test sends
            if not is_test:
                _append_escalation_audit_notes(items, trigger_mode, now_ist)

            logger.info(f"[WEEKLY_ESC] {trigger_mode.upper()} email SENT ({len(items)} cases) -> To={to_list} CC={len(cc_list)}")
            return {
                "success": True,
                "message": (
                    f"Test email sent to {', '.join(to_list)} ({len(items)} cases)!"
                    if is_test
                    else f"Weekly escalation email sent to OSG ({len(items)} cases)!"
                ),
                "case_count": len(items),
                "to": to_list,
                "cc": cc_list,
                "subject": subject,
                "attached_excel": attached_filename,
            }
        except Exception as err:
            err_msg = f"SMTP error: {err}"
            logger.error(f"[WEEKLY_ESC] Failed sending {trigger_mode} email: {err}", exc_info=True)
            _log_weekly_send(week_key, trigger_mode, "FAILED", len(items), to_list, cc_list, subject, err_msg, sr_numbers)
            return {"success": False, "message": err_msg, "case_count": len(items)}


# ─────────────────────────────────────────────────────────────────
# BACKGROUND WEEKLY TUESDAY SCHEDULER
# ─────────────────────────────────────────────────────────────────
def check_and_run_scheduled_weekly_escalation(now_ist: datetime.datetime | None = None) -> dict:
    """Single scheduler tick — safe to call from background loop or unit tests."""
    now_ist = now_ist or _get_ist_now()
    settings = get_weekly_settings()
    if str(settings.get("auto_send_enabled", "false")).strip().lower() != "true":
        return {"ran": False, "reason": "auto_send_disabled"}

    try:
        sched_day = int(settings.get("schedule_day", "1"))
    except ValueError:
        sched_day = 1
    if now_ist.weekday() != sched_day:
        return {"ran": False, "reason": "not_scheduled_day"}

    t_parts = str(settings.get("schedule_time", "10:00")).split(":")
    hh = int(t_parts[0]) if len(t_parts) == 2 and t_parts[0].isdigit() else 10
    mm = int(t_parts[1]) if len(t_parts) == 2 and t_parts[1].isdigit() else 0
    if (now_ist.hour, now_ist.minute) < (hh, mm):
        return {"ran": False, "reason": "before_scheduled_time"}

    res = send_weekly_escalation_email(trigger_mode="auto", force_refresh=True)
    return {"ran": True, "result": res}


def start_weekly_escalation_scheduler():
    global _scheduler_started
    if _scheduler_started:
        return
    _scheduler_started = True

    def _loop():
        # Run an initial check 5s after startup so if Render wakes up on Tuesday >= schedule_time,
        # it sends immediately without waiting a full 60s cycle.
        time.sleep(5)
        while True:
            try:
                if _pg_available() and _fetch_claims_fn is not None:
                    check_and_run_scheduled_weekly_escalation()
            except Exception as exc:
                logger.error(f"[WEEKLY_ESC_SCHED] Unexpected loop error: {exc}", exc_info=True)
            time.sleep(60)

    t = threading.Thread(target=_loop, daemon=True, name="weekly-osg-escalation-scheduler")
    t.start()
    logger.info("[WEEKLY_ESC_SCHED] Background weekly escalation scheduler started.")


# ─────────────────────────────────────────────────────────────────
# ROUTES
# ─────────────────────────────────────────────────────────────────
@weekly_esc_bp.route("/weekly-escalation")
@_admin_required
def weekly_escalation_page():
    return render_template("weekly_escalation.html", sender_email=SENDER_EMAIL)


@weekly_esc_bp.route("/api/weekly-escalation/data", methods=["GET"])
@_admin_required
def api_weekly_escalation_data():
    try:
        refresh = request.args.get("refresh") == "true"
        settings = get_weekly_settings()
        items = collect_pending_escalation_claims(settings=settings, force_refresh=refresh)
        logs = _fetch_weekly_logs(limit=50)
        now_ist = _get_ist_now()
        subject = build_weekly_escalation_subject(items, settings, now_ist)
        _, html_preview = build_weekly_escalation_email_bodies(items, settings, now_ist)

        oldest_age = max((it["age_days"] for it in items), default=0)
        total_sent = sum(1 for l in logs if str(l.get("delivery_status", "")).upper() == "SENT" and l.get("trigger_mode") != "test")
        sched_info = _next_schedule_info(settings)

        # Strip follow_up_notes from API payload to keep responses light
        clean_items = [{k: v for k, v in it.items() if k != "follow_up_notes"} for it in items]

        return jsonify({
            "success": True,
            "sender_email": SENDER_EMAIL,
            "settings": {
                **settings,
                "auto_send_enabled": str(settings.get("auto_send_enabled", "false")).lower() == "true",
                "require_sr_no": str(settings.get("require_sr_no", "true")).lower() == "true",
                "attach_excel": str(settings.get("attach_excel", "true")).lower() == "true",
                "schedule_day": int(settings.get("schedule_day", "1")),
                "min_age_days": int(settings.get("min_age_days", "20")),
            },
            "schedule_info": sched_info,
            "stats": {
                "eligible_count": len(clean_items),
                "oldest_age": oldest_age,
                "total_sent": total_sent,
                "next_run_label": sched_info["next_run_label"],
            },
            "claims": clean_items,
            "preview": {
                "subject": subject,
                "to": parse_email_list(settings.get("to_emails", "")),
                "cc": parse_email_list(settings.get("cc_emails", "")),
                "html": html_preview,
            },
            "logs": logs,
        })
    except Exception as e:
        logger.error(f"[WEEKLY_ESC_API] Error loading data: {e}", exc_info=True)
        return jsonify({"success": False, "message": str(e)}), 500


@weekly_esc_bp.route("/api/weekly-escalation/settings", methods=["POST"])
@_admin_required
def api_weekly_escalation_save_settings():
    try:
        data = request.json or {}
        saved = save_weekly_settings(data)
        return jsonify({
            "success": True,
            "message": "Weekly escalation settings saved.",
            "settings": saved,
            "schedule_info": _next_schedule_info(saved),
        })
    except Exception as e:
        logger.error(f"[WEEKLY_ESC_API] Error saving settings: {e}", exc_info=True)
        return jsonify({"success": False, "message": str(e)}), 500


@weekly_esc_bp.route("/api/weekly-escalation/send", methods=["POST"])
@_admin_required
def api_weekly_escalation_send():
    try:
        data = request.json or {}
        mode = str(data.get("mode") or "test").strip().lower()
        if mode not in ("test", "manual"):
            return jsonify({"success": False, "message": "Invalid send mode."}), 400
        test_email = data.get("test_email")
        selected_ids = data.get("claim_ids")
        if selected_ids is not None and not isinstance(selected_ids, list):
            selected_ids = None
        res = send_weekly_escalation_email(
            trigger_mode=mode,
            test_recipient_override=test_email,
            selected_claim_ids=selected_ids,
            force_refresh=True,
        )
        return jsonify(res), (200 if res.get("success") else 400)
    except Exception as e:
        logger.error(f"[WEEKLY_ESC_API] Send error: {e}", exc_info=True)
        return jsonify({"success": False, "message": str(e)}), 500


@weekly_esc_bp.route("/api/weekly-escalation/download-excel", methods=["GET"])
@_admin_required
def api_weekly_escalation_download_excel():
    try:
        settings = get_weekly_settings()
        items = collect_pending_escalation_claims(settings=settings, force_refresh=False)
        xlsx_bytes, filename = build_weekly_escalation_excel(items, settings)
        return send_file(
            io.BytesIO(xlsx_bytes),
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        logger.error(f"[WEEKLY_ESC_API] Excel download error: {e}", exc_info=True)
        return jsonify({"success": False, "message": str(e)}), 500


@weekly_esc_bp.route("/api/weekly-escalation/cron-trigger", methods=["GET", "POST"])
def api_weekly_escalation_cron_trigger():
    """
    Token-protected endpoint so an external Tuesday cron / Apps Script trigger
    can wake Render Free and run the exact same weekly-locked Tuesday check.
    """
    import hmac

    expected = (os.environ.get("WEEKLY_ESC_CRON_SECRET") or "myg-weekly-esc-2026").strip()
    provided = (
        request.args.get("key")
        or request.headers.get("X-Cron-Key")
        or ((request.json or {}).get("key") if request.is_json else "")
        or ""
    ).strip()
    if not expected or not hmac.compare_digest(provided, expected):
        return jsonify({"success": False, "message": "Unauthorized"}), 403
    res = check_and_run_scheduled_weekly_escalation()
    return jsonify({"success": True, **res}), 200
