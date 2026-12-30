"""Multi-sheet live sync parser + Special BaaS/COCO SMS + 3-hr & 6PM report engine."""

from __future__ import annotations

import csv
import io
import json
import re
import urllib.parse
import urllib.request
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

import db

try:
    import requests
except ImportError:
    requests = None

try:
    import openpyxl
except ImportError:
    openpyxl = None


HEADER_ALIASES = {
    "slug": ["slug", "ticketid", "ticketno", "ticket", "tktid", "ticketnumber", "id", "cocoid", "caseid"],
    "complainant_id": ["complainantid", "driverid", "customerid", "complainant", "userid", "smartcardid"],
    "issue_category": ["issuecategory", "category", "type", "tickettype", "issuetype", "substatus"],
    "issue": ["issue", "description", "work", "kaam", "problem", "subject", "issuedescription", "remarks"],
    "zone": ["zone", "area", "hub", "location", "city", "station"],
    "created_at": ["createdat", "created", "createddate", "createdtime", "opentime", "date"],
    "assignee_employee_id": [
        "assigneeemployeeid", "assigneeid", "assignee", "uscid", "usc",
        "assignedto", "employeeid", "empid", "technician",
    ],
    "tat_limit": ["tatlimit", "tat", "duetime", "duedate", "deadline", "slalimit"],
    "assigned_at": ["assignedat", "assigned", "assignedtime", "assigneddate"],
    "no_of_efforts": ["noofefforts", "efforts", "effort", "attempts", "attemptcount"],
    "fom": ["fom", "manager", "tl", "supervisor", "owner"],
    "status": ["status", "tatstatus", "slastatus", "state", "ticketstatus"],
    "remaining_time": ["remainingtime", "remaining", "aging", "timeleft", "overdue"],
}


def _clean_header(h: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(h or "").strip().lower())


def _map_headers(raw_headers: List[str]) -> Dict[int, str]:
    cleaned = [_clean_header(h) for h in raw_headers]
    mapping: Dict[int, str] = {}
    used_fields = set()
    for idx, ch in enumerate(cleaned):
        for field, aliases in HEADER_ALIASES.items():
            if field in used_fields:
                continue
            if ch in aliases:
                mapping[idx] = field
                used_fields.add(field)
                break
    return mapping


def _looks_like_header(cells: List[str]) -> bool:
    hits = 0
    for c in cells:
        ch = _clean_header(c)
        if ch in (
            "slug", "ticketid", "complainantid", "driverid", "issuecategory",
            "assigneeemployeeid", "uscid", "tatlimit", "remainingtime", "noofefforts", "status",
        ):
            hits += 1
    return hits >= 2


def parse_tabular_rows(matrix: List[List[Any]]) -> List[Dict[str, Any]]:
    rows = [[str(c).strip() if c is not None else "" for c in r] for r in matrix]
    rows = [r for r in rows if any(cell for cell in r)]
    if not rows:
        return []

    header_idx = None
    for i in range(min(5, len(rows))):
        if _looks_like_header(rows[i]):
            header_idx = i
            break

    default_order = [
        "slug", "complainant_id", "issue_category", "issue", "zone",
        "created_at", "assignee_employee_id", "tat_limit", "assigned_at",
        "no_of_efforts", "fom", "status", "remaining_time",
    ]

    if header_idx is not None:
        col_map = _map_headers(rows[header_idx])
        data_rows = rows[header_idx + 1 :]
    else:
        col_map = {idx: name for idx, name in enumerate(default_order)}
        data_rows = rows

    parsed: List[Dict[str, Any]] = []
    for r in data_rows:
        item: Dict[str, Any] = {}
        for idx, field in col_map.items():
            item[field] = r[idx].strip() if idx < len(r) else ""
        slug = item.get("slug", "").strip()
        if not slug or _clean_header(slug) in ("slug", "ticketid"):
            continue
        parsed.append(item)
    return parsed


def parse_text_data(raw_text: str) -> List[Dict[str, Any]]:
    text = (raw_text or "").strip("\ufeff \r\n")
    if not text:
        return []
    first_lines = "\n".join(text.splitlines()[:5])
    delimiter = "\t" if first_lines.count("\t") >= first_lines.count(",") else ","
    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    return parse_tabular_rows(list(reader))


def parse_uploaded_bytes(filename: str, content: bytes, preferred_tab: str = "") -> List[Dict[str, Any]]:
    lower = (filename or "").lower()
    if lower.endswith((".xlsx", ".xlsm")):
        if openpyxl is None:
            raise RuntimeError("openpyxl is not installed for .xlsx files; upload CSV instead.")
        wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True, read_only=True)
        if preferred_tab and preferred_tab in wb.sheetnames:
            ws = wb[preferred_tab]
        elif "Ticket Pendence" in wb.sheetnames:
            ws = wb["Ticket Pendence"]
        else:
            ws = wb.active
        matrix = [list(r) for r in ws.iter_rows(values_only=True)]
        return parse_tabular_rows(matrix)
    text = content.decode("utf-8-sig", errors="replace")
    return parse_text_data(text)


def build_google_csv_url(sheet_url: str, tab_name: str = "Ticket Pendence") -> str:
    url = (sheet_url or "").strip()
    if not url:
        return ""
    if "output=csv" in url or "format=csv" in url or "tqx=out:csv" in url:
        return url
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", url)
    if not m:
        return url
    sheet_id = m.group(1)
    gm = re.search(r"gid=(\d+)", url)
    if gm:
        return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gm.group(1)}"
    encoded_tab = urllib.parse.quote(tab_name or "Ticket Pendence")
    return f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq?tqx=out:csv&sheet={encoded_tab}"


def fetch_and_sync_source(
    source_id: str = "main", override_url: str = "", tab_name: str = ""
) -> Dict[str, Any]:
    ds = db.get_data_source(source_id)
    settings = db.get_all_settings(mask_secrets=False)

    target_url = (
        override_url
        or (ds.get("csv_url") if ds else "")
        or (ds.get("sheet_url") if ds else "")
        or (settings.get("sheet_csv_url") if source_id == "main" else "")
        or (settings.get("sheet_url") if source_id == "main" else "")
        or ""
    ).strip()
    tab = (tab_name or (ds.get("tab_name") if ds else "") or db.SOURCE_TAB_NAME).strip()
    label = ds.get("name") if ds else source_id

    if not target_url:
        raise ValueError(f"Please add a Google Sheet URL or Published CSV URL for '{label}'.")

    csv_url = build_google_csv_url(target_url, tab)
    headers = {"User-Agent": "Mozilla/5.0 USC-Live-Dashboard/2.0"}

    if requests is not None:
        resp = requests.get(csv_url, headers=headers, timeout=20, allow_redirects=True)
        code, body, final_url = resp.status_code, resp.text, resp.url
    else:
        req = urllib.request.Request(csv_url, headers=headers)
        with urllib.request.urlopen(req, timeout=20) as r:
            code = r.status
            body = r.read().decode("utf-8-sig", errors="replace")
            final_url = r.geturl()

    if code in (401, 403) or ("accounts.google.com" in final_url) or ("show-login-page" in body[:5000]):
        raise PermissionError(
            f"'{label}' Google Sheet is private (401). "
            "Fix: In your own sheet use =IMPORTRANGE(...), then File -> Share -> Publish to web -> CSV, "
            "and paste that Published CSV URL here (or use Paste/Upload)."
        )
    if code >= 400:
        raise RuntimeError(f"Failed to fetch '{label}' (HTTP {code}).")

    rows = parse_text_data(body)
    if not rows:
        raise ValueError(f"'{label}' responded, but no valid ticket rows were found.")
    return db.sync_tickets_rows(rows, source_label=f"Live: {label}", mark_missing_closed=True, source_id=source_id)


def sync_all_configured_sources() -> Dict[str, Any]:
    sources = db.list_data_sources()
    summary = []
    for ds in sources:
        if not ds.get("auto_sync_enabled"):
            continue
        url = (ds.get("csv_url") or "").strip()
        if not url:
            continue
        try:
            res = fetch_and_sync_source(ds["slug"])
            summary.append({"source": ds["slug"], "ok": True, "message": res["message"]})
        except Exception as exc:
            db.log_sync_error(f"Auto-Sync: {ds['name']}", str(exc), source_id=ds["slug"])
            summary.append({"source": ds["slug"], "ok": False, "error": str(exc)})
    return {"ok": True, "results": summary}


# ---------------------- Reminder Message & Delivery ----------------------


def _is_within_quiet_hours(settings: Dict[str, str]) -> bool:
    if settings.get("quiet_hours_enabled", "0") != "1":
        return False
    now_hm = datetime.now().strftime("%H:%M")
    start = settings.get("quiet_start", "22:00")
    end = settings.get("quiet_end", "08:00")
    if start <= end:
        return start <= now_hm < end
    return now_hm >= start or now_hm < end


def _format_ticket_line(t: Dict[str, Any], idx: int) -> str:
    st = "BREACHED" if "breach" in (t.get("status") or "").lower() else "In TAT"
    btag = "[BaaS/COCO] " if t.get("is_priority_baas") == 1 else ""
    rem = t.get("remaining_time") or ""
    return (
        f"{idx}. {btag}{t['slug']} | {t.get('issue_category','')} - {t.get('issue','')} "
        f"| Zone:{t.get('zone','')} | {st} ({rem})"
    )


def build_message_for_group(
    usc_name: str,
    usc_id: str,
    tickets: List[Dict[str, Any]],
    settings: Dict[str, str],
    is_baas_group: bool = False,
) -> str:
    if is_baas_group and settings.get("baas_special_enabled", "1") == "1":
        interval = settings.get("baas_reminder_interval_minutes", "30")
        lines = "\n".join(_format_ticket_line(t, i + 1) for i, t in enumerate(tickets))
        tpl = settings.get("msg_template_baas") or db.DEFAULT_SETTINGS["msg_template_baas"]
        return (
            tpl.replace("{name}", usc_name)
            .replace("{usc_id}", usc_id)
            .replace("{count}", str(len(tickets)))
            .replace("{tickets_list}", lines)
            .replace("{interval}", str(interval))
        )

    interval = settings.get("reminder_interval_minutes", "30")
    if len(tickets) == 1:
        t = tickets[0]
        tpl = settings.get("msg_template_single") or db.DEFAULT_SETTINGS["msg_template_single"]
        return (
            tpl.replace("{name}", usc_name)
            .replace("{usc_id}", usc_id)
            .replace("{slug}", t.get("slug", ""))
            .replace("{complainant_id}", t.get("complainant_id", ""))
            .replace("{category}", t.get("issue_category", ""))
            .replace("{issue}", t.get("issue", ""))
            .replace("{zone}", t.get("zone", ""))
            .replace("{status}", t.get("status", ""))
            .replace("{remaining}", t.get("remaining_time", ""))
            .replace("{interval}", str(interval))
        )

    breached_count = sum(1 for t in tickets if "breach" in (t.get("status") or "").lower())
    lines = "\n".join(_format_ticket_line(t, i + 1) for i, t in enumerate(tickets))
    tpl = settings.get("msg_template_grouped") or db.DEFAULT_SETTINGS["msg_template_grouped"]
    return (
        tpl.replace("{name}", usc_name)
        .replace("{usc_id}", usc_id)
        .replace("{count}", str(len(tickets)))
        .replace("{breached_count}", str(breached_count))
        .replace("{tickets_list}", lines)
        .replace("{interval}", str(interval))
    )


def _send_via_provider(phone: str, message: str, settings: Dict[str, str]) -> Tuple[str, str]:
    provider = (settings.get("sms_provider") or "queue").lower().strip()
    clean_phone = db.normalize_phone(phone)

    if provider == "queue":
        return "QUEUED", "Free Queue Mode (ready for 1-click WhatsApp/SMS or Android SIM Gateway)"

    if not clean_phone or len(clean_phone) < 10:
        return "FAILED", "Invalid 10-digit phone number"

    try:
        if provider == "fast2sms":
            api_key = settings.get("fast2sms_api_key", "").strip()
            if not api_key:
                return "FAILED", "Fast2SMS API key not set in Settings"
            route = settings.get("fast2sms_route", "q").strip() or "q"
            r = requests.post(
                "https://www.fast2sms.com/dev/bulkV2",
                headers={"authorization": api_key, "Content-Type": "application/json"},
                json={"route": route, "message": message, "numbers": clean_phone},
                timeout=15,
            )
            ok = r.status_code == 200 and r.json().get("return") is True
            return ("SENT" if ok else "FAILED"), r.text[:300]

        if provider == "msg91":
            auth_key = settings.get("msg91_auth_key", "").strip()
            template_id = settings.get("msg91_template_id", "").strip()
            if not auth_key or not template_id:
                return "FAILED", "MSG91 Auth Key or Template ID missing in Settings"
            payload = {
                "template_id": template_id,
                "short_url": "0",
                "recipients": [{"mobiles": f"91{clean_phone}", "var1": message[:160]}],
            }
            if settings.get("msg91_sender_id"):
                payload["sender"] = settings["msg91_sender_id"].strip()
            r = requests.post(
                "https://control.msg91.com/api/v5/flow",
                headers={"authkey": auth_key, "Content-Type": "application/json"},
                json=payload,
                timeout=15,
            )
            return ("SENT" if 200 <= r.status_code < 300 else "FAILED"), r.text[:300]

        if provider == "twilio":
            sid = settings.get("twilio_account_sid", "").strip()
            token = settings.get("twilio_auth_token", "").strip()
            from_num = settings.get("twilio_from_number", "").strip()
            if not (sid and token and from_num):
                return "FAILED", "Twilio SID/Token/From number missing"
            r = requests.post(
                f"https://api.twilio.com/2010-04-01/Accounts/{sid}/Messages.json",
                auth=(sid, token),
                data={"From": from_num, "To": f"+91{clean_phone}", "Body": message},
                timeout=15,
            )
            return ("SENT" if 200 <= r.status_code < 300 else "FAILED"), r.text[:300]

        if provider == "webhook":
            webhook_url = settings.get("webhook_url", "").strip()
            if not webhook_url:
                return "FAILED", "Webhook / Android SMS Gateway URL missing"
            hdrs = {"Content-Type": "application/json"}
            if settings.get("webhook_api_key"):
                hdrs["x-api-key"] = settings["webhook_api_key"].strip()
                hdrs["Authorization"] = f"Bearer {settings['webhook_api_key'].strip()}"
            extra = settings.get("webhook_headers_json", "").strip()
            if extra:
                hdrs.update(json.loads(extra))
            r = requests.post(
                webhook_url,
                headers=hdrs,
                json={"recipients": [f"+91{clean_phone}"], "to": f"+91{clean_phone}", "phone": clean_phone, "message": message, "text": message},
                timeout=15,
            )
            return ("SENT" if 200 <= r.status_code < 300 else "FAILED"), r.text[:300]

        return "QUEUED", f"Unknown provider '{provider}' — kept in queue"
    except Exception as exc:
        return "FAILED", str(exc)[:300]


def run_reminder_cycle(
    force: bool = False, target_slug: str = "", target_usc_norm: str = ""
) -> Dict[str, Any]:
    """
    Sends/queues:
      - SPECIAL urgent closure SMS for BaaS / COCO Smart tickets (separate message!)
      - Standard grouped/single reminder SMS for regular pending tickets
    """
    settings = db.get_all_settings(mask_secrets=False)
    interval_min = max(1, int(settings.get("reminder_interval_minutes") or 30))
    baas_interval = max(1, int(settings.get("baas_reminder_interval_minutes") or interval_min))
    baas_special = settings.get("baas_special_enabled", "1") == "1"
    now = datetime.now()
    ts = now.strftime("%Y-%m-%d %H:%M:%S")
    cycle_id = now.strftime("CYC-%Y%m%d-%H%M%S")

    if not force and not target_slug and not target_usc_norm:
        if settings.get("reminder_enabled", "1") != "1":
            return {"ok": True, "skipped": True, "reason": "Reminders paused in Settings", "processed_groups": 0}
        if _is_within_quiet_hours(settings):
            return {"ok": True, "skipped": True, "reason": "Quiet hours active", "processed_groups": 0}

    only_mapped = settings.get("only_mapped_uscs", "1") == "1"
    mode = settings.get("reminder_mode", "grouped")
    provider = (settings.get("sms_provider") or "queue").lower()

    with db._db_lock:
        conn = db.get_conn()
        try:
            where = ["t.is_open = 1"]
            params: List[Any] = []
            if target_slug:
                where.append("t.slug = ?")
                params.append(target_slug)
            if target_usc_norm:
                where.append("t.usc_id_norm = ?")
                params.append(db.normalize_usc_id(target_usc_norm))
            open_tickets = [
                dict(r)
                for r in conn.execute(
                    f"""
                    SELECT t.*,
                        u.name AS usc_name, u.phone AS usc_phone,
                        u.sms_enabled AS usc_sms_enabled
                    FROM tickets t
                    LEFT JOIN usc_directory u ON u.usc_id_norm = t.usc_id_norm
                    WHERE {' AND '.join(where)}
                    ORDER BY t.usc_id_norm, t.is_priority_baas DESC, CASE WHEN LOWER(t.status) LIKE '%breach%' THEN 0 ELSE 1 END
                    """,
                    params,
                ).fetchall()
            ]
        finally:
            conn.close()

    eligible: List[Dict[str, Any]] = []
    for t in open_tickets:
        has_phone = bool(t.get("usc_phone"))
        if only_mapped and not has_phone and not target_slug and not target_usc_norm:
            continue
        if has_phone and t.get("usc_sms_enabled") == 0 and not target_slug and not target_usc_norm:
            continue
        eff_interval = baas_interval if (t.get("is_priority_baas") == 1 and baas_special) else interval_min
        if not force and not target_slug and not target_usc_norm and t.get("last_reminded_at"):
            try:
                last_dt = datetime.strptime(t["last_reminded_at"], "%Y-%m-%d %H:%M:%S")
                if (now - last_dt).total_seconds() < (eff_interval - 1) * 60:
                    continue
            except ValueError:
                pass
        eligible.append(t)

    # Split BaaS/COCO Smart tickets so they ALWAYS get their special urgent closure SMS
    groups: List[Tuple[str, str, str, List[Dict[str, Any]], bool]] = []
    if mode == "per_ticket" or target_slug:
        for t in eligible:
            groups.append((
                t["usc_id_norm"] or "UNKNOWN",
                t.get("usc_name") or t.get("assignee_employee_id") or "USC",
                t.get("usc_phone") or "",
                [t],
                bool(t.get("is_priority_baas") == 1 and baas_special),
            ))
    else:
        buckets: Dict[Tuple[str, bool], List[Dict[str, Any]]] = {}
        for t in eligible:
            is_b = bool(t.get("is_priority_baas") == 1 and baas_special)
            buckets.setdefault((t["usc_id_norm"] or "UNKNOWN", is_b), []).append(t)
        for (norm, is_b), tlist in buckets.items():
            sample = tlist[0]
            groups.append((
                norm,
                sample.get("usc_name") or sample.get("assignee_employee_id") or norm,
                sample.get("usc_phone") or "",
                tlist,
                is_b,
            ))

    sent_count = queued_count = failed_count = baas_groups = 0
    results = []

    with db._db_lock:
        conn = db.get_conn()
        try:
            for norm, usc_name, phone, tlist, is_baas_group in groups:
                if is_baas_group:
                    baas_groups += 1
                msg = build_message_for_group(usc_name, norm, tlist, settings, is_baas_group=is_baas_group)
                slugs = [x["slug"] for x in tlist]
                if not phone:
                    status, resp = "SKIPPED", "USC phone number not added yet"
                else:
                    status, resp = _send_via_provider(phone, msg, settings)

                if status == "SENT":
                    sent_count += 1
                elif status == "QUEUED":
                    queued_count += 1
                elif status == "FAILED":
                    failed_count += 1

                conn.execute(
                    """
                    INSERT INTO reminder_logs (
                        cycle_id, usc_id_norm, usc_name, phone, ticket_slugs,
                        ticket_count, channel, status, message, provider_response,
                        is_priority_baas, created_at, sent_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        cycle_id, norm, usc_name, phone, ", ".join(slugs), len(slugs),
                        ("BAAS-" if is_baas_group else "") + provider.upper(),
                        status, msg, resp, 1 if is_baas_group else 0,
                        ts, ts if status == "SENT" else "",
                    ),
                )

                if status in ("SENT", "QUEUED"):
                    for sl in slugs:
                        conn.execute(
                            "UPDATE tickets SET reminder_count=reminder_count+1, last_reminded_at=? WHERE slug=?",
                            (ts, sl),
                        )

                results.append({"usc_id": norm, "name": usc_name, "is_baas": is_baas_group, "status": status})

            if not target_slug and not target_usc_norm:
                next_dt = (now + timedelta(minutes=interval_min)).strftime("%Y-%m-%d %H:%M:%S")
                conn.execute("UPDATE settings SET value=? WHERE key='last_reminder_run_at'", (ts,))
                conn.execute("UPDATE settings SET value=? WHERE key='next_reminder_run_at'", (next_dt,))
            conn.commit()
        finally:
            conn.close()

    return {
        "ok": True,
        "cycle_id": cycle_id,
        "provider": provider,
        "processed_groups": len(groups),
        "baas_groups": baas_groups,
        "sent_count": sent_count,
        "queued_count": queued_count,
        "failed_count": failed_count,
        "results": results,
    }


def dispatch_report_if_configured(report: Dict[str, Any]) -> None:
    """Optionally push 3-hr / 6PM work monitor summary to admin_report_phone."""
    settings = db.get_all_settings(mask_secrets=False)
    if settings.get("send_admin_report_sms", "0") != "1":
        return
    phone = settings.get("admin_report_phone", "").strip()
    if not phone:
        return
    text = report.get("summary_text", "")
    status, resp = _send_via_provider(phone, text, settings)
    ts = db.now_str()
    with db._db_lock:
        conn = db.get_conn()
        try:
            conn.execute(
                """
                INSERT INTO reminder_logs (
                    cycle_id, usc_id_norm, usc_name, phone, ticket_slugs,
                    ticket_count, channel, status, message, provider_response,
                    is_priority_baas, created_at, sent_at
                ) VALUES (?, 'ADMIN', 'Work Report Digest', ?, ?, 0, 'REPORT', ?, ?, ?, 0, ?, ?)
                """,
                (
                    report.get("report_type", "REPORT"), db.normalize_phone(phone),
                    report.get("title", "Work Report"), status, text, resp,
                    ts, ts if status == "SENT" else "",
                ),
            )
            conn.commit()
        finally:
            conn.close()


def check_scheduled_reports() -> Optional[Dict[str, Any]]:
    """Generate 3-hour work monitor snapshots & dedicated 6:00 PM EOD closing report."""
    settings = db.get_all_settings(mask_secrets=False)
    now = datetime.now()
    today = now.strftime("%Y-%m-%d")
    hour = now.hour

    # 6:00 PM Daily Closing Report
    if settings.get("auto_report_6pm_enabled", "1") == "1" and hour == 18:
        key_6pm = f"{today}-18"
        if settings.get("last_6pm_report_key") != key_6pm:
            rep = db.generate_work_report("6PM_EOD", key_6pm)
            dispatch_report_if_configured(rep)
            return rep

    # Every 3 Hours Monitor (default 9, 12, 15, 18, 21)
    if settings.get("auto_report_3hr_enabled", "1") == "1":
        raw_hours = settings.get("report_hours", "9,12,15,18,21")
        hours = set()
        for part in raw_hours.split(","):
            part = part.strip()
            if part.isdigit():
                hours.add(int(part))
        if hour in hours:
            key_3hr = f"{today}-{hour:02d}"
            if settings.get("last_3hr_report_key") != key_3hr:
                rep = db.generate_work_report("3HR", key_3hr)
                dispatch_report_if_configured(rep)
                return rep
    return None


def mark_log_sent(log_id: int) -> bool:
    ts = db.now_str()
    with db._db_lock:
        conn = db.get_conn()
        try:
            cur = conn.execute("UPDATE reminder_logs SET status='MANUAL_SENT', sent_at=? WHERE id=?", (ts, log_id))
            conn.commit()
            return cur.rowcount > 0
        finally:
            conn.close()


def send_test_sms(phone: str, message: str = "") -> Dict[str, Any]:
    settings = db.get_all_settings(mask_secrets=False)
    clean_phone = db.normalize_phone(phone)
    if len(clean_phone) < 10:
        raise ValueError("Enter a valid 10-digit mobile number for testing.")
    body = message.strip() or "Test Alert from USC Live Ticket Control Tower: Auto SMS setup is working!"
    status, resp = _send_via_provider(clean_phone, body, settings)
    ts = db.now_str()
    with db._db_lock:
        conn = db.get_conn()
        try:
            conn.execute(
                """
                INSERT INTO reminder_logs (
                    cycle_id, usc_id_norm, usc_name, phone, ticket_slugs,
                    ticket_count, channel, status, message, provider_response,
                    is_priority_baas, created_at, sent_at
                ) VALUES ('TEST', 'TEST', 'Test Message', ?, 'TEST', 0, ?, ?, ?, ?, 0, ?, ?)
                """,
                (
                    clean_phone, (settings.get("sms_provider") or "queue").upper(),
                    status, body, resp, ts, ts if status == "SENT" else "",
                ),
            )
            conn.commit()
        finally:
            conn.close()
    return {"ok": status != "FAILED", "status": status, "response": resp}
