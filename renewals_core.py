#!/usr/bin/env python3
"""
Renewal Notifications Email SMS and PDF - Groups or Renewal Date - renewals engine

Contacts come from one of two places, chosen on the page:
  * an Act! group (optionally with its subgroups). Each contact's renewal date is the
    Act! custom field named in app_settings.json (contract_end), or
  * renewal due support calls: Act! "Support" calls that are Open or In Progress. The
    call's Date Open is the renewal due date, one row per contact linked to the call.
Either list can be narrowed to renewals due in a date range.

On a send it:
  1. emails each chosen contact their renewal reminder, with their PDF letter,
     through Microsoft Graph API (graph_mail_sender.py),
  2. schedules SMS follow-ups (sms_followup.py) and records History in Act!,
  3. builds an Excel report in ./output and uploads it to OneDrive,
  4. emails you a summary, also through Microsoft Graph API.

    python renewals_core.py --auto     # the scheduled automatic send
"""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
from datetime import date, datetime, timedelta
from html import escape
from pathlib import Path
from typing import Callable, Optional
from urllib.parse import quote

FROZEN = getattr(sys, "frozen", False)  # True when running as the built .exe
# As an .exe, __file__ is a temp folder, so use the folder the .exe sits in.
SCRIPT_DIR = Path(sys.executable if FROZEN else __file__).resolve().parent
AUTO_LOG = SCRIPT_DIR / "auto_send_log.txt"
if __name__ == "__main__" and "--auto" in sys.argv:
    # Run by Windows Task Scheduler with no window: write everything (even a failed import) to a log.
    try:
        sys.stdout = sys.stderr = open(AUTO_LOG, "a", encoding="utf-8", buffering=1)
    except OSError:
        pass
# Stand-alone app: the helper code (lib), the .env and the Microsoft sign-in cache are
# all in this folder. Nothing is read from any other app.
ALERT_APP = SCRIPT_DIR / "lib"
sys.path.insert(0, str(ALERT_APP))

from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Font  # noqa: E402

from act_client import ActApiError, ActClient  # noqa: E402
from alert_report import (  # noqa: E402
    DISPLAY_TZ,
    SUPPORT_ENTITY,
    _write_sheet,
    companies,
    contacts,
    local_date,
    make_client,
    normalize_status,
    parse_dt,
)
from alert_report import load_env as _load_env  # noqa: E402
from onedrive_upload import OneDriveUploadError, upload_to_onedrive  # noqa: E402

sys.path.insert(0, str(SCRIPT_DIR))
import graph_mail_sender as outlook_mail  # noqa: E402  # Graph API sender, same interface as old outlook_mail
import pdf_letter  # noqa: E402
from graph_mail_sender import GraphMailError as OutlookError  # noqa: E402

ENV_PATH = SCRIPT_DIR / ".env"
MSAL_CACHE = SCRIPT_DIR / ".msal_token_cache.bin"


def load_env(env_path: Optional[Path] = None) -> None:
    _load_env(env_path or ENV_PATH)

OUTPUT_DIR = SCRIPT_DIR / "output"
ONEDRIVE_FOLDER = "Act CRM Subscription Renewals"
DAYS_DEFAULT = 30
SETTINGS_PATH = SCRIPT_DIR / "app_settings.json"


def app_settings() -> dict:
    return json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))

SIGNATURE = ["Patrick Lennon", "Smarter Business"]
PHONE = "087 236 3803"

RENEWAL_COLUMNS = [("Membership No", 18), ("Company", 28), ("Contact", 24), ("Email", 30), ("Mobile", 16),
                   ("Product", 20), ("Renewal Due", 13), ("Days Until Due", 14),
                   ("Reminder", 40), ("PDF Letter", 36), ("SMS Follow-up", 40)]


CALL_STATUSES = ("Open", "In Progress")
CALLS_NAME = "Renewal due support calls"


def from_calls(scope: dict) -> bool:
    return scope.get("source") == "calls"


def open_call(call: dict) -> bool:
    return normalize_status(call.get("status")).lower() in {s.lower() for s in CALL_STATUSES}


# -- data pull -----------------------------------------------------------------


def list_groups(client: ActClient) -> list[dict]:
    groups = client.list_all("groups", select="id,name,parentID,hasSubgroups,hierarchyLevel")
    return sorted(({"id": g["id"], "name": g.get("name") or "", "hasSubgroups": bool(g.get("hasSubgroups"))}
                   for g in groups), key=lambda g: g["name"].lower())


def _paged(client: ActClient, path: str) -> list[dict]:
    out, seen, skip = [], set(), 0
    while True:
        page = client._request("GET", path, query={"$top": 200, "$skip": skip})
        page = page if isinstance(page, list) else []
        new = [x for x in page if x.get("id") not in seen]
        seen.update(x.get("id") for x in new)
        out += new
        if len(page) < 200 or not new:
            return out
        skip += len(page)


def group_contacts(client: ActClient, group_id: str, subgroups: bool = False) -> list[dict]:
    ids = [quote(str(group_id), safe="")]
    if subgroups:
        todo = list(ids)
        while todo:
            for sg in _paged(client, f"/api/groups/{todo.pop()}/associated-groups"):
                if sg["id"] not in ids:
                    ids.append(sg["id"])
                    todo.append(sg["id"])
    found = {}
    for gid in ids:
        for c in _paged(client, f"/api/groups/{gid}/contacts"):
            found.setdefault(c["id"], c)
    return list(found.values())


def renewal_date(contact: dict, field: str) -> Optional[date]:
    value = (contact.get("customFields") or {}).get(field)
    return local_date(parse_dt(value)) if value else None


def window(days: Optional[int] = DAYS_DEFAULT, start: Optional[date] = None, end: Optional[date] = None,
           today: Optional[date] = None) -> tuple[date, Optional[date], Optional[date]]:
    """(today, start, end). days=None with no dates means any renewal date: (today, None, None)."""
    today = today or datetime.now(DISPLAY_TZ).date()
    if days is None and not start and not end:
        return today, None, None
    start = start or today
    end = end or start + timedelta(days=days or DAYS_DEFAULT)
    if end < start:
        raise ValueError("The end date is before the start date.")
    return today, start, end


def window_label(scope: dict) -> str:
    start, end, today = scope["start"], scope["end"], scope["today"]
    if start is None:
        dates = "all renewal dates"
    elif start == today:
        dates = f"due in the next {(end - start).days} days"
    else:
        dates = f"due {start:%d %b %Y} to {end:%d %b %Y}"
    if from_calls(scope) and start is None:
        dates = "any Date Open"
    return f"{scope['group_name']}, {dates}"


def find_renewals(client: ActClient, scope: dict) -> list[dict]:
    """One row per contact in the group. With a date range, only contacts whose renewal
    date falls inside it; with none, everyone, including those with no renewal date.
    For the support call source see find_call_renewals."""
    if from_calls(scope):
        return find_call_renewals(client, scope)
    settings = app_settings()
    field, product = settings["renewal_date_field"], settings.get("product_name") or "subscription"
    membership = pdf_letter.load_config().get("membership_no_field", "")
    start, end, today = scope["start"], scope["end"], scope["today"]
    rows = []
    for c in group_contacts(client, scope["group_id"], scope.get("subgroups", False)):
        due = renewal_date(c, field)
        if start is not None and (due is None or not start <= due <= end):
            continue
        custom = c.get("customFields") or {}
        name = c.get("fullName") or ""
        rows.append({
            "Membership No": str(custom.get(membership) or ""),
            "Contact": name,
            "Company": c.get("company") or "",
            "First Name": c.get("salutation") or c.get("firstName") or name,
            "Email": (c.get("emailAddress") or "").strip(),
            "Opted Out": bool(c.get("aemOptOut")),
            "Product": product,
            "Renewal Due": due,
            "Days Until Due": (due - today).days if due else None,
            "Mobile": (c.get("mobilePhone") or "").strip(),
            "_mobile_cc": c.get("mobileCountryCode"),
            "_contact_id": c.get("id"),
            "_custom": custom,  # for the email template; not in the report
            "_address": c.get("businessAddress") or {},  # for the PDF letter
        })
    rows.sort(key=lambda r: (r["Renewal Due"] or date.max, r["Contact"].lower()))
    return rows


def find_call_renewals(client: ActClient, scope: dict) -> list[dict]:
    """One row per Open / In Progress support call x linked contact, due on the call's
    Date Open. Calls with a blank Date Open, or with no contact linked, don't match."""
    settings = app_settings()
    product = settings.get("product_name") or "subscription"
    membership = pdf_letter.load_config().get("membership_no_field", "")
    start, end, today = scope["start"], scope["end"], scope["today"]
    people: dict = {}
    rows = []
    for call in client.list_all(SUPPORT_ENTITY):
        if not open_call(call):
            continue
        due = local_date(parse_dt(call.get("date_open")))
        if due is None or (start is not None and not start <= due <= end):
            continue
        for link in call.get("contacts") or []:
            if not isinstance(link, dict) or not link.get("id"):
                continue
            cid = link["id"]
            if cid not in people:
                try:
                    people[cid] = client.get("contacts", cid) or {}
                except ActApiError as e:
                    print(f"  ! could not read contact {cid}: {e}", file=sys.stderr)
                    people[cid] = {}
            c = people[cid]
            custom = c.get("customFields") or {}
            name = c.get("fullName") or link.get("displayName") or ""
            rows.append({
                "Ticket No": str(call.get("ticket_no") or ""),
                "Membership No": str(custom.get(membership) or ""),
                "Contact": name,
                "Company": companies(call) or c.get("company") or "",
                "First Name": c.get("salutation") or c.get("firstName") or name,
                "Email": (c.get("emailAddress") or "").strip(),
                "Opted Out": bool(c.get("aemOptOut")),
                "Product": product,
                "Renewal Due": due,
                "Days Until Due": (due - today).days,
                "Mobile": (c.get("mobilePhone") or "").strip(),
                "_mobile_cc": c.get("mobileCountryCode"),
                "_contact_id": cid,
                "_call_id": call.get("id"),
                "_custom": custom,
                "_address": c.get("businessAddress") or {},
            })
    rows.sort(key=lambda r: (r["Renewal Due"], r["Contact"].lower()))
    return rows


# -- workbook ------------------------------------------------------------------


def criteria_lines(scope: dict) -> list[str]:
    if from_calls(scope):
        start, end = scope["start"], scope["end"]
        dates = ("Any Date Open" if start is None else
                 f"Date Open from {start:%d %b %Y} to {end:%d %b %Y} ({(end - start).days} days)")
        return [f"Act! support calls with status {' or '.join(CALL_STATUSES)}",
                f"{dates} (the call's Date Open is the renewal due date)"]
    field = app_settings()["renewal_date_field"]
    line = f"Contacts in the Act! group: {scope['group_name']}" + (" (with subgroups)" if scope.get("subgroups") else "")
    start, end = scope["start"], scope["end"]
    dates = ("All renewal dates" if start is None else
             f"Renewal date from {start:%d %b %Y} to {end:%d %b %Y} ({(end - start).days} days)")
    return [line, f"{dates} (Act! field {field})"]


def build_workbook(renewals, criteria, path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Renewals"
    ticket = [("Ticket No", 14)] if any("Ticket No" in r for r in renewals) else []
    _write_sheet(ws, ticket + RENEWAL_COLUMNS, renewals)
    ws_c = wb.create_sheet("Report Criteria")
    ws_c.append(["Act CRM Subscription Renewals"])
    ws_c["A1"].font = Font(name="Arial", bold=True, size=13)
    ws_c.append([f"Generated {datetime.now(DISPLAY_TZ):%d %b %Y %H:%M}"])
    ws_c.append([])
    for line in criteria:
        ws_c.append([line])
    ws_c.column_dimensions["A"].width = 100
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


# -- email ---------------------------------------------------------------------


def _html_table(columns, rows) -> str:
    head = "".join(f'<th style="text-align:left;padding:4px 8px;background:#1F4E78;color:#fff">{escape(c)}</th>'
                   for c in columns)
    body = ""
    for r in rows:
        cells = "".join(
            f'<td style="padding:4px 8px;border-bottom:1px solid #E1E7EF">'
            f'{escape(v.strftime("%d %b %Y") if isinstance(v, date) else str(v if v is not None else ""))}</td>'
            for v in (r.get(c) for c in columns))
        body += f"<tr>{cells}</tr>"
    return f'<table style="border-collapse:collapse;font-size:13px"><tr>{head}</tr>{body}</table>'


def report_email_html(link: Optional[str], renewals, criteria, errors=()) -> str:
    n = len(renewals)
    n_sent = sum(1 for r in renewals if (r.get("Reminder") or "").startswith("Sent"))
    parts = ["<p>Hi Patrick,</p>",
             f"<p><strong>{n}</strong> contact{'' if n == 1 else 's'} in this renewal list: "
             f" <strong>{n_sent}</strong> reminder email{'' if n_sent == 1 else 's'} sent, "
             f"<strong>{n - n_sent}</strong> not sent. All {n} are listed below.</p>"]
    if link:
        parts.append(f'<p><a href="{link}"><strong>Open the full Excel report</strong></a></p>')
    if renewals:
        ticket = ["Ticket No"] if any("Ticket No" in r for r in renewals) else []
        parts.append(_html_table(ticket + ["Membership No", "Company", "Contact", "Email", "Product", "Renewal Due",
                                  "Days Until Due", "Reminder", "PDF Letter", "SMS Follow-up"], renewals))
    else:
        parts.append("<p>No contacts matched.</p>")
    if errors:
        parts.append("<p><strong>Problems:</strong><br>" + "<br>".join(escape(e) for e in errors) + "</p>")
    parts.append("<p><strong>Report criteria:</strong><br>" + "<br>".join(escape(l) for l in criteria) + "</p>")
    return "\n".join(parts)


# -- reminder email template -----------------------------------------------------
# If reminder_email.txt is in the app folder, its text is used for the reminder emails;
# otherwise the built-in wording below is. See that file for the placeholders.

TEMPLATE_PATH = SCRIPT_DIR / "reminder_email.txt"
_PLACEHOLDER = re.compile(r"\{([^{}\n]+)\}")
_LINK = re.compile(r"\[([^\]\n]+)\]\((https?://[^)\s]+)\)")


def load_template() -> Optional[tuple[str, str, bool]]:
    """(subject, body text, test mode) from reminder_email.txt, or None if there is no such file.
    Test mode ("Test mode: on"): a field that is blank in Act! is written as its name
    (e.g. COURSE_TITLE) and the contact can still be emailed."""
    if not TEMPLATE_PATH.exists():
        return None
    lines = [l for l in TEMPLATE_PATH.read_text(encoding="utf-8-sig").splitlines()
             if not l.lstrip().startswith("#")]
    test_mode = False
    kept = []
    for l in lines:
        m = re.match(r"\s*test\s*mode\s*:\s*(\w+)", l, re.IGNORECASE)
        if m:
            test_mode = m.group(1).lower() in ("on", "yes", "true", "1")
        else:
            kept.append(l)
    lines = kept
    while lines and not lines[0].strip():
        lines.pop(0)
    subject = ""
    if lines and lines[0].lower().startswith("subject:"):
        subject = lines.pop(0)[len("subject:"):].strip()
    return subject, "\n".join(lines).strip(), test_mode


def _norm(name: str) -> str:
    """Field-name key: Act names custom fields like course_title, or cust_coursetitle_0123."""
    n = re.sub(r"^cust_|_\d+$", "", name.strip().lower())
    return re.sub(r"[^a-z0-9]", "", n)


def _format_value(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "Yes" if v else "No"
    s = str(v).strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}", s):  # a date from Act -> 10 January 2027
        d = local_date(parse_dt(s))
        if d:
            return f"{d.day} {d:%B %Y}"
    return s


def _placeholder_value(r: dict, name: str) -> str:
    key = name.strip()
    if key.upper().startswith("CONTACT.CUSTOMFIELDS/"):
        want = _norm(key.split("/", 1)[1])
        for k, v in (r.get("_custom") or {}).items():
            if _norm(k) == want:
                return _format_value(v)
        return ""
    simple = {
        "FIRST_NAME": r.get("First Name"), "CONTACT_NAME": r.get("Contact"),
        "COMPANY": r.get("Company"), "PRODUCT": r.get("Product"),
        "RENEWAL_DUE": r.get("Renewal Due"),
    }
    v = simple.get(key.upper().replace(" ", "_"))
    if isinstance(v, date):
        return f"{v.day} {v:%B %Y}"
    return _format_value(v)


def template_missing(r: dict, template: tuple[str, str]) -> list[str]:
    """Placeholders in the template that are blank for this contact."""
    names = _PLACEHOLDER.findall(template[0] + "\n" + template[1])
    missing = []
    for n in names:
        label = n.split("/", 1)[-1].strip()
        if not _placeholder_value(r, n) and label not in missing:
            missing.append(label)
    return missing


def _fill(text: str, r: dict, test_mode: bool = False) -> str:
    def value(m):
        v = _placeholder_value(r, m.group(1))
        if not v and test_mode:
            return m.group(1).split("/", 1)[-1].strip()  # e.g. COURSE_TITLE
        return v
    return _PLACEHOLDER.sub(value, text)


def _text_to_html(text: str) -> str:
    paras = [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]
    out = []
    for p in paras:
        h = escape(p)
        h = _LINK.sub(lambda m: f'<a href="{m.group(2)}">{m.group(1)}</a>', h)
        out.append("<p>" + h.replace("\n", "<br>") + "</p>")
    return "\n".join(out)


def reminder(r: dict) -> tuple[str, str]:
    """(subject, html body) for one contact's renewal reminder."""
    template = load_template()
    if template:
        test_mode = template[2]
        subject = re.sub(r"\s+", " ", _fill(template[0], r, test_mode)).strip() or "Renewal reminder"
        return subject, _text_to_html(_fill(template[1], r, test_mode))
    due = f"{r['Renewal Due'].day} {r['Renewal Due']:%B %Y}"
    subject = f"Your {r['Product']} renewal is due on {due}"
    body = (
        f"<p>Hi {escape(r['First Name'])},</p>"
        f"<p>This is a friendly reminder that your {escape(r['Product'])} renewal is due on <b>{due}</b>.</p>"
        "<p>If you'd like to go ahead with the renewal, or if you have any questions about your "
        f"subscription, just reply to this email or call me on {PHONE}.</p>"
        f"<p>Kind regards,<br>{'<br>'.join(escape(s) for s in SIGNATURE)}</p>"
    )
    return subject, body


# -- Act! history ----------------------------------------------------------------
# After a send, each contact gets a History record in Act!: Result "E-mail sent" with the
# email's subject as Regarding, or Result "E-mail not sent" with "Not sent <product> and
# renewal <date>". Both results must exist in the Act! database's history Result list.
# Set ACT_HISTORY=off in .env to switch this off.

HISTORY_APP = "Renewal Notifications Email SMS and PDF - Groups or Renewal Date"
HISTORY_SENT, HISTORY_NOT_SENT = "E-mail sent", "E-mail not sent"
# Not recorded: nothing new happened to the contact, or the app itself wasn't set up.
_NO_HISTORY = ("Not sent - duplicate", "Not sent - reminder already sent", "Not sent - email isn't set up")


def history_on() -> bool:
    return (os.environ.get("ACT_HISTORY") or "on").strip().lower() not in ("off", "no", "false", "0")


def history_entry(r: dict) -> Optional[tuple[str, str, str]]:
    """(result, regarding, details) to record for this row, or None for no history."""
    status = r.get("Reminder") or ""
    if status.startswith("Sent "):
        letter = r.get("PDF Letter") or ""
        extra = f" with PDF letter {letter}" if letter.lower().endswith(".pdf") else ""
        return HISTORY_SENT, reminder(r)[0], f"Renewal reminder emailed to {r['Email']}{extra} by {HISTORY_APP}."
    if status.startswith(_NO_HISTORY) or not status.startswith(("Not sent", "Failed")):
        return None
    due = r["Renewal Due"]
    when = f"and renewal {due.day} {due:%B %Y}" if due else "- no renewal date"
    regarding = " ".join(x for x in ("Not sent", r.get("Product") or "", when) if x)
    return HISTORY_NOT_SENT, regarding, f"{status} ({HISTORY_APP})."


def record_history(rows: list, log: Callable[[str], None] = print) -> list[str]:
    """Write the History records to Act!. Returns error messages; a row that was recorded
    gets "_history" set to the result."""
    entries = [(r, e) for r in rows if r.get("_contact_id") for e in [history_entry(r)] if e]
    if not entries:
        return []
    errors = []
    try:
        client = make_client()
        types = {_norm(t.get("name") or ""): t for t in client.list("historytypes") if isinstance(t, dict)}
    except (ActApiError, OSError) as e:
        return [f"Act! history not updated: {e}"]
    for name in sorted({e[0] for _, e in entries}):
        if _norm(name) not in types:
            errors.append(f'Act! history not updated for "{name}": add "{name}" to the history Result list in Act!.')
    log("Updating contact history in Act!...")
    now = datetime.now(DISPLAY_TZ).astimezone().isoformat(timespec="seconds")
    done = 0
    for r, (name, regarding, details) in entries:
        t = types.get(_norm(name))
        if not t:
            continue
        try:
            client._request("POST", "/api/history", body={
                "regarding": regarding[:255], "details": details, "isPrivate": False,
                "historyTypeID": t["id"], "historyType": {"id": t["id"], "name": t.get("name")},
                "startTime": now, "endTime": now,
                "contacts": [{"id": r["_contact_id"]}],
            })
            r["_history"] = t.get("name")
            done += 1
        except (ActApiError, OSError) as e:
            errors.append(f"Act! history not updated for {r['Contact']}: {e}")
    log(f"  {done} history record{'' if done == 1 else 's'} added in Act!")
    for e in errors:
        log(f"! {e}")
    return errors


# -- main entry point ----------------------------------------------------------


def collect(scope: dict, log: Callable[[str], None] = print) -> tuple[list, list]:
    """Read the group and decide who can get a reminder.
    Returns (renewals, targets); targets are the rows a reminder can go to.
    Each row's "Reminder" column records what happened, for the workbook and summary email."""
    log(f"Reading Act! {'support calls' if from_calls(scope) else 'contacts'}: {window_label(scope)}...")
    renewals = find_renewals(make_client(), scope)
    log(f"  {len(renewals)} contact{'' if len(renewals) == 1 else 's'} found")
    for r in renewals:
        due = f"{r['Renewal Due']:%d %b %Y}" if r["Renewal Due"] else "no renewal date"
        ticket = f"{r['Ticket No']}: " if r.get("Ticket No") else ""
        log(f"  - {ticket}{r['Contact']} ({r['Email'] or 'no email'}) {due}")

    # One reminder per email address per due date; skip contacts we can't or shouldn't email.
    template = load_template()
    targets, seen = [], set()
    for r in renewals:
        if not r["Email"]:
            r["Reminder"] = "Not sent - no email address in Act"
        elif r["Opted Out"]:
            r["Reminder"] = "Not sent - contact opted out of email"
        elif not r["Renewal Due"]:
            r["Reminder"] = "Not sent - no renewal date in Act"
        elif (r["Email"].lower(), r["Renewal Due"]) in seen:
            r["Reminder"] = "Not sent - duplicate of another row"
        elif template and not template[2] and (missing := template_missing(r, template)):
            r["Reminder"] = (f"Not sent - {' and '.join(missing)} "
                             f"{'is' if len(missing) == 1 else 'are'} blank in Act")
        else:
            seen.add((r["Email"].lower(), r["Renewal Due"]))
            r["Reminder"] = "Ready to send"
            targets.append(r)
        if r["Reminder"] != "Ready to send":
            log(f"  ! {r['Contact']} - {r['Reminder']}")
    return renewals, targets


# -- automatic send to all ------------------------------------------------------
# Settings are saved in auto_send.json. When it's switched on, a Windows Task Scheduler
# task runs "renewals_core.py --auto" on the chosen days at the chosen
# time; each run emails every contact who can get a reminder, unless one was already sent
# for that renewal (sent_reminders.json), then saves, uploads and emails the report.

AUTO_PATH = SCRIPT_DIR / "auto_send.json"
SENT_PATH = SCRIPT_DIR / "sent_reminders.json"
TASK_NAME = "Renewal Notifications Email SMS and PDF - Groups or Renewal Date - Auto Send"
TASK_FOLDER = "\\Smarter Autopilot\\"
DAY_NAMES = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
AUTO_WITHIN = (15, 30, 60, 0)  # 0 = any renewal date
AUTO_DEFAULT = {"enabled": False, "start": None, "end": None, "time": "10:35",
                "days": ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"],
                "within": 30, "sms": True, "last_run": None,
                "source": "group", "group_id": None, "group_name": "", "subgroups": False}


def _read_json(path: Path, default):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return default


def _write_json(path: Path, data) -> None:
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, indent=2), encoding="utf-8")
    tmp.replace(path)


def load_auto() -> dict:
    s = dict(AUTO_DEFAULT)
    saved = _read_json(AUTO_PATH, {})
    if isinstance(saved, dict):
        s.update({k: v for k, v in saved.items() if k in AUTO_DEFAULT})
    return s


def check_auto(s: dict) -> dict:
    """Validated copy of the settings from the dashboard; raises ValueError with a plain message."""
    out = dict(AUTO_DEFAULT, last_run=load_auto().get("last_run"))
    out["enabled"] = bool(s.get("enabled"))
    out["sms"] = bool(s.get("sms"))
    out["source"] = "calls" if s.get("source") == "calls" else "group"
    out["group_id"] = str(s.get("group_id") or "") or None
    out["group_name"] = str(s.get("group_name") or "")
    out["subgroups"] = bool(s.get("subgroups"))
    for key in ("start", "end"):
        v = s.get(key) or None
        if v:
            try:
                date.fromisoformat(v)
            except (TypeError, ValueError):
                raise ValueError(f"The {key} date isn't a valid date.") from None
        out[key] = v
    t = str(s.get("time") or "")
    if not re.fullmatch(r"([01]\d|2[0-3]):[0-5]\d", t):
        raise ValueError("Pick a time to send.")
    out["time"] = t
    out["days"] = [d for d in DAY_NAMES if d in (s.get("days") or [])]
    try:
        out["within"] = int(s.get("within", 30))
    except (TypeError, ValueError):
        out["within"] = 0
    if out["within"] not in AUTO_WITHIN:
        raise ValueError("Unknown 'renewals due within' choice.")
    if out["enabled"]:
        if out["source"] == "group" and not out["group_id"]:
            raise ValueError("Pick the Act! group to send to.")
        if out["source"] == "calls" and not out["within"]:
            raise ValueError("For support calls, pick 15, 30 or 60 days.")
        if not out["start"] or not out["end"]:
            raise ValueError("Pick a starting date and an end date.")
        if out["end"] < out["start"]:
            raise ValueError("The end date is before the starting date.")
        if out["end"] < datetime.now(DISPLAY_TZ).date().isoformat():
            raise ValueError("The end date has already passed.")
        if not out["days"]:
            raise ValueError("Pick at least one day of the week.")
    return out


def _sent_key(r: dict) -> str:
    return f"{r['Email'].lower()}|{r['Renewal Due'].isoformat()}"


def record_sent(rows: list) -> None:
    """Remember who got a reminder for which renewal, so automatic sends don't repeat it."""
    sent = _read_json(SENT_PATH, {})
    if not isinstance(sent, dict):
        sent = {}
    for r in rows:
        sent[_sent_key(r)] = r["Reminder"][len("Sent "):]
    try:
        _write_json(SENT_PATH, sent)
    except OSError as e:
        print(f"! could not save {SENT_PATH.name}: {e}", file=sys.stderr)


def _powershell(script: str, env: dict) -> subprocess.CompletedProcess:
    return subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
                          env={**os.environ, **env}, capture_output=True, text=True, timeout=60,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def _pythonw() -> str:
    """The windowless Python next to the one running now, so the scheduled run has no console."""
    exe = Path(sys.executable)
    w = exe.with_name("pythonw.exe")
    return str(w if w.exists() else exe)


def apply_schedule(s: dict) -> None:
    """Creates, updates or removes the Windows scheduled task to match the settings."""
    if not s["enabled"]:
        _powershell("Unregister-ScheduledTask -TaskName $env:RA_NAME -TaskPath $env:RA_FOLDER "
                        "-Confirm:$false -ErrorAction SilentlyContinue", {"RA_NAME": TASK_NAME, "RA_FOLDER": TASK_FOLDER})
        return
    script = (
        "$ErrorActionPreference = 'Stop';"
        "$a = New-ScheduledTaskAction -Execute $env:RA_EXE -Argument $env:RA_ARGS -WorkingDirectory $env:RA_DIR;"
        "$t = New-ScheduledTaskTrigger -Weekly -DaysOfWeek ($env:RA_DAYS -split ',') -At $env:RA_TIME;"
        "$o = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries "
        "-DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 1);"
        "Register-ScheduledTask -TaskName $env:RA_NAME -TaskPath $env:RA_FOLDER -Action $a -Trigger $t "
        "-Settings $o -Description 'Smarter Autopilot: automatic renewal reminder emails (Renewal Notifications Email SMS and PDF - Groups or Renewal Date)' "
        "-Force | Out-Null"
    )
    r = _powershell(script, {
        "RA_EXE": _pythonw(),
        "RA_ARGS": f'"{Path(__file__).resolve()}" --auto',
        "RA_DIR": str(SCRIPT_DIR),
        "RA_DAYS": ",".join(s["days"]),
        "RA_TIME": s["time"],
        "RA_NAME": TASK_NAME,
        "RA_FOLDER": TASK_FOLDER,
    })
    if r.returncode != 0:
        detail = (r.stderr or r.stdout or "").strip().splitlines()
        raise RuntimeError("Windows couldn't set up the scheduled send"
                           + (f": {detail[0]}" if detail else "."))


def schedule_exists() -> bool:
    r = _powershell("if (Get-ScheduledTask -TaskName $env:RA_NAME -TaskPath $env:RA_FOLDER "
                    "-ErrorAction SilentlyContinue) { 'yes' }", {"RA_NAME": TASK_NAME, "RA_FOLDER": TASK_FOLDER})
    return r.stdout.strip() == "yes"


def save_auto(s: dict) -> dict:
    """Validates, saves and schedules the settings from the dashboard. Returns what was saved."""
    s = check_auto(s)
    apply_schedule(s)
    _write_json(AUTO_PATH, s)
    return s


def auto_send(log: Callable[[str], None] = print, now: Optional[datetime] = None) -> Optional[dict]:
    """One scheduled run: if switched on and today is within the dates, email everyone due."""
    now = now or datetime.now(DISPLAY_TZ)
    s = load_auto()
    log(f"=== Automatic send {now:%d %b %Y %H:%M} ===")
    if not s["enabled"]:
        log("Automatic send is switched off - nothing sent.")
        return None
    today = now.date().isoformat()
    if s["start"] and today < s["start"]:
        log(f"Automatic send starts on {s['start']} - nothing sent yet.")
        return None
    if s["end"] and today > s["end"]:
        log(f"Automatic send ended on {s['end']} - nothing sent.")
        return None

    calls = s.get("source") == "calls"
    if not calls and not s.get("group_id"):
        log("No Act! group is chosen for the automatic send - nothing sent.")
        return None
    if calls and not int(s["within"]):
        log("No number of days is chosen for the support call send - nothing sent.")
        return None
    load_env()
    today, start, end = window(days=int(s["within"]) or None, today=now.date())
    scope = ({"source": "calls", "group_id": None, "group_name": CALLS_NAME, "subgroups": False} if calls else
             {"source": "group", "group_id": s["group_id"], "group_name": s["group_name"],
              "subgroups": s["subgroups"]})
    scope.update(today=today, start=start, end=end)
    renewals, targets = collect(scope, log)
    sent = _read_json(SENT_PATH, {})
    to_send = []
    for r in targets:
        when = sent.get(_sent_key(r)) if isinstance(sent, dict) else None
        if when:
            r["Reminder"] = f"Not sent - reminder already sent {when}"
            log(f"  - {r['Contact']}: already sent {when}")
        else:
            to_send.append(r)
    result = finish(renewals, to_send, scope, log, automatic=True,
                    sms_for=to_send if s.get("sms") else None)

    s = load_auto()  # re-read: the settings may have changed while this ran
    s["last_run"] = {"at": f"{now:%Y-%m-%d %H:%M}", "due": len(renewals),
                     "sent": len(result["reminders_sent"]), "sms": result["sms_scheduled"],
                     "errors": result["errors"]}
    try:
        _write_json(AUTO_PATH, s)
    except OSError:
        pass
    return result


def finish(renewals: list, to_send: list, scope: dict,
           log: Callable[[str], None] = print, upload: bool = True, email: bool = True,
           automatic: bool = False, history: bool = True, sms_for: Optional[list] = None) -> dict:
    """Send reminders to the rows in to_send (through Outlook), then save, upload and email the report.
    sms_for: rows to text a follow-up to (sms_followup.py) once their reminder email has gone.
    Returns {"renewals": n, "file", "link", "emailed", "reminders_sent": [...], "sms_scheduled": n,
    "errors": [...]}."""
    result = {"renewals": len(renewals), "file": None, "link": None, "emailed": None,
              "reminders_sent": [], "sms_scheduled": 0, "errors": []}
    criteria = criteria_lines(scope)

    account = None
    if email or to_send:
        try:
            account = app_settings()["sender_email"]
            outlook_mail.check(account)
        except (OutlookError, OSError, ValueError, KeyError) as e:
            account = None
            result["errors"].append(f"Email failed: {e}")
            log(f"! Email failed - nothing will be emailed: {e}")

    attach = pdf_letter.attach_on()
    if to_send:
        log("Sending reminders through Outlook" + (" with PDF letters..." if attach else " (no PDF letter)..."))
    outbox, queued, used = [], [], set()
    for r in to_send:
        if not account:
            r["Reminder"] = "Not sent - email isn't set up (see errors)"
            continue
        pdf = None
        try:
            subject, body = reminder(r)
            if attach:
                pdf = pdf_letter.build(r, used=used)
                r["PDF Letter"] = pdf.name
            else:
                r["PDF Letter"] = "Not attached"
        except Exception as e:  # noqa: BLE001 - don't send a reminder without its letter
            r["Reminder"] = f"Failed: PDF letter could not be built ({e})"
            r["PDF Letter"] = "Failed"
            result["errors"].append(f"{r['Contact']}: PDF letter could not be built: {e}")
            log(f"  ! {r['Contact']}: PDF letter could not be built: {e}")
            continue
        outbox.append({"to": r["Email"], "subject": subject, "html": body,
                       "attachment": str(pdf) if pdf else None})
        queued.append(r)
    try:
        outcomes = outlook_mail.send_many(account, outbox, log) if outbox else []
    except OutlookError as e:
        outcomes = [{"sent": False, "confirmed": False, "error": str(e)} for _ in outbox]
    for r, o in zip(queued, outcomes):
        if o["sent"]:
            r["Reminder"] = f"Sent {datetime.now(DISPLAY_TZ):%d %b %Y %H:%M}"
            result["reminders_sent"].append(r["Email"])
            if not o["confirmed"]:
                r["Reminder"] += " (not yet in Sent Items - check Outlook)"
                result["errors"].append(f"{r['Contact']}: email not yet seen in Sent Items - check Outlook's Outbox")
            log(f"  reminder sent -> {r['Email']}" + (" (confirmed in Sent Items)" if o["confirmed"] else ""))
        else:
            r["Reminder"] = f"Failed: {o['error']}"
            result["errors"].append(f"{r['Contact']}: {o['error']}")
            log(f"  ! {r['Contact']}: {o['error']}")
    record_sent([r for r in to_send if r["Reminder"].startswith("Sent ")])

    # SMS follow-ups: only for contacts whose reminder email really went.
    sms_ids = {id(r) for r in (sms_for or [])}
    for r in renewals:
        if (r.get("Reminder") or "").startswith("Sent ") and id(r) not in sms_ids:
            r["SMS Follow-up"] = "Not chosen"
    sms_rows = [r for r in (sms_for or []) if (r.get("Reminder") or "").startswith("Sent ")]
    if sms_rows:
        import sms_followup  # here, not at the top: sms_followup imports this module
        try:
            result["sms_scheduled"] = sms_followup.schedule(sms_rows, log)
        except Exception as e:  # noqa: BLE001 - the emails already went; report and carry on
            result["errors"].append(f"SMS follow-ups not scheduled: {e}")
            log(f"! SMS follow-ups not scheduled: {e}")
            for r in sms_rows:
                r.setdefault("SMS Follow-up", "Not scheduled - see errors")
    if history and history_on():
        result["errors"].extend(record_history(renewals, log))

    group_file = re.sub(r"[^A-Za-z0-9 _-]", "", scope["group_name"]).strip() or "group"
    path = OUTPUT_DIR / f"Renewals_Email_SMS_PDF_{group_file}_{scope['today']:%Y-%m-%d}.xlsx"
    build_workbook(renewals, criteria, path)
    result["file"] = str(path)
    log(f"Saved: {path}")

    if upload and not MSAL_CACHE.exists():
        # Without a saved sign-in the upload would wait for a sign-in code nobody can see.
        msg = ("OneDrive upload skipped - not signed in to OneDrive yet. Run \"py onedrive_signin.py\" in the "
               "app folder (or Setup.bat), then try again.")
        result["errors"].append(msg)
        log(f"! {msg}")
    elif upload:
        log(f"Uploading to OneDrive: {ONEDRIVE_FOLDER}/{path.name} ...")
        try:
            item = upload_to_onedrive(
                local_path=path,
                remote_filename=path.name,
                folder_path=ONEDRIVE_FOLDER,
                client_id=os.environ["ONEDRIVE_CLIENT_ID"],
                tenant_id=os.environ.get("ONEDRIVE_TENANT_ID", "common"),
                cache_path=MSAL_CACHE,
            )
            result["link"] = item.get("webUrl")
            log(f"Uploaded: {result['link']}")
        except (OneDriveUploadError, KeyError) as e:
            result["errors"].append(f"OneDrive upload failed: {e}")
            log(f"! OneDrive upload failed: {e}")

    if email and account:
        n_sent = len(result["reminders_sent"])
        n_sms = result["sms_scheduled"]
        subject = (f"Renewals Email SMS and PDF - {'Automatic send - ' if automatic else ''}{window_label(scope)} - "
                   f"{len(renewals)} contacts, {n_sent} reminder{'' if n_sent == 1 else 's'} sent"
                   + (f", {n_sms} SMS follow-up{'' if n_sms == 1 else 's'} scheduled" if n_sms else ""))
        try:
            outlook_mail.send_one(account, account, subject,
                                  report_email_html(result["link"], renewals, criteria, result["errors"]))
            result["emailed"] = account
            log(f"Summary emailed to {account}")
        except OutlookError as e:
            result["errors"].append(str(e))
            log(f"! {e}")

    log(f"Done: {len(renewals)} contacts, {len(result['reminders_sent'])} reminder(s) sent, "
        f"{result['sms_scheduled']} SMS follow-up(s) scheduled, {len(result['errors'])} error(s).")
    return result


def main() -> int:
    p = argparse.ArgumentParser(description="Renewal reminders for an Act! group or for support calls. "
                                            "Send by hand from the dashboard.")
    p.add_argument("--auto", action="store_true",
                   help="Scheduled automatic send: uses the settings saved in the dashboard (auto_send.json)")
    a = p.parse_args()
    if not a.auto:
        p.print_help()
        return 0
    try:
        result = auto_send()
    except Exception:  # noqa: BLE001 - write it to the log; there's no window
        import traceback
        traceback.print_exc()
        return 1
    return 1 if result and result["errors"] else 0


if __name__ == "__main__":
    sys.exit(main())
