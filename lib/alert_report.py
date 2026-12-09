#!/usr/bin/env python3
"""
Act CRM Alert Report - Stale Opportunities & Overdue Support Calls

Local version of the "Act CRM: Stale Opportunities & Overdue Support Calls"
scheduled routine, with criteria you can choose:

  Stale opportunities  - open opportunities that have sat in their current
                         stage for at least N days (default 21), optionally
                         limited to chosen Processes / Stages and a date range
                         on Open date, Stage start date or Estimated close date.
  Overdue support calls - support calls (Act! "Support" custom table) whose
                         status is one of the chosen statuses (Open / In
                         Progress / no status) and that have been open more
                         than N days (default 5), optionally limited to a
                         date range on the date opened.

If anything is flagged it builds Act_CRM_Alert_<date>_<time>.xlsx (an
Opportunities sheet, a Support sheet and a Report Criteria sheet), uploads it
to the "Act CRM Alerts" folder in OneDrive and emails the link to everyone in
mail.txt - the same steps the scheduled routine takes. If nothing is flagged,
nothing is written or sent.

Normally run from the dashboard (alert_dashboard.py). Command line:
    python alert_report.py                              # defaults (21 / 5 days)
    python alert_report.py --process "1 Smarter Business" --stage-days 30
    python alert_report.py --stage "Quote sent" --opp-date-field openDate --opp-start 2026-01-01 --opp-end 2026-06-30
    python alert_report.py --support-status Open --support-days 10 --no-email

Settings come from the same .env the Time and Billing app uses (ACT_*,
ONEDRIVE_*, MS_*), and its Microsoft sign-in cache is reused so no new
sign-in is needed.
"""

from __future__ import annotations

import argparse
import os
import sys
from datetime import date, datetime, timedelta, timezone
from html import escape
from pathlib import Path
from typing import Callable, Optional
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from act_client import ActClient
from graph_mail import GraphMailError, send_link_email
from onedrive_upload import OneDriveUploadError, upload_to_onedrive

SCRIPT_DIR = Path(__file__).resolve().parent
# Settings and the sign-in cache live in the app folder (the one above lib).
DEFAULT_ENV = SCRIPT_DIR.parent / ".env"
MSAL_CACHE = SCRIPT_DIR.parent / ".msal_token_cache.bin"
OUTPUT_DIR = SCRIPT_DIR / "output"
MAIL_TEMPLATE = SCRIPT_DIR / "mail.txt"
ONEDRIVE_FOLDER = "Act CRM Alerts"
SUPPORT_ENTITY = "custom/entities/Support"
DISPLAY_TZ = ZoneInfo("Europe/Dublin")

STAGE_DAYS_DEFAULT = 21
SUPPORT_DAYS_DEFAULT = 5
SUPPORT_STATUSES = ["Open", "In Progress", "(no status)"]
OPP_DATE_FIELDS = {
    "openDate": "Open date",
    "stageStartDate": "Stage start date",
    "estimatedCloseDate": "Estimated close date",
}
EMAIL_ROWS_MAX = 25  # rows per section shown in the email body; the workbook has them all


def load_env(env_path: Optional[Path] = None) -> None:
    env_path = env_path or DEFAULT_ENV
    if not env_path.exists():
        raise FileNotFoundError(f".env not found at {env_path}")
    load_dotenv(env_path)


def make_client() -> ActClient:
    return ActClient(
        base_url=os.environ["ACT_BASE_URL"],
        username=os.environ["ACT_USERNAME"],
        password=os.environ["ACT_PASSWORD"],
        database_name=os.environ.get("ACT_DATABASE_NAME"),
        api_key=os.environ.get("ACT_API_KEY"),
    )


def list_processes(client: ActClient) -> list[dict]:
    """[{id, name, stages: [{id, name, number}]}] for the dashboard's pickers."""
    procs = client._request("GET", "/api/opportunities/processes") or []
    out = []
    for p in procs:
        stages = sorted(p.get("stages") or [], key=lambda s: s.get("number") or 0)
        out.append({
            "id": p.get("id"),
            "name": p.get("name"),
            "stages": [{"id": s.get("id"), "name": s.get("name")} for s in stages],
        })
    return sorted(out, key=lambda p: p["name"] or "")


# -- helpers ---------------------------------------------------------------


def parse_dt(value) -> Optional[datetime]:
    if not value:
        return None
    try:
        dt = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except ValueError:
        return None
    if dt.year >= 9999:  # Act!'s "no date" placeholder
        return None
    return dt if dt.tzinfo else dt.replace(tzinfo=timezone.utc)


def local_date(dt: Optional[datetime]) -> Optional[date]:
    return dt.astimezone(DISPLAY_TZ).date() if dt else None


def in_range(d: Optional[date], start: Optional[date], end: Optional[date]) -> bool:
    if start is None and end is None:
        return True
    if d is None:
        return False
    return (start is None or d >= start) and (end is None or d <= end)


def normalize_status(raw) -> str:
    """Act! support statuses sometimes come back blank or with a stray leading ';'."""
    s = (raw or "").strip().strip(";").strip()
    return s or "(no status)"


def companies(rec: dict) -> str:
    return ", ".join(c.get("name", "") for c in (rec.get("companies") or []) if c.get("name"))


def contacts(rec: dict) -> str:
    names = ", ".join(c.get("displayName", "") for c in (rec.get("contacts") or []) if c.get("displayName"))
    return names or rec.get("contactNames") or ""


def date_range_desc(start: Optional[date], end: Optional[date]) -> str:
    if start and end:
        return f"{start:%d %b %Y} to {end:%d %b %Y}"
    if start:
        return f"from {start:%d %b %Y}"
    if end:
        return f"up to {end:%d %b %Y}"
    return "any date"


# -- flagging ----------------------------------------------------------------


def flag_opportunities(client: ActClient, c: dict) -> list[dict]:
    processes = set(c.get("processes") or [])
    stages = set(c.get("stages") or [])
    field = c.get("opp_date_field") or "openDate"
    flagged = []
    for o in client.list_all("opportunities", filter="status eq 0"):
        stage = o.get("stage") or {}
        process = stage.get("process") or {}
        if processes and process.get("id") not in processes:
            continue
        if stages and stage.get("id") not in stages:
            continue
        days = o.get("daysInStage")
        if days is None or days < c["stage_days"]:
            continue
        if not in_range(local_date(parse_dt(o.get(field))), c.get("opp_start"), c.get("opp_end")):
            continue
        flagged.append({
            "Opportunity": o.get("name"),
            "Company": companies(o),
            "Contact": contacts(o),
            "Process": process.get("name"),
            "Stage": stage.get("name"),
            "Days in Stage": days,
            "Stage Start": local_date(parse_dt(o.get("stageStartDate"))),
            "Open Date": local_date(parse_dt(o.get("openDate"))),
            "Est. Close": local_date(parse_dt(o.get("estimatedCloseDate"))),
            "Manager": o.get("manager"),
        })
    flagged.sort(key=lambda r: -(r["Days in Stage"] or 0))
    return flagged


def flag_support_calls(client: ActClient, c: dict) -> list[dict]:
    wanted = {s.lower() for s in (c.get("support_statuses") or SUPPORT_STATUSES)}
    today = datetime.now(DISPLAY_TZ).date()
    flagged = []
    for s in client.list_all(SUPPORT_ENTITY):
        status = normalize_status(s.get("status"))
        if status.lower() == "closed" or status.lower() not in wanted:
            continue
        opened = local_date(parse_dt(s.get("date_open")) or parse_dt(s.get("created")))
        if opened is None:
            continue
        days_open = (today - opened).days
        if days_open <= c["support_days"]:
            continue
        if not in_range(opened, c.get("support_start"), c.get("support_end")):
            continue
        flagged.append({
            "Ticket No": s.get("ticket_no"),
            "Company": companies(s),
            "Contact": contacts(s),
            "Status": status,
            "Issue": s.get("software_issue") or "",
            "Date Opened": opened,
            "Days Open": days_open,
        })
    flagged.sort(key=lambda r: -r["Days Open"])
    return flagged


# -- workbook ------------------------------------------------------------------

HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
BODY_FONT = Font(name="Arial")
WRAP = Alignment(wrap_text=True, vertical="top")

OPP_COLUMNS = [("Opportunity", 40), ("Company", 28), ("Contact", 24), ("Process", 22), ("Stage", 20),
               ("Days in Stage", 13), ("Stage Start", 13), ("Open Date", 13), ("Est. Close", 13), ("Manager", 18)]
SUPPORT_COLUMNS = [("Ticket No", 16), ("Company", 28), ("Contact", 24), ("Status", 14), ("Issue", 45),
                   ("Date Opened", 13), ("Days Open", 11)]


def _write_sheet(ws, columns, rows):
    ws.append([name for name, _ in columns])
    for col in range(1, len(columns) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if rows:
        for r in rows:
            ws.append([r.get(name) for name, _ in columns])
    else:
        ws.append(["None"] + [""] * (len(columns) - 1))
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.font = BODY_FONT
            cell.alignment = WRAP
            if isinstance(cell.value, date):
                cell.number_format = "dd mmm yyyy"
    for idx, (_, width) in enumerate(columns, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def build_workbook(opps, calls, criteria_lines, path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Opportunities"
    _write_sheet(ws, OPP_COLUMNS, opps)
    _write_sheet(wb.create_sheet("Support"), SUPPORT_COLUMNS, calls)
    ws_c = wb.create_sheet("Report Criteria")
    ws_c.append(["Act CRM Alert Report"])
    ws_c["A1"].font = Font(name="Arial", bold=True, size=13)
    ws_c.append([f"Generated {datetime.now(DISPLAY_TZ):%d %b %Y %H:%M}"])
    ws_c.append([])
    for line in criteria_lines:
        ws_c.append([line])
    ws_c.column_dimensions["A"].width = 100
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


# -- email -------------------------------------------------------------------


def _html_table(columns, rows) -> str:
    head = "".join(f'<th style="text-align:left;padding:4px 8px;background:#1F4E78;color:#fff">{escape(c)}</th>'
                   for c in columns)
    body = ""
    for r in rows[:EMAIL_ROWS_MAX]:
        cells = "".join(
            f'<td style="padding:4px 8px;border-bottom:1px solid #E1E7EF">'
            f'{escape(v.strftime("%d %b %Y") if isinstance(v, date) else str(v if v is not None else ""))}</td>'
            for v in (r.get(c) for c in columns))
        body += f"<tr>{cells}</tr>"
    more = (f'<p style="color:#6B7A8D">&hellip;and {len(rows) - EMAIL_ROWS_MAX} more in the Excel report.</p>'
            if len(rows) > EMAIL_ROWS_MAX else "")
    return f'<table style="border-collapse:collapse;font-size:13px">{head and "<tr>" + head + "</tr>"}{body}</table>{more}'


def email_lines(link: str, opps, calls, criteria_lines) -> list[str]:
    lines = [f'<a href="{link}"><strong>Open the full Excel report</strong></a>', ""]
    if opps:
        lines.append(f"<strong>Stale Opportunities ({len(opps)})</strong>")
        lines.append(_html_table(["Opportunity", "Company", "Contact", "Process", "Stage", "Days in Stage", "Manager"], opps))
    if calls:
        lines.append(f"<strong>Overdue Support Calls ({len(calls)})</strong>")
        lines.append(_html_table(["Ticket No", "Company", "Contact", "Status", "Issue", "Days Open"], calls))
    lines += ["", "<strong>Report criteria:</strong>"] + [escape(l) for l in criteria_lines]
    return lines


# -- main entry point ----------------------------------------------------------


def describe_criteria(c: dict, process_names: dict, stage_names: dict) -> list[str]:
    procs = ", ".join(process_names.get(p, p) for p in c.get("processes") or []) or "All processes"
    stages = ", ".join(stage_names.get(s, s) for s in c.get("stages") or []) or "All stages"
    field = OPP_DATE_FIELDS.get(c.get("opp_date_field") or "openDate", "Open date")
    return [
        f"Opportunities: open, {c['stage_days']}+ days in current stage",
        f"Processes: {procs}",
        f"Stages: {stages}",
        f"Opportunity {field.lower()}: {date_range_desc(c.get('opp_start'), c.get('opp_end'))}",
        f"Support calls: {', '.join(c.get('support_statuses') or SUPPORT_STATUSES)}; open more than {c['support_days']} days",
        f"Support date opened: {date_range_desc(c.get('support_start'), c.get('support_end'))}",
    ]


def run_report(c: dict, log: Callable[[str], None] = print, upload: bool = True, email: bool = True) -> dict:
    """Runs the whole report. `c` holds the criteria (see parse_criteria).
    Returns {"opportunities": n, "support_calls": n, "file": path|None,
    "link": url|None, "emailed": [...], "errors": [...]}."""
    result = {"opportunities": 0, "support_calls": 0, "file": None, "link": None, "emailed": [], "errors": []}
    client = make_client()

    log("Loading processes and stages from Act!...")
    procs = list_processes(client)
    process_names = {p["id"]: p["name"] for p in procs}
    stage_names = {s["id"]: f'{s["name"]} ({p["name"]})' for p in procs for s in p["stages"]}
    criteria_lines = describe_criteria(c, process_names, stage_names)

    log("Checking open opportunities...")
    opps = flag_opportunities(client, c)
    log(f"  {len(opps)} stale opportunit{'y' if len(opps) == 1 else 'ies'} found")
    log("Checking support calls...")
    calls = flag_support_calls(client, c)
    log(f"  {len(calls)} overdue support call{'' if len(calls) == 1 else 's'} found")
    result["opportunities"], result["support_calls"] = len(opps), len(calls)

    if not opps and not calls:
        log("Nothing matched these criteria - no report built and no email sent.")
        return result

    stamp = datetime.now(DISPLAY_TZ)
    path = OUTPUT_DIR / f"Act_CRM_Alert_{stamp:%Y-%m-%d_%H%M}.xlsx"
    build_workbook(opps, calls, criteria_lines, path)
    result["file"] = str(path)
    log(f"Saved: {path.name}")

    if not upload:
        return result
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
        log("Uploaded to OneDrive.")
    except (OneDriveUploadError, KeyError) as e:
        result["errors"].append(f"OneDrive upload failed: {e}")
        log(f"! OneDrive upload failed: {e}")
        return result

    if not email or not result["link"]:
        return result
    log("Emailing the link...")
    try:
        sent = send_link_email(
            link=result["link"],
            template_file=MAIL_TEMPLATE,
            subject=f"Act CRM Alert: Stale Opportunities / Overdue Support Calls \u2014 {stamp:%d %b %Y}",
            extra_lines=email_lines(result["link"], opps, calls, criteria_lines),
            link_text="Open the full Excel report",
        )
        result["emailed"] = sent["sent"]
        for addr, err in sent["failed"]:
            result["errors"].append(f"Email to {addr} failed: {err}")
        log(f"Emailed to: {', '.join(sent['sent']) or 'nobody'}")
    except GraphMailError as e:
        result["errors"].append(f"Email failed: {e}")
        log(f"! Email failed: {e}")
    return result


def _date(value) -> Optional[date]:
    return date.fromisoformat(value) if value else None


def parse_criteria(d: dict) -> dict:
    """Builds and validates criteria from a dict of plain values (dashboard
    JSON or argparse). Raises ValueError with a readable message."""
    def whole(name, default):
        try:
            v = int(d.get(name) if d.get(name) not in (None, "") else default)
        except (TypeError, ValueError):
            raise ValueError(f"{name.replace('_', ' ').capitalize()} must be a whole number.")
        if v < 0:
            raise ValueError(f"{name.replace('_', ' ').capitalize()} can't be negative.")
        return v

    try:
        c = {
            "processes": list(d.get("processes") or []),
            "stages": list(d.get("stages") or []),
            "stage_days": whole("stage_days", STAGE_DAYS_DEFAULT),
            "opp_date_field": d.get("opp_date_field") or "openDate",
            "opp_start": _date(d.get("opp_start")),
            "opp_end": _date(d.get("opp_end")),
            "support_statuses": list(d.get("support_statuses") or []),
            "support_days": whole("support_days", SUPPORT_DAYS_DEFAULT),
            "support_start": _date(d.get("support_start")),
            "support_end": _date(d.get("support_end")),
        }
    except ValueError as e:
        if "isoformat" in str(e) or "Invalid isoformat" in str(e):
            raise ValueError("Dates must be in YYYY-MM-DD format.")
        raise
    if c["opp_date_field"] not in OPP_DATE_FIELDS:
        raise ValueError("Unknown opportunity date field.")
    if not c["support_statuses"]:
        raise ValueError("Pick at least one support call status.")
    for a, b, what in (("opp_start", "opp_end", "Opportunity"), ("support_start", "support_end", "Support call")):
        if c[a] and c[b] and c[b] < c[a]:
            raise ValueError(f"{what} end date is before its start date.")
    return c


def main() -> int:
    p = argparse.ArgumentParser(description="Act CRM Alert Report - stale opportunities & overdue support calls.")
    p.add_argument("--process", action="append", default=[], help="Process name or id (repeatable; default all)")
    p.add_argument("--stage", action="append", default=[], help="Stage name or id (repeatable; default all)")
    p.add_argument("--stage-days", type=int, default=STAGE_DAYS_DEFAULT)
    p.add_argument("--opp-date-field", choices=list(OPP_DATE_FIELDS), default="openDate")
    p.add_argument("--opp-start"), p.add_argument("--opp-end")
    p.add_argument("--support-status", action="append", default=[], choices=SUPPORT_STATUSES)
    p.add_argument("--support-days", type=int, default=SUPPORT_DAYS_DEFAULT)
    p.add_argument("--support-start"), p.add_argument("--support-end")
    p.add_argument("--no-upload", action="store_true", help="Build the file only (no OneDrive, no email)")
    p.add_argument("--no-email", action="store_true")
    p.add_argument("--env", help=f"Path to .env (default: {DEFAULT_ENV})")
    a = p.parse_args()

    load_env(Path(a.env) if a.env else None)
    # Accept names as well as ids on the command line.
    procs = list_processes(make_client())
    by_name_p = {x["name"].lower(): x["id"] for x in procs}
    by_name_s = {s["name"].lower(): s["id"] for x in procs for s in x["stages"]}
    try:
        c = parse_criteria({
            "processes": [by_name_p.get(x.lower(), x) for x in a.process],
            "stages": [by_name_s.get(x.lower(), x) for x in a.stage],
            "stage_days": a.stage_days, "opp_date_field": a.opp_date_field,
            "opp_start": a.opp_start, "opp_end": a.opp_end,
            "support_statuses": a.support_status or SUPPORT_STATUSES, "support_days": a.support_days,
            "support_start": a.support_start, "support_end": a.support_end,
        })
    except ValueError as e:
        p.error(str(e))
    result = run_report(c, upload=not a.no_upload, email=not (a.no_upload or a.no_email))
    return 1 if result["errors"] else 0


if __name__ == "__main__":
    sys.exit(main())
