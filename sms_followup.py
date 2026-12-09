#!/usr/bin/env python3
"""
Renewal Notifications Email SMS and PDF - Groups or Renewal Date - SMS follow-ups

When a contact is emailed a renewal reminder (by hand from the dashboard, or by the
automatic send), they can also get an SMS a few days later (2 by default) through
Phonovation, the same SMS service the "Act CRM SMS Integration" app uses.

  * Each follow-up is held in sms_followups.json with the date and time it is due.
  * The Windows task "Renewals SMS Follow-up" runs this file with --send-due every day
    at the SMS time (10:35 by default) and sends the texts that are due.
  * Just before a text goes out it is checked again: not if the contact has opted out
    (STOP). For a group contact, not if the renewal date in Act! has changed (they have
    renewed in the meantime) or the contact has been deleted. For a support call, not if
    the call is no longer Open / In Progress, its Date Open has changed, or it is gone.
  * Every text sent is recorded as History on the contact in Act!, and you get an email
    listing what was sent.

Phonovation settings (PHONOVATION_SMS_USERNAME, PHONOVATION_SMS_PASSWORD, SMS_SENDER_ID,
optionally DEFAULT_COUNTRY_CODE) are read from the .env in this folder. Opt-out (STOP)
numbers are read from sms_optouts.txt in this folder.

    python sms_followup.py --send-due     # send the texts that are due now
    python sms_followup.py --list         # show the texts waiting
"""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import time
import uuid
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from html import escape
from pathlib import Path
from typing import Callable, Optional

SCRIPT_DIR = Path(__file__).resolve().parent
SEND_LOG = SCRIPT_DIR / "sms_followup_log.txt"
if __name__ == "__main__" and "--send-due" in sys.argv and "--console" not in sys.argv:
    # Run by Windows Task Scheduler with no window: write everything to a log.
    try:
        sys.stdout = sys.stderr = open(SEND_LOG, "a", encoding="utf-8", buffering=1)
    except OSError:
        pass

sys.path.insert(0, str(SCRIPT_DIR))
import renewals_core as rr  # noqa: E402
from dotenv import dotenv_values  # noqa: E402
from phonovation_sms_client import (  # noqa: E402
    MAX_PARTS, PhonovationError, PhonovationSMSClient, contact_notify_id, sms_parts,
)

SETTINGS_PATH = SCRIPT_DIR / "sms_settings.json"
QUEUE_PATH = SCRIPT_DIR / "sms_followups.json"
LOCK_PATH = SCRIPT_DIR / "sms_followups.lock"
TASK_NAME = "Renewal Notifications Email SMS and PDF - Groups or Renewal Date - SMS Follow-up"
TASK_FOLDER = rr.TASK_FOLDER
CAMPAIGN = "Renewal reminder SMS"
KEEP_DONE = timedelta(days=60)

DEFAULT_TEXT = ("Hi {FIRST_NAME}, your {PRODUCT} renewal is due on {RENEWAL_DUE}. "
                "We emailed you the details. Questions? Call 087 236 3803. Smarter Business")
SETTINGS_DEFAULT = {"enabled": True, "days_after": 2, "time": "10:35", "weekdays_only": True, "text": DEFAULT_TEXT}
DAYS_AFTER_CHOICES = (1, 2, 3, 4, 5, 7)

# Act! history type names tried for a sent / failed text (the same ones the SMS app uses).
HISTORY_TYPES = {"sent": ["SMS Sent", "Text Message Sent"], "error": ["SMS Error", "Text Message Failed"]}


# -- settings ---------------------------------------------------------------------


def _read_json(path: Path, default):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return default


def _write_json(path: Path, data) -> None:
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, indent=1), encoding="utf-8")
    tmp.replace(path)


def load_settings() -> dict:
    s = dict(SETTINGS_DEFAULT)
    saved = _read_json(SETTINGS_PATH, {})
    if isinstance(saved, dict):
        s.update({k: v for k, v in saved.items() if k in SETTINGS_DEFAULT})
    return s


def check_settings(s: dict) -> dict:
    out = dict(SETTINGS_DEFAULT, enabled=load_settings()["enabled"])  # changed by its own switch
    try:
        out["days_after"] = int(s.get("days_after", 2))
    except (TypeError, ValueError):
        out["days_after"] = 0
    if out["days_after"] not in DAYS_AFTER_CHOICES:
        raise ValueError("Pick how many days after the email the SMS goes.")
    t = str(s.get("time") or "")
    if not re.fullmatch(r"([01]\d|2[0-3]):[0-5]\d", t):
        raise ValueError("Pick a time to send the SMS.")
    out["time"] = t
    out["weekdays_only"] = bool(s.get("weekdays_only"))
    text = re.sub(r"[ \t]+", " ", str(s.get("text") or "")).strip()
    if not text:
        raise ValueError("Type the SMS message.")
    parts, encoding = sms_parts(_fill(text, _SAMPLE))
    if parts > MAX_PARTS:
        raise ValueError(f"The SMS is too long ({parts} {encoding} parts; the most is {MAX_PARTS}).")
    out["text"] = text
    return out


def save_settings(s: dict) -> dict:
    s = check_settings(s)
    _write_json(SETTINGS_PATH, s)
    if pending_count():
        apply_task(s)  # move the daily task to the new time
    return s


def set_enabled(on: bool) -> dict:
    """The On / Off switch. Off: nothing new is scheduled and waiting texts are held."""
    s = load_settings()
    s["enabled"] = bool(on)
    _write_json(SETTINGS_PATH, s)
    if s["enabled"] and pending_count():
        apply_task(s)
    return s


# -- Phonovation settings and opt-outs ----------------------------------------------


def sms_env() -> dict:
    """PHONOVATION_* / SMS_* settings from this folder's .env."""
    out = {}
    for path in (SCRIPT_DIR / ".env",):
        if path.exists():
            out.update({k: v for k, v in dotenv_values(path).items() if v})
    for k in ("PHONOVATION_SMS_USERNAME", "PHONOVATION_SMS_PASSWORD", "SMS_SENDER_ID", "DEFAULT_COUNTRY_CODE",
              "SMS_OPTOUT_FILE"):
        if os.environ.get(k):
            out[k] = os.environ[k]
    return out


def sms_status() -> dict:
    e = sms_env()
    missing = [k for k in ("PHONOVATION_SMS_USERNAME", "PHONOVATION_SMS_PASSWORD", "SMS_SENDER_ID") if not e.get(k)]
    return {"ready": not missing, "missing": missing, "sender": e.get("SMS_SENDER_ID") or ""}


def load_optouts() -> set[str]:
    """Numbers that replied STOP: sms_optouts.txt in this folder (or SMS_OPTOUT_FILE in .env),
    plus sms_optouts_remote.json beside it."""
    e = sms_env()
    path = Path(e.get("SMS_OPTOUT_FILE") or SCRIPT_DIR / "sms_optouts.txt")
    numbers = set()
    try:
        numbers = {line.split(",")[0].strip() for line in path.read_text(encoding="utf-8").splitlines()
                   if line.strip() and not line.startswith("#")}
    except OSError:
        pass
    remote = _read_json(path.with_name("sms_optouts_remote.json"), [])
    if isinstance(remote, list):
        numbers |= {str(n) for n in remote}
    return numbers


def sms_number(raw: str, country_code=None) -> Optional[str]:
    """Act! mobile -> international digits, e.g. '087 123 4567' -> 353871234567 (as the SMS app does)."""
    raw = (raw or "").strip()
    if not raw:
        return None
    digits = re.sub(r"\D", "", raw)
    if raw.startswith("+"):
        return digits or None
    if digits.startswith("00"):
        return digits[2:] or None
    cc = str(country_code or sms_env().get("DEFAULT_COUNTRY_CODE") or "353")
    if digits.startswith(cc) and len(digits) >= len(cc) + 8:
        return digits
    return cc + digits.lstrip("0")


def check_mobile(r: dict, optouts: Optional[set] = None) -> tuple[Optional[str], str]:
    """(number, "") if this contact can be texted, else (None, why not)."""
    to = sms_number(r.get("Mobile") or "", r.get("_mobile_cc"))
    if not to:
        return None, "No mobile number"
    if (to.startswith("353") and not (to.startswith("3538") and len(to) == 12)) or not 10 <= len(to) <= 15:
        return None, "Not a valid mobile"
    if to in (optouts if optouts is not None else load_optouts()):
        return None, "Opted out of SMS"
    return to, ""


# -- message text --------------------------------------------------------------------

_SAMPLE = {"First Name": "Catherine", "Contact": "Catherine Fitzgerald", "Company": "Example Company Ltd",
           "Product": "Act! Premium Cloud", "Renewal Due": date(2026, 12, 31)}


def _fill(text: str, r: dict) -> str:
    return rr._PLACEHOLDER.sub(lambda m: rr._placeholder_value(r, m.group(1)), text)


def message_for(r: dict, settings: Optional[dict] = None) -> tuple[str, int, str]:
    """(text, parts, encoding) of the follow-up SMS for one renewal row."""
    text = re.sub(r"\s+", " ", _fill((settings or load_settings())["text"], r)).strip()
    parts, encoding = sms_parts(text)
    return text, parts, encoding


# -- when ----------------------------------------------------------------------------


def due_at(emailed: datetime, s: dict) -> datetime:
    """The SMS time on the day `days_after` days after the email; a Saturday or Sunday
    moves to the Monday when weekdays_only is on."""
    d = emailed.date() + timedelta(days=int(s["days_after"]))
    if s.get("weekdays_only"):
        while d.weekday() >= 5:
            d += timedelta(days=1)
    hh, mm = (int(x) for x in s["time"].split(":"))
    return datetime(d.year, d.month, d.day, hh, mm)


def now_local() -> datetime:
    return datetime.now(rr.DISPLAY_TZ).replace(tzinfo=None, second=0, microsecond=0)


def _stamp(dt: datetime) -> str:
    return dt.strftime("%Y-%m-%dT%H:%M")


def nice(ts: str) -> str:
    dt = datetime.strptime(ts, "%Y-%m-%dT%H:%M")
    return f"{dt:%a} {dt.day} {dt:%b %Y} {dt:%H:%M}"


# -- the queue -------------------------------------------------------------------------


@contextmanager
def locked(timeout: float = 60):
    """So the dashboard and the Windows task never change the queue at the same time."""
    start = time.time()
    while True:
        try:
            fd = os.open(LOCK_PATH, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.write(fd, str(os.getpid()).encode())
            os.close(fd)
            break
        except FileExistsError:
            try:
                if time.time() - LOCK_PATH.stat().st_mtime > 900:
                    LOCK_PATH.unlink()
                    continue
            except FileNotFoundError:
                continue
            if time.time() - start > timeout:
                raise TimeoutError("The SMS list is busy. Try again in a minute.")
            time.sleep(0.4)
    try:
        yield
    finally:
        try:
            LOCK_PATH.unlink()
        except FileNotFoundError:
            pass


def _load() -> list:
    q = _read_json(QUEUE_PATH, [])
    return q if isinstance(q, list) else []


def _save(items: list) -> None:
    cutoff = _stamp(now_local() - KEEP_DONE)
    _write_json(QUEUE_PATH, [i for i in items if i["status"] == "pending" or (i.get("finished") or i["due"]) >= cutoff])


def list_items() -> list:
    return sorted(_load(), key=lambda i: (i["status"] != "pending", i["due"] if i["status"] == "pending" else
                                          "~" + "".join(chr(255 - ord(c)) for c in (i.get("finished") or ""))))


def pending_count() -> int:
    return sum(1 for i in _load() if i["status"] == "pending")


def schedule(rows: list, log: Callable[[str], None] = print) -> int:
    """Queue a follow-up SMS for each row whose reminder email was just sent.
    Sets each row's "SMS Follow-up" column. Returns how many were queued."""
    s = load_settings()
    if not s["enabled"]:
        for r in rows:
            r["SMS Follow-up"] = "Not scheduled - SMS follow-up is switched off"
        log("SMS follow-up is switched off - no texts scheduled.")
        return 0
    optouts = load_optouts()
    emailed = now_local()
    when = due_at(emailed, s)
    added = 0
    log(f"Scheduling SMS follow-ups for {nice(_stamp(when))}...")
    with locked():
        queue = _load()
        waiting = {(i["number"], i["renewal_due"]) for i in queue if i["status"] == "pending"}
        for r in rows:
            to, why = check_mobile(r, optouts)
            if not to:
                r["SMS Follow-up"] = f"Not scheduled - {why.lower()}"
                log(f"  ! {r['Contact']}: no SMS - {why.lower()}")
                continue
            if (to, r["Renewal Due"].isoformat()) in waiting:
                r["SMS Follow-up"] = "Not scheduled - one is already waiting"
                continue
            text, parts, encoding = message_for(r, s)
            if parts > MAX_PARTS:
                r["SMS Follow-up"] = f"Not scheduled - message too long ({parts} parts)"
                continue
            queue.append({
                "id": uuid.uuid4().hex[:10], "status": "pending", "due": _stamp(when),
                "contact_id": r.get("_contact_id"), "contact": r.get("Contact") or "",
                "call_id": r.get("_call_id"), "ticket": r.get("Ticket No") or "",
                "company": r.get("Company") or "", "email": r.get("Email") or "", "number": to,
                "text": text, "parts": parts, "encoding": encoding, "product": r.get("Product") or "",
                "membership": r.get("Membership No") or "",
                "renewal_due": r["Renewal Due"].isoformat(), "emailed": _stamp(emailed),
                "created": _stamp(emailed),
            })
            waiting.add((to, r["Renewal Due"].isoformat()))
            r["SMS Follow-up"] = f"Scheduled {nice(_stamp(when))} to +{to}"
            log(f"  SMS scheduled -> {r['Contact']} +{to}")
            added += 1
        _save(queue)
    if added:
        apply_task(s)
    return added


def cancel(item_id: str) -> Optional[dict]:
    with locked():
        queue = _load()
        for i in queue:
            if i["id"] == item_id and i["status"] == "pending":
                i.update(status="cancelled", finished=_stamp(now_local()), result="Cancelled on the dashboard")
                _save(queue)
                return i
    return None


# -- the Windows task -----------------------------------------------------------------


def apply_task(s: Optional[dict] = None) -> None:
    """Daily task at the SMS time that runs --send-due (it does nothing when nothing is due)."""
    s = s or load_settings()
    script = (
        "$ErrorActionPreference = 'Stop';"
        "$a = New-ScheduledTaskAction -Execute $env:RA_EXE -Argument $env:RA_ARGS -WorkingDirectory $env:RA_DIR;"
        "$t = New-ScheduledTaskTrigger -Daily -At $env:RA_TIME;"
        "$o = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries "
        "-DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 30);"
        "Register-ScheduledTask -TaskName $env:RA_NAME -TaskPath $env:RA_FOLDER -Action $a -Trigger $t "
        "-Settings $o -Description 'Smarter Autopilot: renewal SMS follow-ups (Renewal Notifications Email SMS and PDF - Groups or Renewal Date)' "
        "-Force | Out-Null"
    )
    r = rr._powershell(script, {
        "RA_EXE": rr._pythonw(), "RA_ARGS": f'"{Path(__file__).resolve()}" --send-due', "RA_DIR": str(SCRIPT_DIR),
        "RA_TIME": s["time"], "RA_NAME": TASK_NAME, "RA_FOLDER": TASK_FOLDER,
    })
    if r.returncode != 0:
        detail = (r.stderr or r.stdout or "").strip().splitlines()
        raise RuntimeError("Windows couldn't set up the SMS task" + (f": {detail[0]}" if detail else "."))


def task_exists() -> bool:
    r = rr._powershell("if (Get-ScheduledTask -TaskName $env:RA_NAME -TaskPath $env:RA_FOLDER "
                       "-ErrorAction SilentlyContinue) { 'yes' }", {"RA_NAME": TASK_NAME, "RA_FOLDER": TASK_FOLDER})
    return r.stdout.strip() == "yes"


# -- sending -----------------------------------------------------------------------------


def _history(client, types: dict, item: dict, ok: bool, result: str) -> Optional[str]:
    if not item.get("contact_id") or not rr.history_on():
        return None
    t = next((types[rr._norm(n)] for n in HISTORY_TYPES["sent" if ok else "error"] if rr._norm(n) in types), None)
    now = datetime.now(rr.DISPLAY_TZ).astimezone().isoformat(timespec="seconds")
    body = {"regarding": (f"SMS sent: {item['text']}" if ok else f"SMS failed: {item['text']}")[:255],
            "details": (f"Renewal follow-up SMS to +{item['number']} by {rr.HISTORY_APP}, "
                        f"sent after the reminder email of {nice(item['emailed'])}.\n"
                        f"Result: {result}\n\n{item['text']}"),
            "isPrivate": False, "startTime": now, "endTime": now, "contacts": [{"id": item["contact_id"]}]}
    if t:
        body.update(historyTypeID=t["id"], historyType={"id": t["id"], "name": t.get("name")})
    try:
        client._request("POST", "/api/history", body=body)
        return None
    except Exception as e:  # noqa: BLE001
        return f"Act! history not updated for {item['contact']}: {e}"


def _still_due(client, item: dict) -> tuple[bool, str]:
    """Is the renewal still due? For a group contact: still in Act! with the same renewal date.
    For a support call: still Open / In Progress with the same Date Open.
    (True if it can't be checked.)"""
    if item.get("call_id"):
        return _call_still_due(client, item)
    if not item.get("contact_id"):
        return True, ""
    try:
        contact = client.get("contacts", item["contact_id"]) or {}
    except rr.ActApiError as e:
        if getattr(e, "status", None) == 404:
            return False, "the contact was deleted in Act!"
        return True, ""
    if not contact:
        return True, ""
    due = rr.renewal_date(contact, rr.app_settings()["renewal_date_field"])
    if not due or due.isoformat() != item["renewal_due"]:
        return False, "the renewal date has changed in Act!"
    return True, ""


def _call_still_due(client, item: dict) -> tuple[bool, str]:
    try:
        call = client.get(rr.SUPPORT_ENTITY, item["call_id"]) or {}
    except rr.ActApiError as e:
        # Act answers 400, not only 404, for a call that no longer exists: check the list.
        if getattr(e, "status", None) in (400, 404):
            try:
                if item["call_id"] not in {c.get("id") for c in client.list_all(rr.SUPPORT_ENTITY)}:
                    return False, "the support call was deleted in Act!"
            except rr.ActApiError:
                pass
        return True, ""
    if not call:
        return True, ""
    if not rr.open_call(call):
        return False, "the support call is no longer Open or In Progress"
    due = rr.local_date(rr.parse_dt(call.get("date_open")))
    if not due or due.isoformat() != item["renewal_due"]:
        return False, "the support call's Date Open has changed"
    return True, ""


def send_due(log: Callable[[str], None] = print, now: Optional[datetime] = None, email: bool = True) -> dict:
    """Send every waiting SMS whose time has come. Returns a summary."""
    now = now or now_local()
    summary = {"sent": 0, "failed": 0, "skipped": 0, "pending": 0, "errors": [], "done": []}
    log(f"=== SMS follow-ups {now:%d %b %Y %H:%M} ===")
    with locked(timeout=10):
        queue = _load()
        due = [i for i in queue if i["status"] == "pending" and i["due"] <= _stamp(now)]
        summary["pending"] = sum(1 for i in queue if i["status"] == "pending") - len(due)
        if not load_settings()["enabled"]:
            summary["pending"] += len(due)
            log(f"SMS follow-up is switched off - nothing sent, {summary['pending']} still waiting.")
            return summary
        if not due:
            log("Nothing due.")
            return summary
        rr.load_env()
        e = sms_env()
        st = sms_status()
        if not st["ready"]:
            msg = f"Phonovation SMS isn't set up: {', '.join(st['missing'])} missing from the .env"
            summary["errors"].append(msg)
            log(f"! {msg}")
            return summary
        sms = PhonovationSMSClient(e["PHONOVATION_SMS_USERNAME"], e["PHONOVATION_SMS_PASSWORD"])
        act = rr.make_client()
        try:
            types = {rr._norm(t.get("name") or ""): t for t in act.list("historytypes") if isinstance(t, dict)}
        except Exception:  # noqa: BLE001
            types = {}
        optouts = load_optouts()
        for item in due:
            finished = _stamp(now_local())
            if now.date().isoformat() > item["renewal_due"]:
                item.update(status="skipped", finished=finished, result="Not sent - the renewal date has passed")
            elif item["number"] in optouts:
                item.update(status="skipped", finished=finished, result="Not sent - opted out (STOP)")
            else:
                still_due, why = _still_due(act, item)
                if not still_due:
                    item.update(status="skipped", finished=finished, result=f"Not sent - {why}")
            if item["status"] == "skipped":
                summary["skipped"] += 1
                summary["done"].append(item)
                log(f"  - {item['contact']}: {item['result']}")
                _save(queue)
                continue
            try:
                res = sms.send_campaign(item["text"], e["SMS_SENDER_ID"],
                                        [{"msisdn": item["number"], "notifyId": contact_notify_id(item.get("contact_id"))}],
                                        CAMPAIGN)
                errors = [x for x in (res.get("errors") or []) if item["number"][-9:] in x] or res.get("errors") or []
                ok = bool(res.get("success")) and not errors
                result = (res.get("message") or "") + (" " + "; ".join(errors) if errors else "")
            except PhonovationError as ex:
                ok, result = False, str(ex)
            item.update(status="sent" if ok else "failed", finished=finished, result=result.strip() or
                        ("Accepted by Phonovation" if ok else "Failed"))
            summary["sent" if ok else "failed"] += 1
            summary["done"].append(item)
            if not ok:
                summary["errors"].append(f"SMS to {item['contact']} failed: {item['result']}")
            log(f"  {'SMS sent' if ok else '! SMS failed'} -> {item['contact']} +{item['number']}: {item['result']}")
            err = _history(act, types, item, ok, item["result"])
            if err:
                item["history_error"] = err
                summary["errors"].append(err)
                log(f"  ! {err}")
            _save(queue)  # after each one, so a crash can't send it twice
        _save(queue)
    if email and summary["done"]:
        _email_summary(summary, log)
    log(f"Done: {summary['sent']} sent, {summary['failed']} failed, {summary['skipped']} skipped, "
        f"{summary['pending']} still waiting.")
    return summary


def _email_summary(summary: dict, log: Callable[[str], None]) -> None:
    rows = "".join(
        f'<tr><td style="padding:4px 8px;border-bottom:1px solid #E1E7EF">{escape(i["contact"])}</td>'
        f'<td style="padding:4px 8px;border-bottom:1px solid #E1E7EF">+{escape(i["number"])}</td>'
        f'<td style="padding:4px 8px;border-bottom:1px solid #E1E7EF">{escape(i["product"])}</td>'
        f'<td style="padding:4px 8px;border-bottom:1px solid #E1E7EF">{escape(i["renewal_due"])}</td>'
        f'<td style="padding:4px 8px;border-bottom:1px solid #E1E7EF">{escape(i["status"].title())}: {escape(i.get("result") or "")}</td></tr>'
        for i in summary["done"])
    head = "".join(f'<th style="text-align:left;padding:4px 8px;background:#1F4E78;color:#fff">{h}</th>'
                   for h in ("Contact", "Mobile", "Product", "Renewal due", "Result"))
    html = (f"<p>Hi Patrick,</p><p>Renewal SMS follow-ups: <strong>{summary['sent']}</strong> sent, "
            f"<strong>{summary['failed']}</strong> failed, <strong>{summary['skipped']}</strong> not sent, "
            f"{summary['pending']} still waiting.</p>"
            f'<table style="border-collapse:collapse;font-size:13px"><tr>{head}</tr>{rows}</table>')
    if summary["errors"]:
        html += "<p><strong>Problems:</strong><br>" + "<br>".join(escape(e) for e in summary["errors"]) + "</p>"
    try:
        account = rr.app_settings()["sender_email"]
        rr.outlook_mail.send_one(account, account,
                                 f"Renewals SMS follow-ups - {summary['sent']} sent, {summary['failed']} failed", html)
        log(f"Summary emailed to {account}")
    except Exception as e:  # noqa: BLE001
        summary["errors"].append(f"Summary email failed: {e}")
        log(f"! Summary email failed: {e}")


def main() -> int:
    p = argparse.ArgumentParser(description="Renewal SMS follow-ups")
    p.add_argument("--send-due", action="store_true", help="send the texts that are due now")
    p.add_argument("--list", action="store_true", help="list the texts waiting")
    p.add_argument("--console", action="store_true", help="with --send-due: print to the console, not the log")
    a = p.parse_args()
    if a.send_due:
        try:
            s = send_due()
        except TimeoutError as e:
            print(e)
            return 0
        except Exception:  # noqa: BLE001 - write it to the log; there's no window
            import traceback
            traceback.print_exc()
            return 1
        return 1 if s["errors"] else 0
    for i in list_items():
        if i["status"] == "pending":
            print(f"{nice(i['due'])}  {i['contact']:<28} +{i['number']}  {i['text']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
