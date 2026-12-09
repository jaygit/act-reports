#!/usr/bin/env python3
"""
ACT Cloud Reporting Service - local dashboard

Serves dashboard.html at http://127.0.0.1:8802/. Pick an Act! group, review its
contacts and choose who gets a reminder email (sent via Microsoft Graph API, with a PDF
letter). Each contact who is emailed can also get an SMS through Phonovation (the
Act CRM SMS Integration service) a set number of days later - 2 by default, at 10:35.

The automatic send defaults to 10:35 Monday to Friday and can SMS the same contacts
2 days later too.

Nothing is emailed or texted to a contact until you click the send button on the page
(or switch the automatic send on).

Runs as a systemd service on the Linux VM behind nginx TLS reverse proxy.
"""

from __future__ import annotations

import argparse
import json
import socket
import sys
import threading
import traceback
import webbrowser
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, urlparse
import subprocess

SCRIPT_DIR = Path(__file__).resolve().parent
HOST = "127.0.0.1"
PORT = 8802


def _start_early() -> None:
    """If the dashboard is already running, just open it. With --log, send output to the log."""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.5)
        if s.connect_ex((HOST, PORT)) == 0:
            if "--no-browser" not in sys.argv:
                webbrowser.open(f"http://{HOST}:{PORT}/")
            sys.exit(0)
    if "--log" in sys.argv:
        i = sys.argv.index("--log")
        if i + 1 < len(sys.argv):
            try:
                log = open(SCRIPT_DIR / sys.argv[i + 1], "w", encoding="utf-8", buffering=1)
                sys.stdout = sys.stderr = log
            except OSError:
                pass


if __name__ == "__main__":
    _start_early()

sys.path.insert(0, str(SCRIPT_DIR))
import renewals_core as rr  # noqa: E402
import sms_followup as sms  # noqa: E402
import pdf_letter  # noqa: E402
import os  # noqa: E402

PREVIEW_DIR = pdf_letter.PDF_DIR / "preview"


def _preview_pdf(index) -> Path | None:
    """Build (or rebuild) the PDF letter for one row of the current list, for checking."""
    try:
        r = _found["renewals"][int(index)]
    except (KeyError, IndexError, TypeError, ValueError):
        return None
    return pdf_letter.build(r, PREVIEW_DIR)


def _pdf_state() -> dict:
    try:
        cfg = pdf_letter.load_config()
        return {"ok": True, "attach": bool(cfg.get("attach", True)), "file_name": cfg.get("file_name", ""),
                "heading": cfg.get("heading", ""), "paragraphs": cfg.get("paragraphs", [])}
    except (OSError, ValueError) as e:
        return {"ok": False, "attach": False, "error": f"pdf_letter.json could not be read: {e}"}

HTML_PATH = SCRIPT_DIR / "dashboard.html"
LOGO_PATH = rr.ALERT_APP / "logo.png"
PRESETS = (15, 30, 60)

_server = None
_lock = threading.Lock()
_job = {"stage": "idle", "gen": 0, "log": [], "rows": [], "window": None, "result": None, "error": None}
_found = {}
_sms_busy = threading.Lock()


def _row_json(i: int, r: dict, sendable: bool, optouts: set) -> dict:
    number, why = sms.check_mobile(r, optouts)
    return {
        "index": i,
        "ticket": r.get("Ticket No") or "",
        "membership": r.get("Membership No") or "",
        "company": r.get("Company") or "",
        "contact": r.get("Contact") or "",
        "first_name": r.get("First Name") or "",
        "email": r.get("Email") or "",
        "mobile": r.get("Mobile") or "",
        "sms_number": number or "",
        "sms_why": why,
        "product": r.get("Product") or "",
        "due": r["Renewal Due"].isoformat() if r["Renewal Due"] else "",
        "days": r.get("Days Until Due"),
        "reminder": r.get("Reminder") or "",
        "sms_result": r.get("SMS Follow-up") or "",
        "sendable": sendable,
        "subject": rr.reminder(r)[0] if sendable else "",
        "sms_text": sms.message_for(r)[0] if number and r["Renewal Due"] else "",
        "pdf_missing": pdf_letter.missing_fields(r) if sendable else [],
        "pdf_result": r.get("PDF Letter") or "",
    }


def _rows(renewals: list, ids: set) -> list:
    optouts = sms.load_optouts()
    return [_row_json(i, r, id(r) in ids, optouts) for i, r in enumerate(renewals)]


def _log(line: str) -> None:
    print(line)
    _job["log"].append(line)


def _find(gen: int, scope: dict) -> None:
    def log(line: str) -> None:
        if _job["gen"] == gen:
            _log(line)

    try:
        renewals, targets = rr.collect(scope, log=log)
        error = None
    except Exception as e:  # noqa: BLE001
        traceback.print_exc()
        error = str(e) or e.__class__.__name__
    with _lock:
        if _job["gen"] != gen:
            return
        if error:
            _job.update(stage="idle", error=error)
            return
        _found.clear()
        _found.update(renewals=renewals, targets=targets, scope=scope)
        _job["rows"] = _rows(renewals, {id(t) for t in targets})
        _job["stage"] = "review"


def _finish(chosen: set[int], sms_chosen: set[int]) -> None:
    try:
        renewals = _found["renewals"]
        target_ids = {id(t) for t in _found["targets"]}
        to_send, sms_for = [], []
        for i, r in enumerate(renewals):
            if id(r) not in target_ids:
                continue
            if i in chosen:
                to_send.append(r)
                if i in sms_chosen:
                    sms_for.append(r)
            else:
                r["Reminder"] = "Not sent - you chose not to send"
        _job["result"] = rr.finish(renewals, to_send, _found["scope"], log=_log, sms_for=sms_for)
        _job["rows"] = _rows(renewals, set())
        _job["stage"] = "done"
    except Exception as e:  # noqa: BLE001
        traceback.print_exc()
        _job.update(stage="review", error=str(e) or e.__class__.__name__)


def _auto_state(saved: dict | None = None) -> dict:
    s = saved or rr.load_auto()
    template = rr.load_template()
    return {"ok": True, "settings": s, "scheduled": rr.schedule_exists() if s["enabled"] else False,
            "test_mode": bool(template and template[2]), "days": rr.DAY_NAMES, "within": rr.AUTO_WITHIN}


def _sms_state(saved: dict | None = None) -> dict:
    items = sms.list_items()
    pending = [i for i in items if i["status"] == "pending"]
    return {"ok": True, "settings": saved or sms.load_settings(), "status": sms.sms_status(),
            "task": sms.task_exists() if pending else None, "choices": sms.DAYS_AFTER_CHOICES,
            "items": [dict(i, due_nice=sms.nice(i["due"]),
                           finished_nice=sms.nice(i["finished"]) if i.get("finished") else "")
                      for i in items[:60]],
            "pending": len(pending)}


TEMPLATES_PATH = SCRIPT_DIR / "sms_templates.json"
_templates_lock = threading.Lock()


def load_templates() -> list[dict]:
    try:
        data = json.loads(TEMPLATES_PATH.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return []
    out = [{"name": str(t.get("name", "")).strip(), "text": str(t.get("text", "")),
            "saved": str(t.get("saved", ""))} for t in data if isinstance(t, dict)]
    return sorted([t for t in out if t["name"]], key=lambda t: t["name"].lower())


def _write_templates(items: list[dict]) -> None:
    tmp = TEMPLATES_PATH.with_suffix(".tmp")
    tmp.write_text(json.dumps(items, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp.replace(TEMPLATES_PATH)


def templates_action(payload: dict) -> list[dict]:
    """Save (add or replace by name) or delete an SMS template."""
    action = payload.get("action")
    name = " ".join(str(payload.get("name") or "").split())
    if not name:
        raise ValueError("Give the template a name.")
    if len(name) > 80:
        raise ValueError("Keep the template name under 80 characters.")
    with _templates_lock:
        items = load_templates()
        rest = [t for t in items if t["name"].lower() != name.lower()]
        if action == "save":
            text = str(payload.get("text") or "").strip()
            if not text:
                raise ValueError("The SMS message is empty - there's nothing to save.")
            if len(text) > 640:
                raise ValueError("The message is too long (640 characters at most).")
            rest.append({"name": name, "text": text, "saved": datetime.now().strftime("%Y-%m-%d %H:%M")})
        elif action == "delete":
            if len(rest) == len(items):
                raise ValueError(f'There is no template called "{name}".')
        else:
            raise ValueError("Unknown template action.")
        _write_templates(rest)
    return load_templates()


def parse_scope(payload: dict) -> dict:
    """The source (Act! group or renewal due support calls) and date range chosen on the page."""
    calls = payload.get("source") == "calls"
    group_id = str(payload.get("group_id") or "")
    if not calls and not group_id:
        raise ValueError("Pick an Act! group.")
    preset = str(payload.get("range", "all"))
    if preset == "all":
        today, start, end = rr.window(days=None)
    elif preset == "custom":
        try:
            start = date.fromisoformat(payload.get("start") or "")
            end = date.fromisoformat(payload.get("end") or "")
        except ValueError:
            raise ValueError("Pick both a start date and an end date.") from None
        today, start, end = rr.window(start=start, end=end)
    elif preset.isdigit() and int(preset) in PRESETS:
        today, start, end = rr.window(days=int(preset))
    else:
        raise ValueError("Unknown date range.")
    if calls:
        return {"source": "calls", "group_id": None, "group_name": rr.CALLS_NAME, "subgroups": False,
                "today": today, "start": start, "end": end}
    return {"source": "group", "group_id": group_id, "group_name": str(payload.get("group_name") or "Act! group"),
            "subgroups": bool(payload.get("subgroups")), "today": today, "start": start, "end": end}


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def _send(self, status, body: bytes, ctype: str):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, status, payload):
        self._send(status, json.dumps(payload, default=str).encode("utf-8"), "application/json")

    def _local(self) -> bool:
        allowed = (f"{HOST}:{PORT}", f"localhost:{PORT}")
        origin = self.headers.get("Origin")
        return self.headers.get("Host") in allowed and (origin is None or origin in [f"http://{h}" for h in allowed])

    def do_GET(self):
        path = urlparse(self.path).path
        if path in ("/", "/index.html"):
            self._send(200, HTML_PATH.read_bytes(), "text/html; charset=utf-8")
        elif path == "/logo.png" and LOGO_PATH.exists():
            self._send(200, LOGO_PATH.read_bytes(), "image/png")
        elif path == "/api/groups":
            try:
                rr.load_env()
                s = rr.app_settings()
                self._json(200, {"ok": True, "groups": rr.list_groups(rr.make_client()),
                                 "default": s.get("default_group"), "sender": s.get("sender_email")})
            except Exception as e:  # noqa: BLE001
                traceback.print_exc()
                self._json(200, {"ok": False, "error": str(e)})
        elif path == "/api/job":
            self._json(200, _job)
        elif path == "/api/auto":
            self._json(200, _auto_state())
        elif path == "/api/sms":
            self._json(200, _sms_state())
        elif path == "/api/sms/templates":
            self._json(200, {"ok": True, "templates": load_templates()})
        elif path == "/api/pdf":
            self._json(200, _pdf_state())
        elif path.startswith("/pdf/preview/"):
            try:
                pdf = _preview_pdf(path.rsplit("/", 1)[1])
            except Exception as e:  # noqa: BLE001
                return self._send(500, f"<p>PDF letter could not be built: {e}</p>".encode(), "text/html; charset=utf-8")
            if not pdf:
                return self._send(404, b"<p>Find the renewals first.</p>", "text/html; charset=utf-8")
            data = pdf.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Disposition", f"inline; filename*=UTF-8''{quote(pdf.name)}")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
        else:
            self._json(404, {"error": "Not found"})

    def do_POST(self):
        if not self._local():
            return self._json(403, {"ok": False, "error": "Forbidden"})
        path = urlparse(self.path).path
        if path == "/api/shutdown":
            self._json(200, {"ok": True})
            if _server is not None:
                threading.Thread(target=_server.shutdown, daemon=True).start()
            return
        try:
            payload = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
        except json.JSONDecodeError:
            return self._json(400, {"ok": False, "error": "Invalid request body."})

        if path == "/api/auto":
            try:
                return self._json(200, _auto_state(rr.save_auto(payload)))
            except (ValueError, RuntimeError, OSError) as e:
                return self._json(400, {"ok": False, "error": str(e)})

        if path == "/api/sms":
            try:
                return self._json(200, _sms_state(sms.save_settings(payload)))
            except (ValueError, RuntimeError, OSError, TimeoutError) as e:
                return self._json(400, {"ok": False, "error": str(e)})

        if path == "/api/pdf":
            try:
                on = pdf_letter.set_attach(bool(payload.get("attach")))
                print(f"{datetime.now():%Y-%m-%d %H:%M:%S} PDF letter attachment switched {'ON' if on else 'OFF'} on the page")
            except (OSError, ValueError) as e:
                return self._json(400, {"ok": False, "error": str(e)})
            return self._json(200, _pdf_state())

        if path == "/api/pdf/open":
            try:
                pdf = _preview_pdf(payload.get("index"))
            except Exception as e:  # noqa: BLE001
                return self._json(200, {"ok": False, "error": f"PDF letter could not be built: {e}"})
            if not pdf:
                return self._json(200, {"ok": False, "error": "Find the renewals first."})
            os.startfile(str(pdf))  # noqa: S606 - opens in the default PDF app
            return self._json(200, {"ok": True, "file": pdf.name})

        if path == "/api/pdf/folder":
            folder = pdf_letter.PDF_DIR
            folder.mkdir(parents=True, exist_ok=True)
            subprocess.Popen(["explorer.exe", str(folder)])
            return self._json(200, {"ok": True})

        if path == "/api/sms/enabled":
            try:
                saved = sms.set_enabled(bool(payload.get("enabled")))
                print(f"{datetime.now():%Y-%m-%d %H:%M:%S} SMS follow-up switched "
                      f"{'ON' if saved['enabled'] else 'OFF'} on the page")
                return self._json(200, _sms_state(saved))
            except (ValueError, RuntimeError, OSError) as e:
                return self._json(400, {"ok": False, "error": str(e)})

        if path == "/api/sms/templates":
            try:
                return self._json(200, {"ok": True, "templates": templates_action(payload)})
            except (ValueError, OSError) as e:
                return self._json(400, {"ok": False, "error": str(e)})

        if path == "/api/sms/cancel":
            try:
                item = sms.cancel(str(payload.get("id") or ""))
            except TimeoutError as e:
                return self._json(409, {"ok": False, "error": str(e)})
            if not item:
                return self._json(409, {"ok": False, "error": "That SMS isn't waiting any more."})
            return self._json(200, _sms_state())

        if path == "/api/sms/send-due":
            if not _sms_busy.acquire(blocking=False):
                return self._json(409, {"ok": False, "error": "Already sending."})
            try:
                summary = sms.send_due(email=True)
            except Exception as e:  # noqa: BLE001
                traceback.print_exc()
                return self._json(500, {"ok": False, "error": str(e)})
            finally:
                _sms_busy.release()
            state = _sms_state()
            state["summary"] = {k: summary[k] for k in ("sent", "failed", "skipped", "pending", "errors")}
            return self._json(200, state)

        with _lock:
            if _job["stage"] == "finishing":
                return self._json(409, {"ok": False, "error": "Still sending - wait for it to finish."})

            if path == "/api/find":
                try:
                    scope = parse_scope(payload)
                    rr.load_env()
                except (ValueError, FileNotFoundError) as e:
                    return self._json(400, {"ok": False, "error": str(e)})
                _found.clear()
                _job["gen"] += 1
                _job.update(stage="finding", log=[], rows=[], result=None, error=None,
                            window={"start": scope["start"], "end": scope["end"], "label": rr.window_label(scope)})
                threading.Thread(target=_find, args=(_job["gen"], scope), daemon=True).start()
                return self._json(200, {"ok": True, "gen": _job["gen"]})

            if path == "/api/finish":
                if _job["stage"] != "review" or not _found:
                    return self._json(409, {"ok": False, "error": "Find the renewals first."})
                try:
                    chosen = {int(i) for i in payload.get("send", [])}
                    sms_chosen = {int(i) for i in payload.get("sms", [])}
                except (TypeError, ValueError):
                    return self._json(400, {"ok": False, "error": "Invalid contact list."})
                _job.update(stage="finishing", log=[], error=None)
                threading.Thread(target=_finish, args=(chosen, sms_chosen), daemon=True).start()
                return self._json(200, {"ok": True})

        self._json(404, {"ok": False, "error": "Not found"})


def port_in_use(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.3)
        return s.connect_ex((HOST, port)) == 0


def main() -> int:
    p = argparse.ArgumentParser(description="Renewal Notifications Email SMS and PDF - Groups or Renewal Date dashboard")
    p.add_argument("--no-browser", action="store_true")
    p.add_argument("--log", help="write messages and errors to this file (for running with no console)")
    args = p.parse_args()
    url = f"http://{HOST}:{PORT}/"

    if port_in_use(PORT):
        print(f"The dashboard is already running at {url} - opening your browser to it.")
        if not args.no_browser:
            webbrowser.open(url)
        return 0

    global _server
    _server = ThreadingHTTPServer((HOST, PORT), Handler)
    print(f"Renewal Notifications Email SMS and PDF - Groups or Renewal Date running at {url}")
    if not args.no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        _server.serve_forever()
    except KeyboardInterrupt:
        pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
