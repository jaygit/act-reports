#!/usr/bin/env python3
"""
Renewal Notifications Email SMS and PDF - Groups or Renewal Date - PDF renewal letter.

Builds one personalised PDF letter per renewal row (wording in pdf_letter.json).
The email it is attached to is sent through Outlook (outlook_mail.py).
"""

from __future__ import annotations

import json
import re
from datetime import date, datetime
from pathlib import Path
from typing import Optional
from xml.sax.saxutils import escape

SCRIPT_DIR = Path(__file__).resolve().parent
CONFIG_PATH = SCRIPT_DIR / "pdf_letter.json"
PDF_DIR = SCRIPT_DIR / "output" / "pdf"


def load_config() -> dict:
    return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))


def attach_on() -> bool:
    try:
        return bool(load_config().get("attach", True))
    except (OSError, ValueError):
        return False


def set_attach(on: bool) -> bool:
    cfg = load_config()
    cfg["attach"] = bool(on)
    tmp = CONFIG_PATH.with_suffix(".tmp")
    tmp.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp.replace(CONFIG_PATH)
    return cfg["attach"]


def _money(v) -> str:
    if v in (None, ""):
        return ""
    try:
        return f"€{float(v):,.2f}"
    except (TypeError, ValueError):
        return str(v)


def merge_fields(r: dict, cfg: Optional[dict] = None) -> dict:
    cfg = cfg or load_config()
    a = r.get("_address") or {}
    cf = r.get("_custom") or {}
    due = r.get("Renewal Due")
    return {
        "First Name": r.get("First Name") or "",
        "Contact": r.get("Contact") or "",
        "Company": r.get("Company") or "",
        "Email": r.get("Email") or "",
        "Address line 1": a.get("line1") or "",
        "Address line 2": a.get("line2") or "",
        "Address line 3": a.get("line3") or "",
        "Town": a.get("city") or "",
        "County": a.get("state") or "",
        "Postcode": a.get("postalCode") or "",
        "Membership No": str(cf.get(cfg.get("membership_no_field", "")) or ""),
        "Renewal Date": f"{due.day} {due:%B %Y}" if isinstance(due, date) else "",
        "Total Paid": _money(cf.get(cfg.get("total_field", ""))),
        "Product": r.get("Product") or "",
    }


def fill(text: str, fields: dict) -> str:
    return re.sub(r"<([^<>]+)>", lambda m: fields.get(m.group(1), m.group(0)), text)


def missing_fields(r: dict) -> list[str]:
    """Merge fields used in the letter that are blank for this contact."""
    cfg = load_config()
    f = merge_fields(r, cfg)
    used = re.findall(r"<([^<>]+)>", cfg.get("heading", "") + " " + " ".join(cfg.get("paragraphs", [])))
    return sorted({u for u in used if u in f and not f[u]})


def build(r: dict, out_dir: Optional[Path] = None, used: Optional[set] = None) -> Path:
    """used: names already taken in this batch, so two contacts never share one file."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

    cfg = load_config()
    f = merge_fields(r, cfg)
    out_dir = out_dir or PDF_DIR / datetime.now().strftime("%Y-%m-%d")
    out_dir.mkdir(parents=True, exist_ok=True)
    name = re.sub(r'[\\/:*?"<>|]', "", fill(cfg["file_name"], f)).strip() or "Renewal letter.pdf"
    path = out_dir / name
    if used is not None:
        stem, n = path.stem, 2
        while path.name.lower() in used:
            path = out_dir / f"{stem} ({n}).pdf"
            n += 1
        used.add(path.name.lower())

    ss = getSampleStyleSheet()
    body = ParagraphStyle("b", parent=ss["Normal"], fontSize=11, leading=16, spaceAfter=10)
    addr = ParagraphStyle("a", parent=body, spaceAfter=0)
    head = ParagraphStyle("h", parent=body, fontName="Helvetica-Bold", spaceBefore=6)
    doc = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=25 * mm, rightMargin=25 * mm,
                            topMargin=25 * mm, bottomMargin=25 * mm, title=fill(cfg.get("title", ""), f))
    story = [Paragraph(escape(v), addr) for v in (fill(l, f).strip() for l in cfg.get("address_lines", [])) if v]
    story.append(Spacer(1, 18))
    if cfg.get("heading"):
        story.append(Paragraph(escape(fill(cfg["heading"], f)), head))
    story += [Paragraph(escape(fill(p, f)), body) for p in cfg.get("paragraphs", [])]
    doc.build(story)
    return path
