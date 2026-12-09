#!/usr/bin/env python3
"""
Microsoft Graph API email sender for the ACT Cloud reporting service (Linux VM).

Replaces the Windows-only Outlook COM path (send_outlook.ps1 + outlook_mail.py)
with app-only (client credentials) Microsoft Graph API calls via msal.

Provides the same interface as the old outlook_mail module:
  - check(account) -> None (raises GraphMailError if credentials missing/invalid)
  - send_many(account, items, log) -> list of {"sent": bool, "confirmed": bool, "error": str}
  - send_one(account, to, subject, html) -> None (raises GraphMailError on failure)
  - GraphMailError exception

Environment variables (from .env on the VM, outside the repo):
  MS_TENANT_ID       - Azure AD tenant ID
  MS_CLIENT_ID       - App registration client ID
  MS_CLIENT_SECRET   - App registration client secret
  MS_SENDER_EMAIL    - Mailbox to send from (must be licensed, same tenant)
"""

from __future__ import annotations

import base64
import os
from pathlib import Path
from typing import Callable, Optional

import msal
import requests

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]


class GraphMailError(Exception):
    """Graph API email configuration or send failure."""


def _config() -> dict:
    """Read Graph credentials from environment. Raises GraphMailError if missing."""
    tenant_id = os.environ.get("MS_TENANT_ID", "").strip()
    client_id = os.environ.get("MS_CLIENT_ID", "").strip()
    client_secret = os.environ.get("MS_CLIENT_SECRET", "").strip()
    sender = os.environ.get("MS_SENDER_EMAIL", "").strip()
    missing = [
        name
        for name, value in (
            ("MS_TENANT_ID", tenant_id),
            ("MS_CLIENT_ID", client_id),
            ("MS_CLIENT_SECRET", client_secret),
            ("MS_SENDER_EMAIL", sender),
        )
        if not value
    ]
    if missing:
        raise GraphMailError(
            f"Missing Graph mail config: {', '.join(missing)} "
            f"(set in .env file on the VM)"
        )
    return {
        "tenant_id": tenant_id,
        "client_id": client_id,
        "client_secret": client_secret,
        "sender": sender,
    }


def _get_token(cfg: dict) -> str:
    """Acquire an app-only access token via client credentials flow."""
    authority = f"https://login.microsoftonline.com/{cfg['tenant_id']}"
    app = msal.ConfidentialClientApplication(
        client_id=cfg["client_id"],
        client_credential=cfg["client_secret"],
        authority=authority,
    )
    result = app.acquire_token_for_client(scopes=GRAPH_SCOPE)
    if "access_token" not in result:
        error = result.get("error_description", result.get("error", "unknown error"))
        raise GraphMailError(f"Could not acquire Graph token: {error}")
    return result["access_token"]


def _send_graph_email(token: str, sender: str, to: str, subject: str, html: str,
                      attachment_path: Optional[str] = None) -> None:
    """Send a single email via Graph API. Raises GraphMailError on failure."""
    url = f"{GRAPH_BASE}/users/{sender}/sendMail"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
    }

    message: dict = {
        "message": {
            "subject": subject,
            "body": {"contentType": "HTML", "content": html},
            "toRecipients": [{"emailAddress": {"address": to}}],
        },
        "saveToSentItems": True,
    }

    if attachment_path:
        path = Path(attachment_path)
        if not path.exists():
            raise GraphMailError(f"Attachment not found: {attachment_path}")
        content_bytes = path.read_bytes()
        message["message"]["attachments"] = [
            {
                "@odata.type": "#microsoft.graph.fileAttachment",
                "name": path.name,
                "contentBytes": base64.b64encode(content_bytes).decode("ascii"),
            }
        ]

    resp = requests.post(url, headers=headers, json=message, timeout=60)
    if resp.status_code not in (200, 202):
        error_text = resp.text[:500] if resp.text else f"HTTP {resp.status_code}"
        raise GraphMailError(f"Graph sendMail failed for {to}: {error_text}")


def check(account: str) -> None:
    """Verify Graph credentials are configured and a token can be acquired.

    The 'account' parameter is accepted for interface compatibility with the
    old outlook_mail module; the actual sender is MS_SENDER_EMAIL from the env.
    Raises GraphMailError if anything is wrong. Sends nothing.
    """
    cfg = _config()
    _get_token(cfg)  # raises GraphMailError if auth fails


def send_many(account: str, items: list[dict], log: Optional[Callable[[str], None]] = None) -> list[dict]:
    """Send items ({to, subject, html, attachment}). Returns one result per item:
    {"sent": bool, "confirmed": bool, "error": str}.

    With Graph API, "confirmed" is always True when sent (saveToSentItems=True).
    The 'account' parameter is accepted for interface compatibility; the sender
    is MS_SENDER_EMAIL from the environment.
    """
    results = [{"sent": False, "confirmed": False, "error": ""} for _ in items]
    if not items:
        return results

    try:
        cfg = _config()
        token = _get_token(cfg)
    except GraphMailError as e:
        for r in results:
            r["error"] = str(e)
        return results

    sender = cfg["sender"]
    for i, item in enumerate(items):
        try:
            _send_graph_email(
                token,
                sender,
                to=item["to"],
                subject=item["subject"],
                html=item.get("html", ""),
                attachment_path=item.get("attachment"),
            )
            results[i]["sent"] = True
            results[i]["confirmed"] = True  # saveToSentItems=True
            if log:
                log(f"  sent via Graph -> {item['to']}")
        except GraphMailError as e:
            results[i]["error"] = str(e)
            if log:
                log(f"  ! failed -> {item['to']}: {e}")

    return results


def send_one(account: str, to: str, subject: str, html: str) -> None:
    """Send a single email. Raises GraphMailError on failure."""
    cfg = _config()
    token = _get_token(cfg)
    _send_graph_email(token, cfg["sender"], to=to, subject=subject, html=html)
