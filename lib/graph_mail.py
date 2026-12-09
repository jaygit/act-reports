"""
Emails a link to a list of recipients via Microsoft Graph, using app-only
(client credentials) auth - no interactive sign-in, no signed-in user
context involved. Meant to be dropped in next to an existing pipeline
(e.g. time_and_billing_report.py) and called once you have a link worth
sharing - a OneDrive share URL in the intended use here, but this module
doesn't care what the link points to or where it came from.

This is a separate app registration/auth flow from onedrive_upload.py:
that one uses a *delegated* (device-code, signed-in-user) flow so it can
act as "you" against your OneDrive; this one uses an *application*
(app-only) flow so it can send mail unattended, with no one there to
approve a sign-in prompt.

One-time setup (Azure AD / Entra ID):
  1. An app registration with an Application (not Delegated) Mail.Send
     permission on Microsoft Graph, with admin consent granted.
  2. A client secret created for that app (Certificates & secrets).
  3. These four values in your .env file:
        MS_TENANT_ID=<Directory (tenant) ID>
        MS_CLIENT_ID=<Application (client) ID>
        MS_CLIENT_SECRET=<the client secret value>
        MS_SENDER_EMAIL=<mailbox to send from, e.g. patricklennon@smarterbusiness.ie>

     The mailbox in MS_SENDER_EMAIL must be a real, licensed mailbox in
     the same tenant as the app registration - an app-only token doesn't
     have a "me", so Graph is always told explicitly which mailbox to
     send as.

The mail template file (mail.txt by default) holds recipients, subject, and
body in one place, as three [section] blocks:

    # Recipients for the Time & Billing Report link email.
    # One email address per line. Blank lines and lines starting with # are ignored.
    [recipients]
    patricklennon@smarterbusiness.ie
    jayanth.vedagiri@gmail.com
    [subject]
    Time & Billing Report - 2026-09-26
    [body]
    Hi all,

    Here's this week's Time & Billing Report:

Whatever you write under [body] is used as-is (blank lines become paragraph
breaks; a single line break stays a line break within a paragraph) - the
link is appended as its own paragraph underneath it automatically, so don't
paste the link into the template yourself. Leave [subject] and/or [body]
empty and a sensible default is used instead (a generic subject, and just
the bare link with no lead-in text).

Usage as a library (this is the intended integration point):
    from graph_mail import send_link_email

    result = send_link_email(
        link="https://.../Time and Billing Report - 2026-09-26.xlsx",
        template_file="mail.txt",
    )
    # result == {"sent": [...], "failed": [(address, error), ...]}

    # Pass subject="..." to override whatever's under [subject] in the file.
    # Pass extra_lines=[...] to insert an extra paragraph (e.g. the criteria
    # a report was built with) between the template's body text and the link.
    # Pass link_text="..." to show a short readable name instead of the raw
    # (often long, encoded) link URL - the href is still the real link.

Usage from the command line (handy for testing this module by itself,
independent of the report pipeline):
    python graph_mail.py "<link>" [--template mail.txt] [--subject "..."] [--env ../.env] [--dry-run]
"""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path
from typing import Optional, Union

import msal
import requests

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]  # app-only: scopes come from the
                                                          # app's granted API permissions,
                                                          # not from this list's contents.

DEFAULT_SUBJECT = "Time & Billing Report"
SECTION_HEADERS = {"recipients", "subject", "body"}


class GraphMailError(Exception):
    """Raised for anything that stops mail going out at all: missing
    config, a bad/missing template file, or an auth failure. A single
    recipient's send failing does NOT raise this - see send_link_email's
    returned "failed" list for that."""


# -- mail template (recipients + subject + body) ---------------------------


def _parse_mail_template(path: Path) -> dict:
    """Parses the [recipients] / [subject] / [body] sections out of a mail
    template file. Section headers are matched case-insensitively and must
    be alone on their own line (e.g. "[recipients]", "[Subject]"). Anything
    before the first recognised header - such as the file's leading `#`
    comment lines - is ignored, same as a comment.

    [recipients]: one address per line; blank lines and lines starting with
    # are skipped.
    [subject]: all non-blank, non-# lines are joined with a space into a
    single subject line (in practice you'd just write one line here).
    [body]: kept as-is, including blank lines (which become paragraph
    breaks) - no comment-stripping, since a line starting with # might be
    perfectly intentional body text.
    """
    if not path.exists():
        raise GraphMailError(f"Mail template file not found: {path}")

    section: Optional[str] = None
    recipients: list[str] = []
    subject_lines: list[str] = []
    body_lines: list[str] = []

    for raw_line in path.read_text(encoding="utf-8").splitlines():
        stripped = raw_line.strip()
        header = (
            stripped[1:-1].strip().lower()
            if stripped.startswith("[") and stripped.endswith("]")
            else None
        )
        if header in SECTION_HEADERS:
            section = header
            continue

        if section is None:
            continue  # before the first recognised [section] header

        if section == "recipients":
            if not stripped or stripped.startswith("#"):
                continue
            recipients.append(stripped)
        elif section == "subject":
            if not stripped or stripped.startswith("#"):
                continue
            subject_lines.append(stripped)
        elif section == "body":
            body_lines.append(raw_line.rstrip("\n"))

    # Trim leading/trailing blank lines from the body, but keep blank lines
    # *within* it - those are paragraph breaks the user put there on purpose.
    while body_lines and not body_lines[0].strip():
        body_lines.pop(0)
    while body_lines and not body_lines[-1].strip():
        body_lines.pop()

    if not recipients:
        raise GraphMailError(
            f"No recipient addresses found under [recipients] in {path} "
            f"(blank lines and lines starting with # are ignored)"
        )

    return {
        "recipients": recipients,
        "subject": " ".join(subject_lines).strip(),
        "body_lines": body_lines,
    }


def _render_html_body(
    body_lines: list[str],
    link: Optional[str],
    extra_lines: Optional[list[str]] = None,
    link_text: Optional[str] = None,
) -> str:
    """Turns the template's free-text body into HTML paragraphs (a blank
    line starts a new <p>; single line breaks within a paragraph become
    <br>), then appends `extra_lines` (if given) as one more paragraph -
    joined with <br>, not escaped, so a caller can hand it simple inline
    markup like "<strong>...</strong>" - and finally the link as its own
    paragraph underneath that. This is the "paste the URL underneath the
    body text" step, done automatically on every send rather than by hand
    in the template.

    link_text: what the link displays as, e.g. a short readable name instead
    of the raw (often long, encoded) URL. The href is always the real
    `link`; this only changes the clickable text. Defaults to the raw link
    when not given.

    link: pass None for a message with no link at all (e.g. a status notice
    that there's nothing to share yet) - the link paragraph is omitted
    entirely rather than rendering a broken or empty href."""
    html_parts: list[str] = []
    if body_lines:
        paragraph: list[str] = []
        for line in body_lines + [""]:  # sentinel blank line flushes the last paragraph
            if line.strip():
                paragraph.append(line)
            elif paragraph:
                html_parts.append(f"<p>{'<br>'.join(paragraph)}</p>")
                paragraph = []
    if extra_lines:
        html_parts.append(f"<p>{'<br>'.join(extra_lines)}</p>")
    if link:
        html_parts.append(f'<p><a href="{link}">{link_text or link}</a></p>')
    return "\n".join(html_parts)


# -- auth -----------------------------------------------------------------


def _get_app_token(tenant_id: str, client_id: str, client_secret: str) -> str:
    app = msal.ConfidentialClientApplication(
        client_id,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
        client_credential=client_secret,
    )
    # Client-credentials tokens are cached by MSAL in-process; there's no
    # user account to key the cache on, so this is the whole acquisition -
    # MSAL itself will reuse the cached app token until it's close to
    # expiry rather than hitting the token endpoint every call.
    result = app.acquire_token_for_client(scopes=GRAPH_SCOPE)
    if not result or "access_token" not in result:
        error = (result or {}).get("error_description", "no token returned")
        raise GraphMailError(f"Could not get a Graph app-only token: {error}")
    return result["access_token"]


# -- sending ----------------------------------------------------------------


def _send_one(token: str, sender: str, to_address: str, subject: str, html_body: str) -> None:
    url = f"{GRAPH_BASE}/users/{sender}/sendMail"
    payload = {
        "message": {
            "subject": subject,
            "body": {"contentType": "HTML", "content": html_body},
            "toRecipients": [{"emailAddress": {"address": to_address}}],
        },
        "saveToSentItems": "true",
    }
    res = requests.post(
        url,
        headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
        json=payload,
        timeout=30,
    )
    if res.status_code != 202:
        raise GraphMailError(
            f"Graph sendMail failed for {to_address} (HTTP {res.status_code}): {res.text}"
        )


def send_link_email(
    link: Optional[str],
    template_file: Union[str, Path] = "mail.txt",
    subject: Optional[str] = None,
    extra_lines: Optional[list[str]] = None,
    link_text: Optional[str] = None,
    tenant_id: Optional[str] = None,
    client_id: Optional[str] = None,
    client_secret: Optional[str] = None,
    sender: Optional[str] = None,
    dry_run: bool = False,
) -> dict:
    """Sends an email to every address under [recipients] in
    `template_file`, as one separate email per recipient (so no recipient
    sees anyone else's address). The email's subject comes from
    [subject] in the file, and its body from [body] with `link` appended
    underneath as its own paragraph - unless overridden below.

    link: pass None to send a notice with no link at all (e.g. "nothing
    matched your criteria this time") instead of a report link.

    subject: overrides whatever's under [subject] in the template (and its
    own fallback, if that section is empty, is DEFAULT_SUBJECT).

    extra_lines: optional extra lines of (unescaped) HTML rendered as one
    more paragraph between the template's [body] text and the link - e.g.
    the criteria a report was built with. Joined with <br>, so pass each
    line of the block as a separate list entry.

    link_text: what the link displays as instead of the raw `link` URL
    (which is often long and encoded, e.g. a SharePoint "Doc.aspx?..."
    address) - the href is still the real link, only the clickable text
    changes.

    Any of tenant_id / client_id / client_secret / sender left as None
    falls back to MS_TENANT_ID / MS_CLIENT_ID / MS_CLIENT_SECRET /
    MS_SENDER_EMAIL from the environment. The caller is expected to have
    already loaded its .env (e.g. via python-dotenv), the same way the
    rest of this pipeline does - this function does not load .env itself
    when used as a library, only when run as a CLI script (see main()).

    Returns {"sent": [address, ...], "failed": [(address, error), ...]}.
    Only raises GraphMailError for something that would stop ALL sends
    (missing config, a bad/missing template file, auth failure) - check
    the "failed" list to know whether any individual recipient's send
    didn't go through.
    """
    tenant_id = tenant_id or os.environ.get("MS_TENANT_ID")
    client_id = client_id or os.environ.get("MS_CLIENT_ID")
    client_secret = client_secret or os.environ.get("MS_CLIENT_SECRET")
    sender = sender or os.environ.get("MS_SENDER_EMAIL")

    # Template is parsed regardless of dry-run - that's the one thing
    # dry-run exists to let you check.
    template = _parse_mail_template(Path(template_file))
    recipients = template["recipients"]
    final_subject = subject or template["subject"] or DEFAULT_SUBJECT
    html_body = _render_html_body(template["body_lines"], link, extra_lines=extra_lines, link_text=link_text)

    if dry_run:
        # Deliberately does NOT require MS_TENANT_ID/etc. to be set yet -
        # the whole point of dry-run is to sanity-check the template and
        # the rendered message before Graph auth is even wired up.
        print(f"[dry-run] Would send from {sender or '(MS_SENDER_EMAIL not set)'}, "
              f"subject {final_subject!r}, to {len(recipients)} recipient(s):")
        for addr in recipients:
            print(f"  - {addr}")
        body_preview = "\n".join(template["body_lines"]) if template["body_lines"] else "(no body text in template)"
        extra_preview = ("\n".join(extra_lines) + "\n") if extra_lines else ""
        link_preview = f"{link_text or link} (-> {link})  <- appended automatically" if link else "(no link in this message)"
        print(f"[dry-run] Body:\n{body_preview}\n{extra_preview}{link_preview}")
        return {"sent": [], "failed": [], "dry_run": True, "recipients": recipients}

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
            f"(set in .env, or pass explicitly to send_link_email())"
        )

    token = _get_app_token(tenant_id, client_id, client_secret)

    sent: list[str] = []
    failed: list[tuple[str, str]] = []
    for addr in recipients:
        try:
            _send_one(token, sender, addr, final_subject, html_body)
            sent.append(addr)
            print(f"  sent -> {addr}")
        except GraphMailError as e:
            failed.append((addr, str(e)))
            print(f"  ! failed -> {addr}: {e}", file=sys.stderr)

    return {"sent": sent, "failed": failed}


# --------------------------------------------------------------------------
# CLI (for testing this module on its own)
# --------------------------------------------------------------------------


def main():
    parser = argparse.ArgumentParser(
        description="Email a link to everyone in a mail template file, via Microsoft Graph (app-only)."
    )
    parser.add_argument("link", help="The link to send (e.g. a OneDrive share URL).")
    parser.add_argument(
        "--template",
        default="mail.txt",
        help="Path to the mail template file - [recipients]/[subject]/[body] sections "
        "(default: mail.txt next to this script).",
    )
    parser.add_argument(
        "--subject",
        default=None,
        help="Override the subject from the template's [subject] section.",
    )
    parser.add_argument(
        "--link-text",
        default=None,
        help="What the link displays as, instead of the raw URL (href stays the real link).",
    )
    parser.add_argument(
        "--env",
        default=None,
        help="Path to a .env file to load first (default: ../.env next to this script).",
    )
    parser.add_argument(
        "--dry-run", action="store_true", help="Print what would be sent without calling Graph."
    )
    args = parser.parse_args()

    from dotenv import load_dotenv

    script_dir = Path(__file__).resolve().parent
    env_path = Path(args.env) if args.env else script_dir.parent / ".env"
    if env_path.exists():
        load_dotenv(env_path)
    else:
        print(f"(no .env found at {env_path} - relying on already-exported environment variables)")

    try:
        result = send_link_email(
            args.link,
            template_file=args.template,
            subject=args.subject,
            link_text=args.link_text,
            dry_run=args.dry_run,
        )
    except GraphMailError as e:
        print(f"! {e}", file=sys.stderr)
        sys.exit(1)

    if not args.dry_run:
        print(f"Done: {len(result['sent'])} sent, {len(result['failed'])} failed.")
        if result["failed"]:
            sys.exit(1)


if __name__ == "__main__":
    main()
