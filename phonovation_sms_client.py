"""Client for the Phonovation SMS API v2 (formerly InteractSMS).

Docs: https://developers.phonovation.com/interactsms-api/api-reference/introduction
  POST https://auth.interactsms.com/token       OAuth password grant -> JWT (valid 120s)
  POST https://api.interactsms.com/api/v2/Campaign   send SMS to one or many recipients
  GET  https://api.interactsms.com/api/v2/senderlist list approved sender IDs
Auth header: "Authorization: Bearer <access_token>"
"""
import base64
import hashlib
import time
import uuid

import requests

DEFAULT_API_URL = "https://api.interactsms.com/api/v2"
DEFAULT_AUTH_URL = "https://auth.interactsms.com/token"
MAX_RECIPIENTS = 1000  # API allows ~400,000; smaller requests keep failures contained
MAX_PARTS = 4

SENDER_TYPES = {0: "ComReg (delivers to Irish numbers)",
                1: "International (will NOT deliver to Irish numbers)",
                2: "Numeric (two-way)"}

# GSM 03.38 basic set; the extension set costs two characters each.
GSM_BASIC = set("@£$¥èéùìòÇ\nØø\rÅåΔ_ΦΓΛΩΠΨΣΘΞÆæßÉ !\"#¤%&'()*+,-./0123456789:;<=>?"
                "¡ABCDEFGHIJKLMNOPQRSTUVWXYZÄÖÑÜ§¿abcdefghijklmnopqrstuvwxyzäöñüà")
GSM_EXTENDED = set("^{}\\[~]|€\f")


class PhonovationError(RuntimeError):
    pass


class PhonovationSMSClient:
    def __init__(self, username, password, api_url=DEFAULT_API_URL, auth_url=DEFAULT_AUTH_URL, timeout=30):
        self.username = username
        self.password = password
        self.api_url = api_url.rstrip("/")
        self.auth_url = auth_url
        self.timeout = timeout
        self._token = None
        self._expires = 0
        self.session = requests.Session()

    # --- auth -------------------------------------------------------------

    def _authorize(self):
        resp = self.session.post(self.auth_url, timeout=self.timeout, data={
            "grant_type": "password", "client_id": "ismstoken",
            "username": self.username, "password": self.password,
        })
        if resp.status_code != 200:
            raise PhonovationError(f"Phonovation login failed ({resp.status_code}): {resp.text[:300]}")
        data = resp.json()
        self._token = data["access_token"]
        # Tokens only last 120s; renew a little early.
        self._expires = time.monotonic() + int(data.get("expires_in", 120)) - 15

    def _request(self, method, path, retry=True, **kwargs):
        if not self._token or time.monotonic() >= self._expires:
            self._authorize()
        resp = self.session.request(
            method, f"{self.api_url}{path}", timeout=self.timeout,
            headers={"Authorization": f"Bearer {self._token}", "Accept": "application/json"}, **kwargs
        )
        if resp.status_code == 401 and retry:
            self._token = None
            return self._request(method, path, retry=False, **kwargs)
        try:
            body = resp.json()
        except ValueError:
            body = None
        if resp.status_code >= 400:
            if isinstance(body, dict):
                detail = f"{body.get('message')} {body.get('errors') or ''}"
            elif resp.text.lstrip().startswith("<"):
                # An HTML page means Phonovation's front web server refused it before the SMS API saw it.
                detail = "Phonovation's web server refused the request before it reached the SMS API"
                if "sendAt" in (kwargs.get("json") or {}):
                    detail += " (it refuses scheduled sends; ask support@phonovation.com to enable sendAt)"
            else:
                detail = resp.text[:500]
            raise PhonovationError(f"Phonovation API error ({resp.status_code}): {detail}")
        return body

    # --- endpoints --------------------------------------------------------

    def list_senders(self):
        return self._request("GET", "/senderlist") or []

    def send_campaign(self, text, sender, recipients, campaign_name=None, send_at=None):
        """recipients: list of {"msisdn": "3538...", "notifyId": "..."}.

        send_at is Irish local time, "yyyy-MM-ddTHH:mm" (no Z / offset).
        Returns {"success": bool, "message": str, "errors": [str]}.
        """
        body = {"text": text, "from": sender, "recipientInfo": recipients}
        if campaign_name:
            body["campaignName"] = campaign_name[:30]
        if send_at:
            body["sendAt"] = send_at
        return self._request("POST", "/Campaign", json=body)


# --- helpers ------------------------------------------------------------------

def sms_parts(text):
    """Return (parts, encoding) using Phonovation's billing table."""
    if all(ch in GSM_BASIC or ch in GSM_EXTENDED for ch in text):
        length = sum(2 if ch in GSM_EXTENDED else 1 for ch in text)
        single, multi, encoding = 160, 153, "GSM"
    else:
        # UTF-16 code units, so emoji count double.
        length = len(text.encode("utf-16-le")) // 2
        single, multi, encoding = 70, 67, "Unicode"
    if length <= single:
        return 1, encoding
    return -(-length // multi), encoding


def contact_notify_id(contact_id):
    """Pack an Act! contact GUID (36 chars) into a 22-char notifyId (limit 30)."""
    try:
        return base64.urlsafe_b64encode(uuid.UUID(contact_id).bytes).decode().rstrip("=")
    except (ValueError, AttributeError, TypeError):
        return str(contact_id)[:30]


def contact_id_from_notify_id(notify_id):
    if not notify_id:
        return None
    if len(notify_id) == 22:
        try:
            return str(uuid.UUID(bytes=base64.urlsafe_b64decode(notify_id + "==")))
        except ValueError:
            pass
    return notify_id


def verify_signature(secret, *fields):
    """SMS-Verify = MD5(field1 + field2 + client secret), lower-case hex."""
    return hashlib.md5(("".join(fields) + secret).encode("utf-8")).hexdigest()
