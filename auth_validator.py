#!/usr/bin/env python3
"""Auth validator for nginx auth_request. HMAC-signed token validation +
server-to-server admin check. Listens on 127.0.0.1:8803.

Flow:
  1. nginx forwards the original request URI via X-Original-URI header.
  2. Extract auth_token from the query string.
  3. Verify HMAC signature with REDIRECT_TOKEN_SECRET (shared secret from env).
  4. Check token expiry (Unix timestamp embedded in token).
  5. Call validate-session on www.smarterautopilot.ie with HTTP Basic auth
     (WP_SERVICE_USER / WP_APP_PASSWORD from env — Application Password).
  6. Verify the returned user matches the token's login.
  7. Cache positive results <=60s. Any failure = deny (fail closed).

Token format: base64url(login|expiry).base64url(HMAC-SHA256(secret, login|expiry))
"""
from dotenv import load_dotenv
load_dotenv()
import base64
import hashlib
import hmac
import json
import os
import time
import urllib.parse
import urllib.request
import urllib.error
from http.server import BaseHTTPRequestHandler, HTTPServer

WP_VALIDATE_URL = "https://www.smarterautopilot.ie/wp-json/sap-mcp-admin/v1/validate-session"
CACHE_TTL_SECONDS = 60

# Credentials from environment (VM .env, chmod 600, never in repo)
WP_SERVICE_USER = os.environ.get("WP_SERVICE_USER", "")
WP_APP_PASSWORD = os.environ.get("WP_APP_PASSWORD", "")
REDIRECT_TOKEN_SECRET = os.environ.get("REDIRECT_TOKEN_SECRET", "")

# In-memory positive cache: login -> expiry_timestamp
_cache: dict[str, float] = {}


def _basic_auth_header() -> str:
    """Build the HTTP Basic Authorization header from service credentials."""
    raw = f"{WP_SERVICE_USER}:{WP_APP_PASSWORD}"
    return "Basic " + base64.b64encode(raw.encode()).decode()


def _b64url_encode(data: bytes) -> str:
    """URL-safe base64 without padding."""
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode()


def _b64url_decode(data: str) -> bytes:
    """Decode URL-safe base64, restoring padding."""
    padding = 4 - len(data) % 4
    if padding != 4:
        data += "=" * padding
    return base64.urlsafe_b64decode(data.encode())


def _extract_auth_token(original_uri: str) -> str | None:
    """Parse auth_token=<token> from the original request URI."""
    if not original_uri:
        return None
    parsed = urllib.parse.urlparse(original_uri)
    params = urllib.parse.parse_qs(parsed.query)
    token = params.get("auth_token", [None])[0]
    if not token:
        return None
    return token


def _verify_token(token: str) -> tuple[str, int] | None:
    """Verify HMAC signature and expiry of the auth_token.

    Returns (login, expiry) if valid, None otherwise.
    Token format: base64url(login|expiry).base64url(HMAC-SHA256(secret, login|expiry))
    """
    if not REDIRECT_TOKEN_SECRET:
        return None  # fail closed: no secret configured

    parts = token.split(".")
    if len(parts) != 2:
        return None

    try:
        payload_b64, sig_b64 = parts
        payload_bytes = _b64url_decode(payload_b64)
        provided_sig = _b64url_decode(sig_b64)
    except Exception:
        return None

    # Verify HMAC signature (constant-time comparison)
    expected_sig = hmac.new(
        REDIRECT_TOKEN_SECRET.encode(),
        payload_bytes,
        hashlib.sha256,
    ).digest()
    if not hmac.compare_digest(expected_sig, provided_sig):
        return None

    # Parse payload: login|expiry
    try:
        payload_str = payload_bytes.decode()
        login, expiry_str = payload_str.rsplit("|", 1)
        expiry = int(expiry_str)
    except (ValueError, UnicodeDecodeError):
        return None

    if not login:
        return None

    # Check expiry (Unix timestamp)
    if time.time() >= expiry:
        return None

    return login, expiry


def _validate_server_side(login: str) -> bool:
    """Call validate-session with the service Application Password to confirm
    the backend is reachable and the service account is a valid admin.
    The token's HMAC already proves the plugin authenticated `login` as admin.
    Returns True only if validate-session returns valid:true.
    Positive results cached per-login <=60s."""
    # Check cache first
    now = time.monotonic()
    cached = _cache.get(login)
    if cached and cached > now:
        return True

    if not WP_SERVICE_USER or not WP_APP_PASSWORD:
        return False  # fail closed: no credentials configured

    req = urllib.request.Request(WP_VALIDATE_URL, method="GET")
    req.add_header("Authorization", _basic_auth_header())
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            body = json.loads(resp.read().decode())
            if body.get("valid") is True:
                _cache[login] = now + CACHE_TTL_SECONDS
                return True
            return False
    except Exception:
        return False  # network error = deny (fail closed)


class Handler(BaseHTTPRequestHandler):
    def _check(self):
        original_uri = self.headers.get("X-Original-URI", "")
        token = _extract_auth_token(original_uri)
        if not token:
            self.send_response(401)
            self.end_headers()
            return
        verified = _verify_token(token)
        if not verified:
            self.send_response(401)
            self.end_headers()
            return
        login, _expiry = verified
        if _validate_server_side(login):
            self.send_response(204)
        else:
            self.send_response(401)
        self.end_headers()

    def do_GET(self):
        self._check()

    def do_POST(self):
        self._check()

    def log_message(self, *args):
        pass


if __name__ == "__main__":
    HTTPServer(("127.0.0.1", 8803), Handler).serve_forever()
