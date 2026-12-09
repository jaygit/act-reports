#!/usr/bin/env python3
"""Auth validator for nginx auth_request. Server-to-server validation via
WordPress Application Password + auth_ref match. Listens on 127.0.0.1:8803.

Flow:
  1. nginx forwards the original request URI via X-Original-URI header.
  2. Extract auth_ref=wp-session:<wp-user> from the query string.
  3. Call validate-session on www.smarterautopilot.ie with HTTP Basic auth
     (WP_SERVICE_USER / WP_APP_PASSWORD from env — Application Password).
  4. Verify the returned user matches the auth_ref user.
  5. Cache positive results ≤60s. Network error = deny (fail closed).
"""
from dotenv import load_dotenv
load_dotenv()
import base64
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

# In-memory positive cache: auth_ref -> (user, expiry_timestamp)
_cache: dict[str, tuple[str, float]] = {}


def _basic_auth_header() -> str:
    """Build the HTTP Basic Authorization header from service credentials."""
    raw = f"{WP_SERVICE_USER}:{WP_APP_PASSWORD}"
    return "Basic " + base64.b64encode(raw.encode()).decode()


def _extract_auth_ref(original_uri: str) -> str | None:
    """Parse auth_ref=wp-session:<user> from the original request URI."""
    if not original_uri:
        return None
    parsed = urllib.parse.urlparse(original_uri)
    params = urllib.parse.parse_qs(parsed.query)
    auth_ref = params.get("auth_ref", [None])[0]
    if not auth_ref or not auth_ref.startswith("wp-session:"):
        return None
    return auth_ref[len("wp-session:"):]  # return just the username


def _validate_server_side(expected_user: str) -> bool:
    """Call validate-session with Application Password Basic auth.
    Returns True only if the session is valid AND the user matches."""
    # Check cache first
    now = time.monotonic()
    cached = _cache.get(expected_user)
    if cached and cached[1] > now:
        return True

    if not WP_SERVICE_USER or not WP_APP_PASSWORD:
        return False  # fail closed: no credentials configured

    req = urllib.request.Request(WP_VALIDATE_URL, method="GET")
    req.add_header("Authorization", _basic_auth_header())
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            body = json.loads(resp.read().decode())
            if body.get("valid") is True and body.get("user") == expected_user:
                _cache[expected_user] = (expected_user, now + CACHE_TTL_SECONDS)
                return True
            return False
    except Exception:
        return False  # network error = deny (fail closed)


class Handler(BaseHTTPRequestHandler):
    def _check(self):
        original_uri = self.headers.get("X-Original-URI", "")
        expected_user = _extract_auth_ref(original_uri)
        if not expected_user:
            self.send_response(401)
            self.end_headers()
            return
        if _validate_server_side(expected_user):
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
