#!/usr/bin/env python3
"""Auth validator for nginx auth_request. Calls mcp-admin validate-session
and returns 204 (valid) or 401 (invalid). Listens on 127.0.0.1:8803."""
import json, urllib.request, urllib.error
from http.server import BaseHTTPRequestHandler, HTTPServer

WP_VALIDATE_URL = "https://www.smarterautopilot.ie/wp-json/sap-mcp-admin/v1/validate-session"

class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        cookie = self.headers.get("Cookie", "")
        auth = self.headers.get("Authorization", "")
        req = urllib.request.Request(WP_VALIDATE_URL, method="GET")
        if cookie:
            req.add_header("Cookie", cookie)
        if auth:
            req.add_header("Authorization", auth)
        try:
            with urllib.request.urlopen(req, timeout=10) as resp:
                body = json.loads(resp.read().decode())
                if body.get("valid") is True:
                    self.send_response(204)
                else:
                    self.send_response(401)
        except Exception:
            self.send_response(401)  # network error = deny
        self.end_headers()

    def do_POST(self):
        self.do_GET()

    def log_message(self, *args):
        pass

if __name__ == "__main__":
    HTTPServer(("127.0.0.1", 8803), Handler).serve_forever()
