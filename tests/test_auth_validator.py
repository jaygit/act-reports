#!/usr/bin/env python3
"""Tests for auth_validator — HMAC-signed token validation + server-to-server
admin check.

Covers:
  - Valid HMAC token + not expired + matching admin user → allow (204)
  - Bad HMAC signature → deny (401)
  - Expired token → deny (401)
  - Malformed token → deny (401)
  - Missing auth_token → deny (401)
  - Token user mismatch with validate-session → deny (401)
  - Network error → deny (401, fail closed)
  - No secret configured → deny (401)
  - No credentials configured → deny (401)
  - Positive result cached <=60s
"""

import base64
import hashlib
import hmac
import os
import sys
import time
import unittest
from unittest.mock import patch, MagicMock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import auth_validator
from auth_validator import (
    Handler,
    _extract_auth_token,
    _verify_token,
    _validate_server_side,
    _b64url_encode,
)

TEST_SECRET = "test-secret-key-for-hmac-signing"


def make_token(login: str, expiry: int, secret: str = TEST_SECRET) -> str:
    """Create a valid auth_token for testing."""
    payload = f"{login}|{expiry}".encode()
    sig = hmac.new(secret.encode(), payload, hashlib.sha256).digest()
    return f"{_b64url_encode(payload)}.{_b64url_encode(sig)}"


class TestExtractAuthToken(unittest.TestCase):
    """_extract_auth_token parses auth_token=<token> from a URI."""

    def test_valid_token(self):
        token = make_token("admin", int(time.time()) + 300)
        uri = f"/dashboard?auth_token={token}"
        self.assertEqual(_extract_auth_token(uri), token)

    def test_token_with_other_params(self):
        token = make_token("jdoe", int(time.time()) + 300)
        uri = f"/api/job?foo=bar&auth_token={token}&baz=qux"
        self.assertEqual(_extract_auth_token(uri), token)

    def test_missing_token(self):
        self.assertIsNone(_extract_auth_token("/dashboard"))

    def test_empty_uri(self):
        self.assertIsNone(_extract_auth_token(""))

    def test_url_encoded_token(self):
        token = make_token("admin@example.com", int(time.time()) + 300)
        encoded = urllib.parse.quote(token, safe="")
        uri = f"/?auth_token={encoded}"
        self.assertEqual(_extract_auth_token(uri), token)


import urllib.parse  # noqa: E402


class TestVerifyToken(unittest.TestCase):
    """_verify_token validates HMAC signature and expiry."""

    def setUp(self):
        auth_validator.REDIRECT_TOKEN_SECRET = TEST_SECRET

    def test_valid_token(self):
        expiry = int(time.time()) + 300
        token = make_token("admin", expiry)
        result = _verify_token(token)
        self.assertIsNotNone(result)
        login, exp = result
        self.assertEqual(login, "admin")
        self.assertEqual(exp, expiry)

    def test_expired_token(self):
        expiry = int(time.time()) - 10
        token = make_token("admin", expiry)
        self.assertIsNone(_verify_token(token))

    def test_bad_signature(self):
        expiry = int(time.time()) + 300
        # Create token with wrong secret
        token = make_token("admin", expiry, secret="wrong-secret")
        self.assertIsNone(_verify_token(token))

    def test_tampered_payload(self):
        expiry = int(time.time()) + 300
        token = make_token("admin", expiry)
        payload_b64, sig_b64 = token.split(".")
        # Tamper: change payload to a different user
        tampered_payload = _b64url_encode(f"attacker|{expiry}".encode())
        tampered = f"{tampered_payload}.{sig_b64}"
        self.assertIsNone(_verify_token(tampered))

    def test_malformed_token_no_dot(self):
        self.assertIsNone(_verify_token("notoken"))

    def test_malformed_token_too_many_parts(self):
        self.assertIsNone(_verify_token("a.b.c"))

    def test_malformed_base64(self):
        self.assertIsNone(_verify_token("!!!.???"))

    def test_empty_login(self):
        expiry = int(time.time()) + 300
        payload = f"|{expiry}".encode()
        sig = hmac.new(TEST_SECRET.encode(), payload, hashlib.sha256).digest()
        token = f"{_b64url_encode(payload)}.{_b64url_encode(sig)}"
        self.assertIsNone(_verify_token(token))

    def test_no_secret_configured(self):
        auth_validator.REDIRECT_TOKEN_SECRET = ""
        expiry = int(time.time()) + 300
        token = make_token("admin", expiry)
        self.assertIsNone(_verify_token(token))

    def test_non_numeric_expiry(self):
        payload = b"admin|notanumber"
        sig = hmac.new(TEST_SECRET.encode(), payload, hashlib.sha256).digest()
        token = f"{_b64url_encode(payload)}.{_b64url_encode(sig)}"
        self.assertIsNone(_verify_token(token))


class TestValidateServerSide(unittest.TestCase):
    """_validate_server_side calls validate-session with Basic auth and checks user match."""

    def setUp(self):
        auth_validator._cache.clear()
        auth_validator.WP_SERVICE_USER = "svc-account"
        auth_validator.WP_APP_PASSWORD = "app-password-123"

    def tearDown(self):
        auth_validator._cache.clear()

    @patch("auth_validator.urllib.request.urlopen")
    def test_valid_session_matching_user(self, mock_urlopen):
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": true, "user": "admin"}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        self.assertTrue(_validate_server_side("admin"))

        # Verify Basic auth header was sent
        call_req = mock_urlopen.call_args[0][0]
        auth_header = call_req.get_header("Authorization")
        self.assertIsNotNone(auth_header)
        self.assertTrue(auth_header.startswith("Basic "))

    @patch("auth_validator.urllib.request.urlopen")
    def test_user_mismatch_denied(self, mock_urlopen):
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": true, "user": "other-user"}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        self.assertFalse(_validate_server_side("admin"))

    @patch("auth_validator.urllib.request.urlopen")
    def test_invalid_session_denied(self, mock_urlopen):
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": false}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        self.assertFalse(_validate_server_side("admin"))

    @patch("auth_validator.urllib.request.urlopen")
    def test_network_error_denied(self, mock_urlopen):
        mock_urlopen.side_effect = Exception("Connection refused")
        self.assertFalse(_validate_server_side("admin"))

    def test_no_credentials_denied(self):
        auth_validator.WP_SERVICE_USER = ""
        auth_validator.WP_APP_PASSWORD = ""
        self.assertFalse(_validate_server_side("admin"))

    @patch("auth_validator.urllib.request.urlopen")
    def test_positive_result_cached(self, mock_urlopen):
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": true, "user": "admin"}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        # First call hits the network
        self.assertTrue(_validate_server_side("admin"))
        self.assertEqual(mock_urlopen.call_count, 1)

        # Second call within TTL uses cache (no new network call)
        self.assertTrue(_validate_server_side("admin"))
        self.assertEqual(mock_urlopen.call_count, 1)

    @patch("auth_validator.urllib.request.urlopen")
    def test_cache_expires_after_ttl(self, mock_urlopen):
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": true, "user": "admin"}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        # First call
        self.assertTrue(_validate_server_side("admin"))
        self.assertEqual(mock_urlopen.call_count, 1)

        # Simulate cache expiry by backdating
        auth_validator._cache["admin"] = time.monotonic() - 1

        # Should hit network again
        self.assertTrue(_validate_server_side("admin"))
        self.assertEqual(mock_urlopen.call_count, 2)


class TestHandlerIntegration(unittest.TestCase):
    """End-to-end handler tests with HMAC token."""

    def setUp(self):
        auth_validator._cache.clear()
        auth_validator.REDIRECT_TOKEN_SECRET = TEST_SECRET
        auth_validator.WP_SERVICE_USER = "svc"
        auth_validator.WP_APP_PASSWORD = "secret"

    def tearDown(self):
        auth_validator._cache.clear()

    def _make_handler(self, original_uri):
        """Create a Handler instance with mocked headers and response."""
        handler = Handler.__new__(Handler)
        handler.headers = {"X-Original-URI": original_uri}
        handler.send_response = MagicMock()
        handler.end_headers = MagicMock()
        return handler

    def _valid_uri(self, login="admin"):
        token = make_token(login, int(time.time()) + 300)
        return f"/?auth_token={token}"

    @patch("auth_validator.urllib.request.urlopen")
    def test_handler_valid_returns_204(self, mock_urlopen):
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": true, "user": "admin"}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        h = self._make_handler(self._valid_uri("admin"))
        h.do_GET()
        h.send_response.assert_called_once_with(204)

    @patch("auth_validator.urllib.request.urlopen")
    def test_handler_mismatch_returns_401(self, mock_urlopen):
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": true, "user": "other"}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        h = self._make_handler(self._valid_uri("admin"))
        h.do_GET()
        h.send_response.assert_called_once_with(401)

    def test_handler_no_token_returns_401(self):
        h = self._make_handler("/dashboard")
        h.do_GET()
        h.send_response.assert_called_once_with(401)

    def test_handler_bad_signature_returns_401(self):
        expiry = int(time.time()) + 300
        bad_token = make_token("admin", expiry, secret="wrong-secret")
        h = self._make_handler(f"/?auth_token={bad_token}")
        h.do_GET()
        h.send_response.assert_called_once_with(401)

    def test_handler_expired_token_returns_401(self):
        expiry = int(time.time()) - 10
        token = make_token("admin", expiry)
        h = self._make_handler(f"/?auth_token={token}")
        h.do_GET()
        h.send_response.assert_called_once_with(401)

    @patch("auth_validator.urllib.request.urlopen")
    def test_handler_network_error_returns_401(self, mock_urlopen):
        mock_urlopen.side_effect = Exception("timeout")
        h = self._make_handler(self._valid_uri("admin"))
        h.do_GET()
        h.send_response.assert_called_once_with(401)

    @patch("auth_validator.urllib.request.urlopen")
    def test_handler_multi_admin_jayanth1(self, mock_urlopen):
        """Any WP admin (e.g. jayanth1) should pass."""
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": true, "user": "jayanth1"}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        h = self._make_handler(self._valid_uri("jayanth1"))
        h.do_GET()
        h.send_response.assert_called_once_with(204)

    @patch("auth_validator.urllib.request.urlopen")
    def test_handler_multi_admin_avg19(self, mock_urlopen):
        """Any WP admin (e.g. avg19) should pass."""
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": true, "user": "avg19"}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        h = self._make_handler(self._valid_uri("avg19"))
        h.do_GET()
        h.send_response.assert_called_once_with(204)


if __name__ == "__main__":
    unittest.main()
