#!/usr/bin/env python3
"""Tests for auth_validator — server-to-server validation with Application
Password + auth_ref match.

Covers:
  - Valid auth_ref + matching user → allow (204)
  - auth_ref user mismatch → deny (401)
  - Missing auth_ref → deny (401)
  - Network error → deny (401, fail closed)
  - No credentials configured → deny (401)
  - Positive result cached ≤60s
"""

import os
import sys
import time
import unittest
from unittest.mock import patch, MagicMock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import auth_validator
from auth_validator import Handler, _extract_auth_ref, _validate_server_side


class TestExtractAuthRef(unittest.TestCase):
    """_extract_auth_ref parses auth_ref=wp-session:<user> from a URI."""

    def test_valid_auth_ref(self):
        uri = "/dashboard?auth_ref=wp-session:admin"
        self.assertEqual(_extract_auth_ref(uri), "admin")

    def test_auth_ref_with_other_params(self):
        uri = "/api/job?foo=bar&auth_ref=wp-session:jdoe&baz=qux"
        self.assertEqual(_extract_auth_ref(uri), "jdoe")

    def test_missing_auth_ref(self):
        self.assertIsNone(_extract_auth_ref("/dashboard"))

    def test_wrong_prefix(self):
        uri = "/?auth_ref=other:admin"
        self.assertIsNone(_extract_auth_ref(uri))

    def test_empty_uri(self):
        self.assertIsNone(_extract_auth_ref(""))

    def test_url_encoded(self):
        uri = "/?auth_ref=wp-session%3Aadmin%40example.com"
        self.assertEqual(_extract_auth_ref(uri), "admin@example.com")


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
        auth_validator._cache["admin"] = ("admin", time.monotonic() - 1)

        # Should hit network again
        self.assertTrue(_validate_server_side("admin"))
        self.assertEqual(mock_urlopen.call_count, 2)


class TestHandlerIntegration(unittest.TestCase):
    """End-to-end handler tests using a mock request."""

    def setUp(self):
        auth_validator._cache.clear()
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

    @patch("auth_validator.urllib.request.urlopen")
    def test_handler_valid_returns_204(self, mock_urlopen):
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": true, "user": "admin"}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        h = self._make_handler("/?auth_ref=wp-session:admin")
        h.do_GET()
        h.send_response.assert_called_once_with(204)

    @patch("auth_validator.urllib.request.urlopen")
    def test_handler_mismatch_returns_401(self, mock_urlopen):
        mock_resp = MagicMock()
        mock_resp.read.return_value = b'{"valid": true, "user": "other"}'
        mock_resp.__enter__ = MagicMock(return_value=mock_resp)
        mock_resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = mock_resp

        h = self._make_handler("/?auth_ref=wp-session:admin")
        h.do_GET()
        h.send_response.assert_called_once_with(401)

    def test_handler_no_auth_ref_returns_401(self):
        h = self._make_handler("/dashboard")
        h.do_GET()
        h.send_response.assert_called_once_with(401)

    @patch("auth_validator.urllib.request.urlopen")
    def test_handler_network_error_returns_401(self, mock_urlopen):
        mock_urlopen.side_effect = Exception("timeout")
        h = self._make_handler("/?auth_ref=wp-session:admin")
        h.do_GET()
        h.send_response.assert_called_once_with(401)


if __name__ == "__main__":
    unittest.main()
