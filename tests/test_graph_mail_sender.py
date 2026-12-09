#!/usr/bin/env python3
"""Tests for graph_mail_sender - the Microsoft Graph API email module.

Verifies the interface contract without making real Graph API calls:
  - check() raises GraphMailError when credentials are missing
  - send_many() returns correct result structure
  - send_one() raises on failure
  - No powershell/Outlook COM references in the email path
"""

import os
import sys
import unittest
from unittest.mock import patch, MagicMock

sys.path.insert(0, os.path.dirname(__file__))

import graph_mail_sender
from graph_mail_sender import GraphMailError


class TestGraphMailSenderInterface(unittest.TestCase):
    """Verify the interface matches what renewals_core.py expects."""

    def setUp(self):
        # Clear any env vars that might be set
        for var in ("MS_TENANT_ID", "MS_CLIENT_ID", "MS_CLIENT_SECRET", "MS_SENDER_EMAIL"):
            os.environ.pop(var, None)

    def test_check_raises_without_config(self):
        """check() must raise GraphMailError when credentials are missing."""
        with self.assertRaises(GraphMailError) as ctx:
            graph_mail_sender.check("test@example.com")
        self.assertIn("MS_TENANT_ID", str(ctx.exception))

    def test_send_many_empty_list(self):
        """send_many([]) returns empty list."""
        result = graph_mail_sender.send_many("test@example.com", [])
        self.assertEqual(result, [])

    def test_send_many_without_config_returns_errors(self):
        """send_many with items but no config returns error results, no crash."""
        items = [{"to": "a@b.com", "subject": "test", "html": "<p>hi</p>", "attachment": None}]
        result = graph_mail_sender.send_many("test@example.com", items)
        self.assertEqual(len(result), 1)
        self.assertFalse(result[0]["sent"])
        self.assertIn("MS_TENANT_ID", result[0]["error"])

    def test_send_one_raises_without_config(self):
        """send_one() must raise GraphMailError when credentials are missing."""
        with self.assertRaises(GraphMailError):
            graph_mail_sender.send_one("test@example.com", "to@b.com", "subject", "<p>hi</p>")

    def test_no_powershell_in_module(self):
        """The email module must not contain powershell or Outlook COM calls."""
        import inspect
        source = inspect.getsource(graph_mail_sender)
        # Remove docstring mentions (they explain what we replaced)
        lines = [
            line for line in source.split("\n")
            if not line.strip().startswith("#")
            and '"""' not in line
            and "Replaces" not in line
        ]
        code = "\n".join(lines)
        self.assertNotIn("powershell", code.lower())
        self.assertNotIn("ComObject", code)
        self.assertNotIn("subprocess", code)


class TestGraphMailSenderWithMockedAuth(unittest.TestCase):
    """Verify send_many/send_one call Graph API correctly when credentials are set."""

    def setUp(self):
        os.environ["MS_TENANT_ID"] = "test-tenant"
        os.environ["MS_CLIENT_ID"] = "test-client"
        os.environ["MS_CLIENT_SECRET"] = "test-secret"
        os.environ["MS_SENDER_EMAIL"] = "sender@example.com"

    def tearDown(self):
        for var in ("MS_TENANT_ID", "MS_CLIENT_ID", "MS_CLIENT_SECRET", "MS_SENDER_EMAIL"):
            os.environ.pop(var, None)

    @patch("graph_mail_sender._get_token", return_value="fake-token")
    @patch("graph_mail_sender.requests.post")
    def test_send_one_calls_graph(self, mock_post, mock_token):
        """send_one() posts to the correct Graph endpoint."""
        mock_resp = MagicMock()
        mock_resp.status_code = 202
        mock_post.return_value = mock_resp

        graph_mail_sender.send_one("sender@example.com", "to@example.com", "Hello", "<p>Body</p>")

        mock_post.assert_called_once()
        call_args = mock_post.call_args
        self.assertIn("/users/sender@example.com/sendMail", call_args[0][0])
        self.assertIn("Bearer fake-token", call_args[1]["headers"]["Authorization"])
        payload = call_args[1]["json"]
        self.assertEqual(payload["message"]["subject"], "Hello")
        self.assertEqual(payload["message"]["toRecipients"][0]["emailAddress"]["address"], "to@example.com")

    @patch("graph_mail_sender._get_token", return_value="fake-token")
    @patch("graph_mail_sender.requests.post")
    def test_send_many_with_attachment(self, mock_post, mock_token):
        """send_many() handles attachments via base64 encoding."""
        import tempfile
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as f:
            f.write(b"fake pdf content")
            tmp_path = f.name

        try:
            mock_resp = MagicMock()
            mock_resp.status_code = 202
            mock_post.return_value = mock_resp

            items = [{
                "to": "to@example.com",
                "subject": "Report",
                "html": "<p>See attached</p>",
                "attachment": tmp_path,
            }]
            result = graph_mail_sender.send_many("sender@example.com", items)

            self.assertTrue(result[0]["sent"])
            self.assertTrue(result[0]["confirmed"])
            payload = mock_post.call_args[1]["json"]
            self.assertIn("attachments", payload["message"])
            self.assertEqual(payload["message"]["attachments"][0]["name"], os.path.basename(tmp_path))
        finally:
            os.unlink(tmp_path)

    @patch("graph_mail_sender._get_token", return_value="fake-token")
    @patch("graph_mail_sender.requests.post")
    def test_send_many_graph_error(self, mock_post, mock_token):
        """send_many() captures Graph API errors per item."""
        mock_resp = MagicMock()
        mock_resp.status_code = 403
        mock_resp.text = "Forbidden"
        mock_post.return_value = mock_resp

        items = [{"to": "to@example.com", "subject": "Test", "html": "<p>hi</p>", "attachment": None}]
        result = graph_mail_sender.send_many("sender@example.com", items)

        self.assertFalse(result[0]["sent"])
        self.assertIn("Forbidden", result[0]["error"])


if __name__ == "__main__":
    unittest.main()
