"""
Uploads a file to OneDrive via Microsoft Graph, using MSAL's device-code flow.

First run: prints a URL + one-time code. Visit the URL in any browser, sign in
with your Microsoft account, and enter the code - that's the "consent" step.
After that, an access/refresh token is cached to disk (MSAL_TOKEN_CACHE_PATH)
and reused silently on every later run, so this prompt only happens once (or
again later if the refresh token itself expires/is revoked).

Requires an Azure App Registration (see README.md for the one-time setup) -
its Application (client) ID goes in .env as ONEDRIVE_CLIENT_ID.
"""

from __future__ import annotations

import os
import sys
import urllib.parse
from pathlib import Path
from typing import Optional

import msal
import requests

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
DEFAULT_SCOPES = ["Files.ReadWrite"]


class OneDriveUploadError(Exception):
    pass


def _get_access_token(
    client_id: str,
    tenant_id: str,
    cache_path: Path,
    scopes: Optional[list] = None,
) -> str:
    scopes = scopes or DEFAULT_SCOPES

    cache = msal.SerializableTokenCache()
    if cache_path.exists():
        cache.deserialize(cache_path.read_text())

    app = msal.PublicClientApplication(
        client_id,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
        token_cache=cache,
    )

    result = None
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(scopes, account=accounts[0])

    if not result:
        flow = app.initiate_device_flow(scopes=scopes)
        if "user_code" not in flow:
            raise OneDriveUploadError(f"Could not start sign-in: {flow.get('error_description', flow)}")
        print(flow["message"], file=sys.stderr)  # "To sign in, visit ... and enter code ..."
        result = app.acquire_token_by_device_flow(flow)  # blocks until completed or it times out

    if cache.has_state_changed:
        cache_path.parent.mkdir(parents=True, exist_ok=True)
        cache_path.write_text(cache.serialize())

    if not result or "access_token" not in result:
        error = (result or {}).get("error_description", "no token returned")
        raise OneDriveUploadError(f"Microsoft sign-in failed: {error}")

    return result["access_token"]


def upload_to_onedrive(
    local_path: Path,
    remote_filename: str,
    folder_path: str,
    client_id: str,
    tenant_id: str = "common",
    cache_path: Optional[Path] = None,
) -> dict:
    """Uploads local_path to {folder_path}/{remote_filename} in the signed-in
    user's OneDrive (Microsoft Graph /me/drive), overwriting any existing
    file of the same name. Returns the Graph driveItem JSON (includes
    'webUrl', a direct link to the file). Simple PUT upload - fine for files
    under ~4MB, which any version of this report comfortably is."""

    cache_path = cache_path or (Path(__file__).resolve().parent / ".msal_token_cache.bin")
    token = _get_access_token(client_id, tenant_id, cache_path)

    folder_path = folder_path.strip("/")
    remote_path = f"{folder_path}/{remote_filename}" if folder_path else remote_filename
    encoded_path = urllib.parse.quote(remote_path)
    url = f"{GRAPH_BASE}/me/drive/root:/{encoded_path}:/content"

    print(folder_path)
    print(remote_path)
    print(remote_filename)
    content = local_path.read_bytes()
    if len(content) > 4 * 1024 * 1024:
        raise OneDriveUploadError(
            f"{local_path.name} is {len(content) / 1_048_576:.1f}MB - too large for this script's "
            "simple upload (4MB Graph limit); a resumable upload session would be needed."
        )

    res = requests.put(
        url,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/octet-stream",
        },
        data=content,
        timeout=60,
    )
    if not res.ok:
        raise OneDriveUploadError(f"OneDrive upload failed (HTTP {res.status_code}): {res.text}")

    return res.json()
