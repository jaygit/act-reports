"""
Thin Python client for the Act! CRM Web API (act.web.api).

This mirrors the auth/query logic already used by the act-crm-mcp Node
server (see act-crm-mcp_1/src/actClient.ts) so standalone report scripts can
talk to Act! directly, without going through Claude or the MCP server.

Auth flow: GET {baseUrl}/authorize with HTTP Basic credentials (plus an
optional Act-Database-Name header for on-prem multi-database servers) to get
back a bearer token; that token is sent as `Authorization: Bearer <token>` on
every subsequent request. Tokens are cached in memory and refreshed
automatically on expiry or a 401.
"""

from __future__ import annotations

import base64
import json
import time
from dataclasses import dataclass
from typing import Any, Iterable, Optional

import requests


class ActApiError(Exception):
    def __init__(self, message: str, status: int, body: Any):
        super().__init__(message)
        self.status = status
        self.body = body


@dataclass
class _AuthState:
    token: str
    expires_at: float  # epoch seconds


class ActClient:
    def __init__(
        self,
        base_url: str,
        username: str,
        password: str,
        database_name: Optional[str] = None,
        api_key: Optional[str] = None,
        request_timeout: float = 30.0,
    ):
        if not base_url:
            raise ValueError("ACT_BASE_URL is required")
        if not username:
            raise ValueError("ACT_USERNAME is required")
        if not password:
            raise ValueError("ACT_PASSWORD is required")

        self.base_url = base_url.rstrip("/")
        self.username = username
        self.password = password
        self.database_name = database_name or None
        self.api_key = api_key or None
        self.request_timeout = request_timeout

        self._auth: Optional[_AuthState] = None
        self._session = requests.Session()

    # -- auth -----------------------------------------------------------

    def _authenticate(self) -> _AuthState:
        headers = {}
        if self.database_name:
            headers["Act-Database-Name"] = self.database_name
        if self.api_key:
            headers["Api-Key"] = self.api_key
            headers["Act-Api-Key"] = self.api_key

        res = self._session.get(
            f"{self.base_url}/authorize",
            auth=(self.username, self.password),
            headers=headers,
            timeout=self.request_timeout,
        )
        text = res.text
        if not res.ok:
            raise ActApiError(
                f"Act! authentication failed (HTTP {res.status_code})", res.status_code, text
            )

        # The token comes back either as a raw JWT string, or as JSON with a
        # token/apiKey/access_token property, depending on Act! version.
        token = text.strip()
        try:
            parsed = json.loads(text)
            if isinstance(parsed, str):
                token = parsed
            elif isinstance(parsed, dict):
                token = (
                    parsed.get("token")
                    or parsed.get("apiKey")
                    or parsed.get("access_token")
                    or parsed.get("accessToken")
                    or token
                )
        except (json.JSONDecodeError, ValueError):
            pass
        token = token.strip('"')

        if not token:
            raise ActApiError("Act! authentication returned an empty token", res.status_code, text)

        # Act! JWTs are typically valid for a while; re-authenticate well
        # before any plausible expiry rather than parsing the JWT ourselves.
        state = _AuthState(token=token, expires_at=time.time() + 20 * 60)
        self._auth = state
        return state

    def _get_token(self, force_refresh: bool = False) -> str:
        if not force_refresh and self._auth and self._auth.expires_at > time.time():
            return self._auth.token
        return self._authenticate().token

    # -- requests ---------------------------------------------------------

    def _request(
        self,
        method: str,
        path: str,
        query: Optional[dict] = None,
        body: Optional[Any] = None,
        _retrying: bool = False,
    ) -> Any:
        token = self._get_token()
        headers = {
            "Authorization": f"Bearer {token}",
            "Accept": "application/json",
        }
        if self.api_key:
            headers["Api-Key"] = self.api_key
            headers["Act-Api-Key"] = self.api_key

        res = self._session.request(
            method,
            f"{self.base_url}{path}",
            headers=headers,
            params=query,
            json=body,
            timeout=self.request_timeout,
        )

        if res.status_code == 401 and not _retrying:
            # Token likely expired server-side; force a fresh one and retry once.
            self._get_token(force_refresh=True)
            return self._request(method, path, query=query, body=body, _retrying=True)

        if res.status_code == 204:
            return None

        raw = res.text
        parsed: Any = raw
        if raw:
            try:
                parsed = json.loads(raw)
            except (json.JSONDecodeError, ValueError):
                pass  # leave as raw text (e.g. plain-text error messages)

        if not res.ok:
            raise ActApiError(
                f"Act! API request failed (HTTP {res.status_code}) for {method} {path}",
                res.status_code,
                parsed,
            )

        return parsed

    @staticmethod
    def _build_query(
        top: Optional[int] = None,
        skip: Optional[int] = None,
        filter: Optional[str] = None,
        orderby: Optional[str] = None,
        select: Optional[str] = None,
        search: Optional[str] = None,
    ) -> dict:
        q = {}
        if top is not None:
            q["$top"] = top
        if skip is not None:
            q["$skip"] = skip
        if filter:
            q["$filter"] = filter
        if orderby:
            q["$orderby"] = orderby
        if select:
            q["$select"] = select
        if search:
            q["search"] = search
        return q

    # -- public API ---------------------------------------------------------

    def list(
        self,
        entity: str,
        top: Optional[int] = None,
        skip: Optional[int] = None,
        filter: Optional[str] = None,
        orderby: Optional[str] = None,
        select: Optional[str] = None,
        search: Optional[str] = None,
    ) -> list:
        query = self._build_query(top, skip, filter, orderby, select, search)
        result = self._request("GET", f"/api/{entity}", query=query)
        return result if isinstance(result, list) else (result or [])

    def list_all(
        self,
        entity: str,
        filter: Optional[str] = None,
        orderby: Optional[str] = None,
        select: Optional[str] = None,
        search: Optional[str] = None,
        page_size: int = 200,
    ) -> Iterable[dict]:
        """Pages through $skip until a short page comes back. The Act! API's
        server-side default page size is small (documented as ~50), so any
        non-trivial pull needs this rather than a single `list()` call."""
        skip = 0
        while True:
            page = self.list(
                entity,
                top=page_size,
                skip=skip,
                filter=filter,
                orderby=orderby,
                select=select,
                search=search,
            )
            if not page:
                break
            for record in page:
                yield record
            if len(page) < page_size:
                break
            skip += page_size

    def get(self, entity: str, record_id: str) -> dict:
        return self._request("GET", f"/api/{entity}/{record_id}")
