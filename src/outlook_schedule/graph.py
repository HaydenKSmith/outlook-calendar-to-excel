"""Microsoft Graph client for reading a shared or delegated calendar view."""

from __future__ import annotations

from datetime import date, datetime, timezone
from typing import Callable
from urllib.parse import urlencode

import msal
import requests

from outlook_schedule.config import AppConfig
from outlook_schedule.models import RawEvent
from outlook_schedule.timeutil import parse_graph_datetime, range_bounds

GRAPH_ROOT = "https://graph.microsoft.com/v1.0"
DELEGATED_SCOPES = ["Calendars.Read", "Calendars.Read.Shared"]
APP_SCOPES = ["https://graph.microsoft.com/.default"]


class GraphError(RuntimeError):
    """Raised when Graph authentication or a calendar request fails."""


class GraphCalendarClient:
    """Read events from one Outlook calendar through Microsoft Graph.

    ``token_provider`` is injected so tests can supply a fake bearer token
    without contacting Microsoft identity endpoints.
    """

    def __init__(
        self,
        token_provider: Callable[[], str],
        calendar_owner: str = "",
        calendar_name: str = "",
        session: requests.Session | None = None,
    ) -> None:
        self._token_provider = token_provider
        self.calendar_owner = calendar_owner.strip()
        self.calendar_name = calendar_name.strip()
        self._session = session or requests.Session()

    def list_events(self, start: date, end: date) -> list[RawEvent]:
        """Return calendarView instances between ``start`` and ``end`` inclusive."""
        calendar_id = self._resolve_calendar_id()
        start_dt, end_dt = range_bounds(start, end)
        params = {
            "startDateTime": start_dt.isoformat().replace("+00:00", "Z"),
            "endDateTime": end_dt.isoformat().replace("+00:00", "Z"),
            "$orderby": "start/dateTime",
            "$top": "50",
        }
        url = f"{self._calendar_root(calendar_id)}/calendarView?{urlencode(params)}"
        events: list[RawEvent] = []
        while url:
            payload = self._get(url)
            for item in payload.get("value", []):
                if item.get("isCancelled"):
                    continue
                events.append(_event_from_graph(item))
            url = payload.get("@odata.nextLink")
        return events

    def _resolve_calendar_id(self) -> str | None:
        """Find the named calendar, or ``None`` to use the default calendar."""
        if not self.calendar_name:
            return None
        url = f"{self._user_root()}/calendars?$select=id,name"
        matches: list[str] = []
        while url:
            payload = self._get(url)
            for item in payload.get("value", []):
                if (item.get("name") or "").strip() == self.calendar_name:
                    matches.append(item["id"])
            url = payload.get("@odata.nextLink")
        if not matches:
            owner = self.calendar_owner or "the signed-in user"
            raise GraphError(
                f"Calendar named {self.calendar_name!r} was not found for {owner}. "
                "Confirm the calendar is shared with this account and the name matches exactly."
            )
        return matches[0]

    def _user_root(self) -> str:
        if self.calendar_owner:
            return f"{GRAPH_ROOT}/users/{self.calendar_owner}"
        return f"{GRAPH_ROOT}/me"

    def _calendar_root(self, calendar_id: str | None) -> str:
        if calendar_id:
            return f"{self._user_root()}/calendars/{calendar_id}"
        return f"{self._user_root()}/calendar"

    def _get(self, url: str) -> dict:
        token = self._token_provider()
        response = self._session.get(
            url,
            headers={
                "Authorization": f"Bearer {token}",
                "Prefer": 'outlook.timezone="UTC"',
            },
            timeout=30,
        )
        if response.status_code >= 400:
            raise GraphError(
                f"Microsoft Graph request failed with HTTP {response.status_code}: {response.text}"
            )
        return response.json()


def acquire_token(config: AppConfig, cache_path: str = ".msal_token_cache.json") -> str:
    """Obtain a Graph access token using device-code or client-credentials auth."""
    if not config.tenant_id or not config.client_id:
        raise GraphError(
            "AZURE_TENANT_ID and AZURE_CLIENT_ID must be set for --source graph. "
            "Copy .env.example to .env and fill in the app registration values."
        )

    authority = f"https://login.microsoftonline.com/{config.tenant_id}"
    if config.auth_mode == "client_credentials":
        if not config.client_secret:
            raise GraphError("AZURE_CLIENT_SECRET is required for client_credentials auth.")
        app = msal.ConfidentialClientApplication(
            config.client_id,
            authority=authority,
            client_credential=config.client_secret,
        )
        result = app.acquire_token_for_client(scopes=APP_SCOPES)
    elif config.auth_mode == "device_code":
        cache = msal.SerializableTokenCache()
        try:
            with open(cache_path, encoding="utf-8") as handle:
                cache.deserialize(handle.read())
        except FileNotFoundError:
            pass
        app = msal.PublicClientApplication(
            config.client_id,
            authority=authority,
            token_cache=cache,
        )
        accounts = app.get_accounts()
        result = None
        if accounts:
            result = app.acquire_token_silent(DELEGATED_SCOPES, account=accounts[0])
        if not result:
            flow = app.initiate_device_flow(scopes=DELEGATED_SCOPES)
            if "user_code" not in flow:
                raise GraphError(f"Could not start device-code flow: {flow}")
            print(flow["message"])
            result = app.acquire_token_by_device_flow(flow)
        if cache.has_state_changed:
            with open(cache_path, "w", encoding="utf-8") as handle:
                handle.write(cache.serialize())
    else:
        raise GraphError(
            f"Unknown GRAPH_AUTH_MODE {config.auth_mode!r}. Use device_code or client_credentials."
        )

    if not result or "access_token" not in result:
        detail = (result or {}).get("error_description") or (result or {}).get("error") or result
        raise GraphError(f"Could not acquire a Microsoft Graph token: {detail}")
    return result["access_token"]


def _event_from_graph(item: dict) -> RawEvent:
    location = item.get("location") or {}
    start = parse_graph_datetime(item.get("start") or {})
    end = parse_graph_datetime(item.get("end") or {})
    return RawEvent(
        uid=str(item.get("id") or ""),
        subject=str(item.get("subject") or "").strip(),
        start=start,
        end=end,
        location=str(location.get("displayName") or "").strip(),
        description=str(item.get("bodyPreview") or "").strip(),
        all_day=bool(item.get("isAllDay")),
    )
