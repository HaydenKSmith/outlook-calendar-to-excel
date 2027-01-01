"""Tests for Microsoft Graph calendar reads with mocked HTTP."""

from datetime import date, datetime, timezone

import pytest
import responses

from outlook_schedule.graph import GraphCalendarClient, GraphError


CALENDARS_URL = "https://graph.microsoft.com/v1.0/users/planner@example.com/calendars"
VIEW_URL = (
    "https://graph.microsoft.com/v1.0/users/planner@example.com/"
    "calendars/cal-prod/calendarView"
)


def _client() -> GraphCalendarClient:
    return GraphCalendarClient(
        token_provider=lambda: "test-token",
        calendar_owner="planner@example.com",
        calendar_name="Production Schedule",
    )


@responses.activate
def test_reads_named_calendar_view():
    responses.add(
        responses.GET,
        CALENDARS_URL,
        json={
            "value": [
                {"id": "cal-other", "name": "Birthdays"},
                {"id": "cal-prod", "name": "Production Schedule"},
            ]
        },
        status=200,
    )
    responses.add(
        responses.GET,
        VIEW_URL,
        json={
            "value": [
                {
                    "id": "AAMk-1",
                    "subject": "L1 | JOB-104 | 500 | Full run",
                    "isAllDay": False,
                    "isCancelled": False,
                    "location": {"displayName": "Line 1"},
                    "bodyPreview": "First shift",
                    "start": {"dateTime": "2027-01-15T08:00:00.0000000", "timeZone": "UTC"},
                    "end": {"dateTime": "2027-01-15T16:00:00.0000000", "timeZone": "UTC"},
                }
            ]
        },
        status=200,
    )

    events = _client().list_events(date(2027, 1, 1), date(2027, 1, 31))
    assert len(events) == 1
    assert events[0].subject == "L1 | JOB-104 | 500 | Full run"
    assert events[0].start == datetime(2027, 1, 15, 8, 0, tzinfo=timezone.utc)
    assert events[0].location == "Line 1"

    view_request = responses.calls[1].request
    assert "startDateTime=" in view_request.url
    assert "endDateTime=" in view_request.url
    assert view_request.headers["Authorization"] == "Bearer test-token"


@responses.activate
def test_follows_odata_next_link():
    responses.add(
        responses.GET,
        CALENDARS_URL,
        json={"value": [{"id": "cal-prod", "name": "Production Schedule"}]},
        status=200,
    )
    next_link = "https://graph.microsoft.com/v1.0/next-page"
    responses.add(
        responses.GET,
        VIEW_URL,
        json={
            "value": [
                {
                    "id": "1",
                    "subject": "L1 | JOB-104 | 500 | Full run",
                    "isAllDay": False,
                    "location": {"displayName": "Line 1"},
                    "start": {"dateTime": "2027-01-15T08:00:00.0000000", "timeZone": "UTC"},
                    "end": {"dateTime": "2027-01-15T16:00:00.0000000", "timeZone": "UTC"},
                }
            ],
            "@odata.nextLink": next_link,
        },
        status=200,
    )
    responses.add(
        responses.GET,
        next_link,
        json={
            "value": [
                {
                    "id": "2",
                    "subject": "L2 | JOB-210 | 120 | Changeover",
                    "isAllDay": False,
                    "location": {"displayName": "Line 2"},
                    "start": {"dateTime": "2027-01-16T08:00:00.0000000", "timeZone": "UTC"},
                    "end": {"dateTime": "2027-01-16T12:00:00.0000000", "timeZone": "UTC"},
                }
            ]
        },
        status=200,
    )

    events = _client().list_events(date(2027, 1, 1), date(2027, 1, 31))
    assert [event.uid for event in events] == ["1", "2"]


@responses.activate
def test_skips_cancelled_events():
    responses.add(
        responses.GET,
        CALENDARS_URL,
        json={"value": [{"id": "cal-prod", "name": "Production Schedule"}]},
        status=200,
    )
    responses.add(
        responses.GET,
        VIEW_URL,
        json={
            "value": [
                {
                    "id": "gone",
                    "subject": "L1 | JOB-104 | 500 | Full run",
                    "isCancelled": True,
                    "isAllDay": False,
                    "location": {"displayName": "Line 1"},
                    "start": {"dateTime": "2027-01-15T08:00:00.0000000", "timeZone": "UTC"},
                    "end": {"dateTime": "2027-01-15T16:00:00.0000000", "timeZone": "UTC"},
                }
            ]
        },
        status=200,
    )
    events = _client().list_events(date(2027, 1, 1), date(2027, 1, 31))
    assert events == []


@responses.activate
def test_missing_calendar_name_raises():
    responses.add(
        responses.GET,
        CALENDARS_URL,
        json={"value": [{"id": "cal-other", "name": "Birthdays"}]},
        status=200,
    )
    with pytest.raises(GraphError, match="Production Schedule"):
        _client().list_events(date(2027, 1, 1), date(2027, 1, 31))


@responses.activate
def test_http_error_raises_graph_error():
    responses.add(responses.GET, CALENDARS_URL, json={"error": {"message": "denied"}}, status=403)
    with pytest.raises(GraphError, match="403"):
        _client().list_events(date(2027, 1, 1), date(2027, 1, 31))
