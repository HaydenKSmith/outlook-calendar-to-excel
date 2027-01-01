"""Read iCalendar (.ics) files exported from Outlook."""

from __future__ import annotations

from datetime import date, datetime, time, timezone
from pathlib import Path

from icalendar import Calendar

from outlook_schedule.models import RawEvent
from outlook_schedule.timeutil import ensure_aware


def read_ics_export(path: str | Path) -> list[RawEvent]:
    """Parse VEVENT components from an ICS export.

    Recurring series are returned as the master event only. Expanding RRULE
    instances is listed as a known limitation; Graph ``calendarView`` already
    expands recurrences on the API route.
    """
    ics_path = Path(path)
    if not ics_path.is_file():
        raise FileNotFoundError(f"ICS export not found: {ics_path}")

    calendar = Calendar.from_ical(ics_path.read_bytes())
    events: list[RawEvent] = []
    for index, component in enumerate(calendar.walk("VEVENT"), start=1):
        start_raw = component.decoded("dtstart")
        end_raw = component.decoded("dtend") if component.get("dtend") else start_raw
        all_day = isinstance(start_raw, date) and not isinstance(start_raw, datetime)
        start = _as_datetime(start_raw)
        end = _as_datetime(end_raw)
        uid = str(component.get("uid") or f"ics-{index}")
        events.append(
            RawEvent(
                uid=uid,
                subject=str(component.get("summary") or "").strip(),
                start=start,
                end=end,
                location=str(component.get("location") or "").strip(),
                description=str(component.get("description") or "").strip(),
                all_day=all_day,
            )
        )
    return events


def _as_datetime(value: date | datetime) -> datetime:
    if isinstance(value, datetime):
        return ensure_aware(value).astimezone(timezone.utc)
    return datetime.combine(value, time.min, tzinfo=timezone.utc)
