"""Date and time helpers shared by the CSV, ICS, and Graph readers."""

from __future__ import annotations

from datetime import date, datetime, time, timedelta, timezone
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError


DATE_FORMATS = (
    "%m/%d/%Y",
    "%m/%d/%y",
    "%Y-%m-%d",
    "%d/%m/%Y",
    "%Y/%m/%d",
)

TIME_FORMATS = (
    "%I:%M:%S %p",
    "%I:%M %p",
    "%H:%M:%S",
    "%H:%M",
)


def parse_date(value: str) -> date:
    """Parse a calendar date from common Outlook and ISO spellings."""
    text = (value or "").strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Unrecognised date: {value!r}")


def parse_time(value: str) -> time:
    """Parse a clock time from 12-hour or 24-hour Outlook spellings."""
    text = (value or "").strip()
    if not text:
        return time(0, 0)
    for fmt in TIME_FORMATS:
        try:
            return datetime.strptime(text, fmt).time()
        except ValueError:
            continue
    raise ValueError(f"Unrecognised time: {value!r}")


def combine_local(day: date, clock: time, tz: timezone | ZoneInfo = timezone.utc) -> datetime:
    """Combine a date and time into a timezone-aware datetime."""
    return datetime.combine(day, clock, tzinfo=tz)


def ensure_aware(value: datetime, tz: timezone | ZoneInfo = timezone.utc) -> datetime:
    """Attach ``tz`` when ``value`` is naive; otherwise convert to ``tz``."""
    if value.tzinfo is None:
        return value.replace(tzinfo=tz)
    return value.astimezone(tz)


def parse_graph_datetime(payload: dict) -> datetime:
    """Parse a Graph ``dateTimeTimeZone`` object into an aware datetime."""
    raw = (payload or {}).get("dateTime") or ""
    zone_name = (payload or {}).get("timeZone") or "UTC"
    # Graph often returns seven fractional digits; fromisoformat accepts up to six.
    cleaned = raw.replace("Z", "")
    if "." in cleaned:
        head, frac = cleaned.split(".", 1)
        frac = "".join(ch for ch in frac if ch.isdigit())[:6]
        cleaned = f"{head}.{frac}" if frac else head
    parsed = datetime.fromisoformat(cleaned)
    tz = _zone(zone_name)
    return ensure_aware(parsed, tz).astimezone(timezone.utc)


def range_bounds(start: date, end: date) -> tuple[datetime, datetime]:
    """Return inclusive-start, exclusive-end UTC bounds for a date range."""
    start_dt = datetime.combine(start, time.min, tzinfo=timezone.utc)
    end_dt = datetime.combine(end + timedelta(days=1), time.min, tzinfo=timezone.utc)
    return start_dt, end_dt


def overlaps_range(event_start: datetime, event_end: datetime, start: date, end: date) -> bool:
    """True when the event intersects the inclusive calendar date range."""
    window_start, window_end = range_bounds(start, end)
    aware_start = ensure_aware(event_start)
    aware_end = ensure_aware(event_end)
    return aware_start < window_end and aware_end > window_start


def to_display(value: datetime, zone_name: str) -> datetime:
    """Convert an aware datetime into the configured display time zone."""
    return ensure_aware(value).astimezone(_zone(zone_name))


def _zone(name: str) -> timezone | ZoneInfo:
    if not name or name.upper() == "UTC":
        return timezone.utc
    # Graph still emits Windows zone names such as "Pacific Standard Time".
    windows_to_iana = {
        "Pacific Standard Time": "America/Los_Angeles",
        "Mountain Standard Time": "America/Denver",
        "Central Standard Time": "America/Chicago",
        "Eastern Standard Time": "America/New_York",
        "GMT Standard Time": "Europe/London",
        "W. Europe Standard Time": "Europe/Berlin",
        "UTC": "UTC",
    }
    iana = windows_to_iana.get(name, name)
    try:
        return ZoneInfo(iana)
    except ZoneInfoNotFoundError:
        return timezone.utc
