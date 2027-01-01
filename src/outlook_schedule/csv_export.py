"""Read Outlook's standard comma-separated calendar export."""

from __future__ import annotations

import csv
from pathlib import Path

from outlook_schedule.models import RawEvent
from outlook_schedule.timeutil import combine_local, parse_date, parse_time


def read_csv_export(path: str | Path) -> list[RawEvent]:
    """Parse an Outlook CSV export into raw events.

    Column names are matched case-insensitively so minor header differences
    between Outlook versions still load. Rows with a blank subject are kept
    only when a start date is present; the subject parser later flags them.
    """
    csv_path = Path(path)
    if not csv_path.is_file():
        raise FileNotFoundError(f"CSV export not found: {csv_path}")

    events: list[RawEvent] = []
    with csv_path.open(newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        if not reader.fieldnames:
            raise ValueError(f"CSV export has no header row: {csv_path}")
        headers = {_normalise(name): name for name in reader.fieldnames if name}

        for index, row in enumerate(reader, start=2):
            subject = _cell(row, headers, "subject")
            start_date = _cell(row, headers, "start date")
            if not start_date:
                continue
            start_time = _cell(row, headers, "start time")
            end_date = _cell(row, headers, "end date") or start_date
            end_time = _cell(row, headers, "end time")
            all_day = _truthy(_cell(row, headers, "all day event"))
            start = combine_local(parse_date(start_date), parse_time(start_time if not all_day else ""))
            end = combine_local(parse_date(end_date), parse_time(end_time if not all_day else ""))
            events.append(
                RawEvent(
                    uid=f"csv-{index}",
                    subject=subject,
                    start=start,
                    end=end,
                    location=_cell(row, headers, "location"),
                    description=_cell(row, headers, "description"),
                    all_day=all_day,
                )
            )
    return events


def _normalise(name: str) -> str:
    return " ".join(name.strip().lower().split())


def _cell(row: dict, headers: dict[str, str], key: str) -> str:
    source = headers.get(key)
    if not source:
        return ""
    value = row.get(source)
    return "" if value is None else str(value).strip()


def _truthy(value: str) -> bool:
    return value.strip().lower() in {"true", "yes", "1", "y"}
