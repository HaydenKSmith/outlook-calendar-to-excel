#!/usr/bin/env python3
"""Generate TEST Outlook calendar exports for the export-file fallback.

The files mimic a classic Outlook CSV export and a standard ICS export for a
small production and maintenance team. A few subjects deliberately break the
``Line | Job code | Quantity | Job type`` convention so the Exceptions sheet
has something to flag.
"""

from __future__ import annotations

import argparse
import csv
from pathlib import Path

# Each tuple is: subject, start date, start time, end date, end time, all day,
# description, location. Times use Outlook's 12-hour CSV spelling.
TEST_EVENTS = [
    (
        "L1 | JOB-104 | 500 | Full run",
        "01/15/2027",
        "08:00:00 AM",
        "01/15/2027",
        "04:00:00 PM",
        False,
        "First shift run",
        "Line 1",
    ),
    (
        "L2 | JOB-210 | 120 | Changeover",
        "01/16/2027",
        "08:00:00 AM",
        "01/16/2027",
        "12:00:00 PM",
        False,
        "Tooling change",
        "Line 2",
    ),
    (
        "MAINT | WO-88 | 1 | Preventive",
        "01/18/2027",
        "01:00:00 PM",
        "01/18/2027",
        "03:00:00 PM",
        False,
        "Monthly inspection",
        "Bay A",
    ),
    (
        "Line 3 setup",
        "01/19/2027",
        "09:00:00 AM",
        "01/19/2027",
        "11:00:00 AM",
        False,
        "Subject was typed without the usual fields",
        "Line 3",
    ),
    (
        "L1 | JOB-301 | lots | Full run",
        "01/20/2027",
        "08:00:00 AM",
        "01/20/2027",
        "04:00:00 PM",
        False,
        "Quantity is not numeric",
        "Line 1",
    ),
    (
        "L2 |  | 40 | Inspection",
        "01/21/2027",
        "10:00:00 AM",
        "01/21/2027",
        "11:00:00 AM",
        False,
        "Missing job code",
        "Line 2",
    ),
    (
        "Plant | Shutdown | 0 | All areas",
        "01/22/2027",
        "12:00:00 AM",
        "01/23/2027",
        "12:00:00 AM",
        True,
        "Planned shutdown",
        "Plant",
    ),
]

CSV_HEADERS = [
    "Subject",
    "Start Date",
    "Start Time",
    "End Date",
    "End Time",
    "All day event",
    "Reminder on/off",
    "Reminder Date",
    "Reminder Time",
    "Meeting Organizer",
    "Required Attendees",
    "Optional Attendees",
    "Meeting Resources",
    "Billing Information",
    "Categories",
    "Description",
    "Location",
    "Mileage",
    "Priority",
    "Private",
    "Sensitivity",
    "Show time as",
]


def write_csv(path: Path) -> None:
    """Write a CSV that uses the same headers as Outlook's export wizard."""
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, quoting=csv.QUOTE_ALL)
        writer.writerow(CSV_HEADERS)
        for subject, start_date, start_time, end_date, end_time, all_day, description, location in TEST_EVENTS:
            writer.writerow(
                [
                    subject,
                    start_date,
                    start_time,
                    end_date,
                    end_time,
                    "True" if all_day else "False",
                    "False",
                    "",
                    "",
                    "",
                    "",
                    "",
                    "",
                    "",
                    "Production" if "MAINT" not in subject and "Shutdown" not in subject else "Maintenance",
                    description,
                    location,
                    "",
                    "Normal",
                    "False",
                    "Normal",
                    "Free" if all_day else "Busy",
                ]
            )


def write_ics(path: Path) -> None:
    """Write a minimal ICS calendar with the same TEST events."""
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//TEST//Production Calendar//EN",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
    ]
    for index, (subject, start_date, start_time, end_date, end_time, all_day, description, location) in enumerate(
        TEST_EVENTS, start=1
    ):
        uid = f"test-{index}@example.com"
        lines.append("BEGIN:VEVENT")
        lines.append(f"UID:{uid}")
        lines.append("DTSTAMP:20270101T000000Z")
        if all_day:
            lines.append(f"DTSTART;VALUE=DATE:{_ics_date(start_date)}")
            lines.append(f"DTEND;VALUE=DATE:{_ics_date(end_date)}")
        else:
            lines.append(f"DTSTART:{_ics_stamp(start_date, start_time)}")
            lines.append(f"DTEND:{_ics_stamp(end_date, end_time)}")
        lines.append(f"SUMMARY:{_escape(subject)}")
        lines.append(f"LOCATION:{_escape(location)}")
        lines.append(f"DESCRIPTION:{_escape(description)}")
        lines.append("END:VEVENT")
    lines.append("END:VCALENDAR")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _ics_date(us_date: str) -> str:
    month, day, year = us_date.split("/")
    return f"{year}{month}{day}"


def _ics_stamp(us_date: str, clock: str) -> str:
    from datetime import datetime

    parsed = datetime.strptime(f"{us_date} {clock}", "%m/%d/%Y %I:%M:%S %p")
    return parsed.strftime("%Y%m%dT%H%M%SZ")


def _escape(value: str) -> str:
    return value.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def main() -> None:
    parser = argparse.ArgumentParser(description="Write TEST Outlook CSV and ICS calendar exports.")
    parser.add_argument(
        "--output-dir",
        default=str(Path(__file__).resolve().parent / "exports"),
        help="Folder that will receive production_calendar.csv and production_calendar.ics.",
    )
    args = parser.parse_args()
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    csv_path = output_dir / "production_calendar.csv"
    ics_path = output_dir / "production_calendar.ics"
    write_csv(csv_path)
    write_ics(ics_path)
    print(f"Wrote {csv_path}")
    print(f"Wrote {ics_path}")


if __name__ == "__main__":
    main()
