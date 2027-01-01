"""Write the planning workbook: an Entries table plus an Exceptions sheet."""

from __future__ import annotations

from pathlib import Path
from typing import Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

from outlook_schedule.models import ScheduleRow
from outlook_schedule.timeutil import to_display

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
EXCEPTION_FILL = PatternFill("solid", fgColor="FCE4D6")


def write_schedule(
    path: str | Path,
    rows: Sequence[ScheduleRow],
    field_names: Sequence[str],
    display_timezone: str = "UTC",
) -> None:
    """Replace ``path`` with a fresh workbook built from ``rows``.

    The file is written in full on every run, so repeating a refresh with the
    same input produces the same sheets rather than appending duplicate rows.
    """
    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    entries = workbook.active
    entries.title = "Entries"
    exceptions = workbook.create_sheet("Exceptions")

    entry_headers = _entry_headers(field_names)
    exception_headers = ["Event id", "Start", "Subject", "Reason"]
    _write_header(entries, entry_headers)
    _write_header(exceptions, exception_headers)

    ordered = sorted(rows, key=lambda row: (row.start, row.subject, row.uid))
    exception_count = 0
    for row in ordered:
        display_start = to_display(row.start, display_timezone)
        display_end = to_display(row.end, display_timezone)
        values = [
            display_start.date().isoformat(),
            display_start.strftime("%H:%M") if not row.all_day else "",
            display_end.strftime("%H:%M") if not row.all_day else "",
        ]
        for name in field_names:
            values.append(row.fields.get(name, ""))
        values.extend(
            [
                row.subject,
                row.location,
                "Yes" if row.all_day else "No",
                "Yes" if row.parsed else "No",
                row.parse_note or "",
                row.uid,
            ]
        )
        entries.append(values)
        if not row.parsed:
            exception_count += 1
            exceptions.append(
                [
                    row.uid,
                    display_start.strftime("%Y-%m-%d %H:%M"),
                    row.subject,
                    row.parse_note,
                ]
            )
            for cell in exceptions[exceptions.max_row]:
                cell.fill = EXCEPTION_FILL

    _finalise_sheet(entries, entry_headers, table_name="EntriesTable")
    _finalise_sheet(exceptions, exception_headers, table_name="ExceptionsTable")
    if exception_count == 0:
        exceptions.append(["", "", "", "No exceptions in this refresh."])

    workbook.save(output)


def _entry_headers(field_names: Sequence[str]) -> list[str]:
    pretty = {
        "line": "Line",
        "job_code": "Job code",
        "quantity": "Quantity",
        "job_type": "Job type",
    }
    field_headers = [pretty.get(name, name.replace("_", " ").title()) for name in field_names]
    return ["Date", "Start", "End", *field_headers, "Subject", "Location", "All day", "Parsed", "Parse note", "Event id"]


def _write_header(sheet: Worksheet, headers: Sequence[str]) -> None:
    sheet.append(list(headers))
    for cell in sheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(vertical="center")


def _finalise_sheet(sheet: Worksheet, headers: Sequence[str], table_name: str) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = None
    last_row = max(sheet.max_row, 1)
    last_col = get_column_letter(len(headers))
    # Excel tables need at least a header row; include a blank data row when empty
    # so the table stays valid after a refresh that finds no events.
    if last_row == 1:
        sheet.append([""] * len(headers))
        last_row = 2
    table = Table(displayName=table_name, ref=f"A1:{last_col}{last_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)
    for index, header in enumerate(headers, start=1):
        width = max(len(str(header)) + 2, 12)
        for row in sheet.iter_rows(min_row=2, min_col=index, max_col=index):
            value = row[0].value
            if value is not None:
                width = max(width, min(len(str(value)) + 2, 48))
        sheet.column_dimensions[get_column_letter(index)].width = width
