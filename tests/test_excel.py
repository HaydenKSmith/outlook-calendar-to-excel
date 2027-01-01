"""Tests for Excel workbook writing and idempotent refresh."""

from datetime import datetime, timezone
from pathlib import Path

from openpyxl import load_workbook

from outlook_schedule.excel import write_schedule
from outlook_schedule.models import ScheduleRow


def _row(**overrides) -> ScheduleRow:
    data = dict(
        uid="evt-1",
        subject="L1 | JOB-104 | 500 | Full run",
        start=datetime(2027, 1, 15, 8, 0, tzinfo=timezone.utc),
        end=datetime(2027, 1, 15, 16, 0, tzinfo=timezone.utc),
        location="Line 1",
        description="",
        all_day=False,
        fields={"line": "L1", "job_code": "JOB-104", "quantity": 500, "job_type": "Full run"},
        parsed=True,
        parse_note="",
    )
    data.update(overrides)
    return ScheduleRow(**data)


def test_writes_entries_and_exceptions_sheets(tmp_path: Path):
    path = tmp_path / "schedule.xlsx"
    rows = [
        _row(),
        _row(
            uid="evt-bad",
            subject="Line 3 setup",
            fields={"line": "", "job_code": "", "quantity": None, "job_type": ""},
            parsed=False,
            parse_note="Subject does not match convention: expected 4 fields, found 1.",
        ),
    ]
    write_schedule(path, rows, field_names=("line", "job_code", "quantity", "job_type"))

    workbook = load_workbook(path)
    assert workbook.sheetnames == ["Entries", "Exceptions"]
    entries = workbook["Entries"]
    assert entries["A1"].value == "Date"
    assert entries.max_row == 3  # header + 2 rows, including the unparsed entry
    exceptions = workbook["Exceptions"]
    assert exceptions.max_row == 2
    assert exceptions["C2"].value == "Line 3 setup"


def test_rerun_replaces_previous_rows(tmp_path: Path):
    path = tmp_path / "schedule.xlsx"
    write_schedule(path, [_row(), _row(uid="evt-2", subject="L2 | JOB-210 | 120 | Changeover")], field_names=("line", "job_code", "quantity", "job_type"))
    write_schedule(path, [_row()], field_names=("line", "job_code", "quantity", "job_type"))

    workbook = load_workbook(path)
    assert workbook["Entries"].max_row == 2
    assert workbook["Entries"]["H2"].value == "L1 | JOB-104 | 500 | Full run"


def test_creates_parent_directory(tmp_path: Path):
    path = tmp_path / "nested" / "out" / "schedule.xlsx"
    write_schedule(path, [_row()], field_names=("line", "job_code", "quantity", "job_type"))
    assert path.exists()
