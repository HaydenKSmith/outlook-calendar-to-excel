"""Tests for the refresh pipeline: parse, flag, write, dry-run."""

from datetime import date
from pathlib import Path

from openpyxl import load_workbook

from outlook_schedule.refresh import refresh_from_export


def test_export_refresh_writes_parsed_rows_and_exceptions(fixtures_dir: Path, tmp_path: Path):
    output = tmp_path / "schedule.xlsx"
    result = refresh_from_export(
        export_path=fixtures_dir / "production_calendar.csv",
        output_path=output,
        start=date(2027, 1, 1),
        end=date(2027, 1, 31),
        dry_run=False,
    )
    assert result.written is True
    assert result.entry_count >= 4
    assert result.exception_count >= 2

    workbook = load_workbook(output)
    subjects = [workbook["Entries"].cell(row=i, column=8).value for i in range(2, workbook["Entries"].max_row + 1)]
    assert "Line 3 setup" in subjects
    exception_subjects = [
        workbook["Exceptions"].cell(row=i, column=3).value
        for i in range(2, workbook["Exceptions"].max_row + 1)
    ]
    assert "Line 3 setup" in exception_subjects
    assert "L1 | JOB-301 | lots | Full run" in exception_subjects


def test_dry_run_does_not_write_file(fixtures_dir: Path, tmp_path: Path):
    output = tmp_path / "schedule.xlsx"
    result = refresh_from_export(
        export_path=fixtures_dir / "production_calendar.ics",
        output_path=output,
        start=date(2027, 1, 1),
        end=date(2027, 1, 31),
        dry_run=True,
    )
    assert result.written is False
    assert result.entry_count > 0
    assert not output.exists()


def test_date_range_filters_events(fixtures_dir: Path, tmp_path: Path):
    output = tmp_path / "schedule.xlsx"
    result = refresh_from_export(
        export_path=fixtures_dir / "production_calendar.csv",
        output_path=output,
        start=date(2027, 1, 15),
        end=date(2027, 1, 15),
        dry_run=False,
    )
    workbook = load_workbook(output)
    assert result.entry_count == workbook["Entries"].max_row - 1
    for row in range(2, workbook["Entries"].max_row + 1):
        assert str(workbook["Entries"].cell(row=row, column=1).value).startswith("2027-01-15")


def test_refresh_is_idempotent(fixtures_dir: Path, tmp_path: Path):
    output = tmp_path / "schedule.xlsx"
    kwargs = dict(
        export_path=fixtures_dir / "production_calendar.csv",
        output_path=output,
        start=date(2027, 1, 1),
        end=date(2027, 1, 31),
        dry_run=False,
    )
    refresh_from_export(**kwargs)
    first = load_workbook(output)
    first_values = [[cell.value for cell in row] for row in first["Entries"].iter_rows()]
    refresh_from_export(**kwargs)
    second = load_workbook(output)
    second_values = [[cell.value for cell in row] for row in second["Entries"].iter_rows()]
    assert first_values == second_values
