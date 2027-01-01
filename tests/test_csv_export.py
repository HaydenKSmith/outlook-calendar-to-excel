"""Tests for Outlook CSV calendar export parsing."""

from datetime import datetime, timezone
from pathlib import Path

from outlook_schedule.csv_export import read_csv_export


def test_reads_outlook_csv_headers_and_rows(fixtures_dir: Path):
    events = read_csv_export(fixtures_dir / "production_calendar.csv")
    subjects = [event.subject for event in events]
    assert "L1 | JOB-104 | 500 | Full run" in subjects
    assert "Line 3 setup" in subjects


def test_parses_us_outlook_date_and_time(fixtures_dir: Path):
    events = read_csv_export(fixtures_dir / "production_calendar.csv")
    first = next(event for event in events if event.subject.startswith("L1 | JOB-104"))
    assert first.start == datetime(2027, 1, 15, 8, 0, tzinfo=timezone.utc)
    assert first.end == datetime(2027, 1, 15, 16, 0, tzinfo=timezone.utc)
    assert first.location == "Line 1"
    assert first.all_day is False


def test_reads_all_day_flag(fixtures_dir: Path):
    events = read_csv_export(fixtures_dir / "production_calendar.csv")
    shutdown = next(event for event in events if "Shutdown" in event.subject)
    assert shutdown.all_day is True


def test_keeps_malformed_subject_rows(fixtures_dir: Path):
    events = read_csv_export(fixtures_dir / "production_calendar.csv")
    malformed = [event for event in events if event.subject == "Line 3 setup"]
    assert len(malformed) == 1


def test_missing_file_raises(tmp_path: Path):
    missing = tmp_path / "nope.csv"
    try:
        read_csv_export(missing)
    except FileNotFoundError:
        return
    raise AssertionError("expected FileNotFoundError")
