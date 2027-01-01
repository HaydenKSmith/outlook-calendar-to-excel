"""Tests for ICS calendar export parsing."""

from datetime import datetime, timezone
from pathlib import Path

from outlook_schedule.ics_export import read_ics_export


def test_reads_vevents_from_ics(fixtures_dir: Path):
    events = read_ics_export(fixtures_dir / "production_calendar.ics")
    subjects = [event.subject for event in events]
    assert "L1 | JOB-104 | 500 | Full run" in subjects
    assert "L1 | JOB-301 | lots | Full run" in subjects


def test_parses_ics_start_and_end(fixtures_dir: Path):
    events = read_ics_export(fixtures_dir / "production_calendar.ics")
    first = next(event for event in events if event.subject.startswith("L1 | JOB-104"))
    assert first.start == datetime(2027, 1, 15, 8, 0, tzinfo=timezone.utc)
    assert first.end == datetime(2027, 1, 15, 16, 0, tzinfo=timezone.utc)


def test_keeps_malformed_ics_subjects(fixtures_dir: Path):
    events = read_ics_export(fixtures_dir / "production_calendar.ics")
    assert any(event.subject == "Line 3 setup" for event in events)


def test_all_day_ics_event(fixtures_dir: Path):
    events = read_ics_export(fixtures_dir / "production_calendar.ics")
    shutdown = next(event for event in events if "Shutdown" in event.subject)
    assert shutdown.all_day is True
