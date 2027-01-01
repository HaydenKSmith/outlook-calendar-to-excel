"""Tests for locating CSV or ICS files in the export folder."""

from pathlib import Path

from outlook_schedule.export_source import find_export_file


def test_prefers_csv_when_both_exist(tmp_path: Path):
    (tmp_path / "calendar.ics").write_text("BEGIN:VCALENDAR\nEND:VCALENDAR\n", encoding="utf-8")
    (tmp_path / "calendar.csv").write_text("Subject,Start Date\n", encoding="utf-8")
    found = find_export_file(tmp_path)
    assert found.suffix.lower() == ".csv"


def test_falls_back_to_ics(tmp_path: Path):
    (tmp_path / "calendar.ics").write_text("BEGIN:VCALENDAR\nEND:VCALENDAR\n", encoding="utf-8")
    found = find_export_file(tmp_path)
    assert found.suffix.lower() == ".ics"


def test_empty_folder_raises(tmp_path: Path):
    try:
        find_export_file(tmp_path)
    except FileNotFoundError as exc:
        assert "csv" in str(exc).lower() or "ics" in str(exc).lower()
        return
    raise AssertionError("expected FileNotFoundError")
