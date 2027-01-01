"""Tests for the command-line interface."""

from pathlib import Path

from outlook_schedule.cli import main


def test_refresh_export_cli(fixtures_dir: Path, tmp_path: Path, capsys):
    output = tmp_path / "schedule.xlsx"
    code = main(
        [
            "refresh",
            "--source",
            "export",
            "--export-file",
            str(fixtures_dir / "production_calendar.csv"),
            "--from",
            "2027-01-01",
            "--to",
            "2027-01-31",
            "--output",
            str(output),
        ]
    )
    assert code == 0
    assert output.exists()
    captured = capsys.readouterr()
    assert "Entries" in captured.out or "entries" in captured.out.lower()


def test_dry_run_cli(fixtures_dir: Path, tmp_path: Path, capsys):
    output = tmp_path / "schedule.xlsx"
    code = main(
        [
            "refresh",
            "--source",
            "export",
            "--export-file",
            str(fixtures_dir / "production_calendar.ics"),
            "--from",
            "2027-01-01",
            "--to",
            "2027-01-31",
            "--output",
            str(output),
            "--dry-run",
        ]
    )
    assert code == 0
    assert not output.exists()
    captured = capsys.readouterr()
    assert "dry-run" in captured.out.lower() or "dry run" in captured.out.lower()


def test_missing_export_returns_error(tmp_path: Path, capsys):
    code = main(
        [
            "refresh",
            "--source",
            "export",
            "--export-file",
            str(tmp_path / "missing.csv"),
            "--from",
            "2027-01-01",
            "--to",
            "2027-01-31",
            "--output",
            str(tmp_path / "out.xlsx"),
        ]
    )
    assert code != 0
