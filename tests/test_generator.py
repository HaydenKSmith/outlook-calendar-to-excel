"""Tests for the TEST calendar export generator."""

from pathlib import Path

from outlook_schedule.csv_export import read_csv_export
from outlook_schedule.ics_export import read_ics_export


def test_generator_writes_csv_and_ics_with_malformed_rows(tmp_path: Path):
    import runpy
    import sys

    script = Path(__file__).resolve().parents[1] / "sample_data" / "generate_exports.py"
    output_dir = tmp_path / "exports"
    sys.argv = ["generate_exports.py", "--output-dir", str(output_dir)]
    runpy.run_path(str(script), run_name="__main__")

    csv_events = read_csv_export(output_dir / "production_calendar.csv")
    ics_events = read_ics_export(output_dir / "production_calendar.ics")
    csv_subjects = {event.subject for event in csv_events}
    ics_subjects = {event.subject for event in ics_events}
    assert "L1 | JOB-104 | 500 | Full run" in csv_subjects
    assert "Line 3 setup" in csv_subjects
    assert "L1 | JOB-301 | lots | Full run" in ics_subjects
    assert csv_subjects == ics_subjects
