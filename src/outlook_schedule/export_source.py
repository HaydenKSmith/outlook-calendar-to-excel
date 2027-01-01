"""Locate a CSV or ICS export dropped in the configured folder."""

from __future__ import annotations

from pathlib import Path


def find_export_file(folder: str | Path) -> Path:
    """Return the export file to read from ``folder``.

    CSV is preferred when both formats are present, because Outlook's classic
    export wizard writes CSV by default. The newest file of the chosen type
    wins so a fresh drop replaces an older one without renaming.
    """
    directory = Path(folder)
    if not directory.is_dir():
        raise FileNotFoundError(f"Export folder not found: {directory}")

    csv_files = sorted(directory.glob("*.csv"), key=lambda path: path.stat().st_mtime, reverse=True)
    if csv_files:
        return csv_files[0]
    ics_files = sorted(directory.glob("*.ics"), key=lambda path: path.stat().st_mtime, reverse=True)
    if ics_files:
        return ics_files[0]
    raise FileNotFoundError(
        f"No .csv or .ics export found in {directory}. "
        "Export the Outlook calendar and drop the file in that folder."
    )


def read_export(path: str | Path) -> list:
    """Dispatch to the CSV or ICS reader based on the file suffix."""
    from outlook_schedule.csv_export import read_csv_export
    from outlook_schedule.ics_export import read_ics_export

    export_path = Path(path)
    suffix = export_path.suffix.lower()
    if suffix == ".csv":
        return read_csv_export(export_path)
    if suffix == ".ics":
        return read_ics_export(export_path)
    raise ValueError(f"Unsupported export type {suffix!r}; use .csv or .ics.")
