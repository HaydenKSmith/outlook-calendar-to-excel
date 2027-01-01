"""Turn calendar events into a parsed, flagged Excel schedule."""

from __future__ import annotations

from datetime import date
from pathlib import Path

from outlook_schedule.config import AppConfig, load_config
from outlook_schedule.excel import write_schedule
from outlook_schedule.export_source import read_export
from outlook_schedule.graph import GraphCalendarClient, acquire_token
from outlook_schedule.models import RawEvent, RefreshResult, ScheduleRow
from outlook_schedule.subject import SubjectConvention, parse_subject
from outlook_schedule.timeutil import overlaps_range


def events_to_rows(events: list[RawEvent], convention: SubjectConvention) -> list[ScheduleRow]:
    """Apply the subject convention and keep every event, including failures."""
    rows: list[ScheduleRow] = []
    for event in events:
        parsed = parse_subject(event.subject, convention)
        rows.append(
            ScheduleRow(
                uid=event.uid,
                subject=event.subject,
                start=event.start,
                end=event.end,
                location=event.location,
                description=event.description,
                all_day=event.all_day,
                fields=parsed.values,
                parsed=parsed.parsed,
                parse_note=parsed.note,
            )
        )
    return rows


def filter_events(events: list[RawEvent], start: date, end: date) -> list[RawEvent]:
    """Keep events that overlap the inclusive date range."""
    return [event for event in events if overlaps_range(event.start, event.end, start, end)]


def refresh_from_export(
    export_path: str | Path,
    output_path: str | Path,
    start: date,
    end: date,
    dry_run: bool = False,
    convention: SubjectConvention | None = None,
    display_timezone: str = "UTC",
) -> RefreshResult:
    """Read a CSV or ICS export and write (or preview) the workbook."""
    convention = convention or SubjectConvention()
    events = filter_events(read_export(export_path), start, end)
    return _finish(events, output_path, dry_run, convention, display_timezone, source=str(export_path))


def refresh_from_graph(
    config: AppConfig,
    start: date,
    end: date,
    dry_run: bool = False,
    output_path: str | Path | None = None,
    client: GraphCalendarClient | None = None,
) -> RefreshResult:
    """Read the shared calendar through Graph and write (or preview) the workbook."""
    if client is None:
        token = acquire_token(config)
        client = GraphCalendarClient(
            token_provider=lambda: token,
            calendar_owner=config.calendar_owner,
            calendar_name=config.calendar_name,
        )
    events = filter_events(client.list_events(start, end), start, end)
    destination = Path(output_path) if output_path else config.output_path
    return _finish(
        events,
        destination,
        dry_run,
        config.convention,
        config.display_timezone,
        source="graph",
    )


def _finish(
    events: list[RawEvent],
    output_path: str | Path,
    dry_run: bool,
    convention: SubjectConvention,
    display_timezone: str,
    source: str,
) -> RefreshResult:
    rows = events_to_rows(events, convention)
    exceptions = [row for row in rows if not row.parsed]
    destination = Path(output_path)
    if not dry_run:
        write_schedule(destination, rows, convention.fields, display_timezone=display_timezone)
    return RefreshResult(
        entry_count=len(rows),
        exception_count=len(exceptions),
        written=not dry_run,
        output_path=str(destination),
        source=source,
    )


def default_config() -> AppConfig:
    """Load configuration using the usual .env lookup."""
    return load_config()
