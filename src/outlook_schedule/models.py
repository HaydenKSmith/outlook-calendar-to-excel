"""Shared data structures for calendar events and schedule rows."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from typing import Any


@dataclass(frozen=True)
class RawEvent:
    """One calendar event before the subject convention is applied."""

    uid: str
    subject: str
    start: datetime
    end: datetime
    location: str = ""
    description: str = ""
    all_day: bool = False


@dataclass(frozen=True)
class ParseResult:
    """Outcome of matching a subject against the configured convention."""

    parsed: bool
    values: dict[str, Any]
    note: str = ""


@dataclass
class ScheduleRow:
    """One spreadsheet row: original event plus parsed subject fields."""

    uid: str
    subject: str
    start: datetime
    end: datetime
    location: str
    description: str
    all_day: bool
    fields: dict[str, Any] = field(default_factory=dict)
    parsed: bool = False
    parse_note: str = ""


@dataclass(frozen=True)
class RefreshResult:
    """Summary returned after a refresh or dry-run."""

    entry_count: int
    exception_count: int
    written: bool
    output_path: str
    source: str
