"""Shared fixtures for calendar-to-Excel tests."""

from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path

import pytest

from outlook_schedule.models import RawEvent
from outlook_schedule.subject import SubjectConvention


FIXTURES = Path(__file__).parent / "fixtures"


@pytest.fixture
def convention() -> SubjectConvention:
    return SubjectConvention(
        delimiter=" | ",
        fields=("line", "job_code", "quantity", "job_type"),
    )


@pytest.fixture
def fixtures_dir() -> Path:
    return FIXTURES


def make_event(
    subject: str,
    *,
    uid: str = "evt-1",
    start: datetime | None = None,
    end: datetime | None = None,
    location: str = "Line 1",
    description: str = "",
    all_day: bool = False,
) -> RawEvent:
    start = start or datetime(2027, 1, 15, 8, 0, tzinfo=timezone.utc)
    end = end or datetime(2027, 1, 15, 16, 0, tzinfo=timezone.utc)
    return RawEvent(
        uid=uid,
        subject=subject,
        start=start,
        end=end,
        location=location,
        description=description,
        all_day=all_day,
    )
