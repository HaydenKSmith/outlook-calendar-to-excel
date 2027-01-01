"""Parse calendar subjects that follow a configurable field convention."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from outlook_schedule.models import ParseResult


@dataclass(frozen=True)
class SubjectConvention:
    """How a subject line is split into planning columns.

    The default production convention is::

        L1 | JOB-104 | 500 | Full run

    which maps to line, job_code, quantity, and job_type.
    """

    delimiter: str = " | "
    fields: tuple[str, ...] = ("line", "job_code", "quantity", "job_type")


def parse_subject(subject: str, convention: SubjectConvention) -> ParseResult:
    """Split ``subject`` into named fields.

    Entries that do not match are still returned, with ``parsed=False`` and a
    note explaining why. Callers should keep those rows rather than drop them.
    """
    empty_values = {name: (None if name == "quantity" else "") for name in convention.fields}
    text = (subject or "").strip()
    if not text:
        return ParseResult(False, empty_values, "Subject is empty.")

    parts = [part.strip() for part in text.split(convention.delimiter)]
    expected = len(convention.fields)
    if len(parts) != expected:
        return ParseResult(
            False,
            empty_values,
            f"Subject does not match convention: expected {expected} fields, found {len(parts)}.",
        )

    values: dict[str, Any] = {}
    problems: list[str] = []
    for name, raw in zip(convention.fields, parts):
        if not raw:
            problems.append(f"Field '{name}' is empty.")
            values[name] = None if name == "quantity" else ""
            continue
        if name == "quantity":
            try:
                values[name] = int(raw)
            except ValueError:
                problems.append(f"Field 'quantity' is not a whole number: {raw!r}.")
                values[name] = None
            continue
        values[name] = raw

    if problems:
        return ParseResult(False, values, " ".join(problems))
    return ParseResult(True, values, "")
