"""Load runtime configuration from environment variables and an optional .env file."""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path

from dotenv import load_dotenv

from outlook_schedule.subject import SubjectConvention


@dataclass(frozen=True)
class AppConfig:
    """All settings the CLI and refresh pipeline need."""

    tenant_id: str
    client_id: str
    client_secret: str
    auth_mode: str
    calendar_owner: str
    calendar_name: str
    export_dir: Path
    output_path: Path
    convention: SubjectConvention
    display_timezone: str


def load_config(env_file: str | Path | None = ".env") -> AppConfig:
    """Read configuration from the process environment.

    ``env_file`` is loaded first when the path exists. Pass ``None`` to skip
    dotenv loading, which keeps tests isolated from a developer's local file.
    """
    if env_file:
        load_dotenv(env_file, override=False)

    fields = tuple(
        part.strip()
        for part in os.getenv("SUBJECT_FIELDS", "line,job_code,quantity,job_type").split(",")
        if part.strip()
    )
    delimiter = os.getenv("SUBJECT_DELIMITER", " | ")
    auth_mode = os.getenv("GRAPH_AUTH_MODE", "device_code").strip() or "device_code"

    return AppConfig(
        tenant_id=os.getenv("AZURE_TENANT_ID", "").strip(),
        client_id=os.getenv("AZURE_CLIENT_ID", "").strip(),
        client_secret=os.getenv("AZURE_CLIENT_SECRET", "").strip(),
        auth_mode=auth_mode,
        calendar_owner=os.getenv("CALENDAR_OWNER", "").strip(),
        calendar_name=os.getenv("CALENDAR_NAME", "").strip(),
        export_dir=Path(os.getenv("EXPORT_DIR", "sample_data/exports")),
        output_path=Path(os.getenv("OUTPUT_PATH", "output/production_schedule.xlsx")),
        convention=SubjectConvention(delimiter=delimiter, fields=fields),
        display_timezone=os.getenv("DISPLAY_TIMEZONE", "UTC").strip() or "UTC",
    )
