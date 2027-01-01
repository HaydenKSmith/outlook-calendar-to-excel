"""Tests for environment-based configuration."""

from pathlib import Path

from outlook_schedule.config import load_config


def test_loads_values_from_environment(monkeypatch, tmp_path: Path):
    monkeypatch.setenv("AZURE_TENANT_ID", "tenant-1")
    monkeypatch.setenv("AZURE_CLIENT_ID", "client-1")
    monkeypatch.setenv("CALENDAR_OWNER", "planner@example.com")
    monkeypatch.setenv("CALENDAR_NAME", "Production Schedule")
    monkeypatch.setenv("EXPORT_DIR", str(tmp_path / "exports"))
    monkeypatch.setenv("OUTPUT_PATH", str(tmp_path / "out.xlsx"))
    monkeypatch.setenv("SUBJECT_DELIMITER", " | ")
    monkeypatch.setenv("SUBJECT_FIELDS", "line,job_code,quantity,job_type")
    monkeypatch.setenv("GRAPH_AUTH_MODE", "device_code")

    config = load_config(env_file=None)
    assert config.tenant_id == "tenant-1"
    assert config.client_id == "client-1"
    assert config.calendar_owner == "planner@example.com"
    assert config.calendar_name == "Production Schedule"
    assert config.convention.fields == ("line", "job_code", "quantity", "job_type")
    assert config.auth_mode == "device_code"


def test_defaults_when_optional_vars_missing(monkeypatch):
    for key in [
        "AZURE_TENANT_ID",
        "AZURE_CLIENT_ID",
        "AZURE_CLIENT_SECRET",
        "CALENDAR_OWNER",
        "CALENDAR_NAME",
        "EXPORT_DIR",
        "OUTPUT_PATH",
        "SUBJECT_DELIMITER",
        "SUBJECT_FIELDS",
        "GRAPH_AUTH_MODE",
        "DISPLAY_TIMEZONE",
    ]:
        monkeypatch.delenv(key, raising=False)

    config = load_config(env_file=None)
    assert config.export_dir == Path("sample_data/exports")
    assert config.output_path == Path("output/production_schedule.xlsx")
    assert config.convention.delimiter == " | "
