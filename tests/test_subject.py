"""Tests for the configurable calendar subject convention."""

from outlook_schedule.subject import SubjectConvention, parse_subject


def test_parses_standard_production_subject(convention):
    result = parse_subject("L1 | JOB-104 | 500 | Full run", convention)
    assert result.parsed is True
    assert result.values["line"] == "L1"
    assert result.values["job_code"] == "JOB-104"
    assert result.values["quantity"] == 500
    assert result.values["job_type"] == "Full run"
    assert result.note == ""


def test_strips_whitespace_around_fields(convention):
    result = parse_subject("  L2  |  JOB-210  |  120  |  Changeover  ", convention)
    assert result.parsed is True
    assert result.values["line"] == "L2"
    assert result.values["job_type"] == "Changeover"


def test_flags_subject_with_wrong_field_count(convention):
    result = parse_subject("Line 3 setup", convention)
    assert result.parsed is False
    assert "expected 4 fields" in result.note.lower()
    assert result.values["line"] == ""


def test_flags_non_numeric_quantity(convention):
    result = parse_subject("L1 | JOB-301 | lots | Full run", convention)
    assert result.parsed is False
    assert "quantity" in result.note.lower()


def test_flags_empty_required_field(convention):
    result = parse_subject("L2 |  | 40 | Inspection", convention)
    assert result.parsed is False
    assert "job_code" in result.note


def test_flags_blank_subject(convention):
    result = parse_subject("   ", convention)
    assert result.parsed is False
    assert "empty" in result.note.lower()


def test_custom_delimiter_and_fields():
    convention = SubjectConvention(delimiter=" / ", fields=("area", "code"))
    result = parse_subject("Bay A / WO-12", convention)
    assert result.parsed is True
    assert result.values == {"area": "Bay A", "code": "WO-12"}
