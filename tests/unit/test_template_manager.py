"""Tests for JSON template persistence."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from document_formatter.exceptions import TemplateError
from document_formatter.models import FormatTemplate
from document_formatter.template_manager import TemplateManager


def test_save_and_load_template_round_trip(tmp_path: Path) -> None:
    """Templates should round-trip through UTF-8 JSON."""
    manager = TemplateManager(tmp_path)
    template = FormatTemplate(name="水利资料基础格式")

    saved_path = manager.save(template)
    loaded = manager.load(saved_path.name)

    assert saved_path.name == "水利资料基础格式.json"
    assert loaded == template


@pytest.mark.parametrize("filename", ["../escape.json", "nested/file.json", "C:/temp/file.json"])
def test_load_rejects_path_traversal(tmp_path: Path, filename: str) -> None:
    """Template loading must stay inside the configured template directory."""
    manager = TemplateManager(tmp_path)

    with pytest.raises(TemplateError):
        manager.load(filename)


def test_load_rejects_invalid_json(tmp_path: Path) -> None:
    """Invalid JSON should be reported as a template error."""
    manager = TemplateManager(tmp_path)
    (tmp_path / "bad.json").write_text("{bad", encoding="utf-8")

    with pytest.raises(TemplateError):
        manager.load("bad.json")


def test_load_rejects_invalid_template_schema(tmp_path: Path) -> None:
    """JSON with unexpected fields or bad types should fail validation."""
    manager = TemplateManager(tmp_path)
    (tmp_path / "bad-schema.json").write_text(
        json.dumps({"name": "坏模板", "unknown": True}, ensure_ascii=False),
        encoding="utf-8",
    )

    with pytest.raises(TemplateError):
        manager.load("bad-schema.json")


def test_template_with_missing_fields_loads_defaults(tmp_path: Path) -> None:
    """A minimal valid template file should load with default rule sections."""
    manager = TemplateManager(tmp_path)
    (tmp_path / "minimal.json").write_text(
        json.dumps({"name": "最小模板"}, ensure_ascii=False),
        encoding="utf-8",
    )

    template = manager.load("minimal.json")

    assert template.name == "最小模板"
    assert template.table_tail.rows_to_check.value == 4
    assert template.protection.protect_margins.value is True


def test_bundled_templates_are_valid() -> None:
    """Existing JSON templates should load through the public manager."""
    project_root = Path(__file__).parents[2]
    template_dir = project_root / "templates"
    manager = TemplateManager(template_dir)

    template_files = sorted(template_dir.glob("*.json"))

    assert template_files
    for template_file in template_files:
        template = manager.load(template_file.name)
        assert template.name


def test_delete_keeps_a_version_backup(tmp_path: Path) -> None:
    manager = TemplateManager(tmp_path)
    saved = manager.save(FormatTemplate(name="delete-me"))

    backup = manager.delete(saved.name)

    assert backup.exists()
    assert backup.parent.name == ".history"
    assert not saved.exists()
