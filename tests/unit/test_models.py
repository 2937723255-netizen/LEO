"""Tests for formatting rule models."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from document_formatter import __version__
from document_formatter.models import FormatTemplate, RuleMode


def test_package_and_default_template_import() -> None:
    """The package and complete default template should be importable."""
    template = FormatTemplate()

    assert __version__ == "0.1.0"
    assert template.text.character_scale_percent.value == 100.0
    assert template.paragraph.widow_control.value is True
    assert template.table.skip_all_table_formatting.value is False
    assert template.protection.protect_selected_pages_enabled.value is False
    assert template.protection.protected_page_ranges.value == ""
    assert template.name == "默认模板"
    assert template.table_tail.rows_to_check.value == 4
    assert template.protection.protect_header.value is True
    assert template.protection.protect_revisions.value is True


def test_rule_fields_support_modify_keep_and_auto() -> None:
    """Rule fields expose the three supported application modes."""
    template = FormatTemplate()

    template.text.bold.mode = RuleMode.KEEP
    template.heading.adjust_blank_lines_around_heading.mode = RuleMode.AUTO
    template.table.font.mode = RuleMode.MODIFY

    assert template.text.bold.mode is RuleMode.KEEP
    assert template.heading.adjust_blank_lines_around_heading.mode is RuleMode.AUTO
    assert template.table.font.mode is RuleMode.MODIFY


def test_missing_fields_use_conservative_defaults() -> None:
    """Missing optional sections should be filled from safe defaults."""
    template = FormatTemplate.model_validate({"name": "只填名称"})

    assert template.text.skip_blank_content.value is True
    assert template.table.preserve_merged_cells.value is True
    assert template.table_tail.write_skip_to_report.value is True
    assert template.protection.protect_page_breaks.value is True


@pytest.mark.parametrize("name", ["", "  ", "../bad", "bad/name", "bad:name", ".."])
def test_invalid_template_names_are_rejected(name: str) -> None:
    """Template names must not be blank or path-like."""
    with pytest.raises(ValidationError):
        FormatTemplate(name=name)


def test_unknown_fields_are_rejected() -> None:
    """Unexpected JSON fields should not be silently accepted."""
    with pytest.raises(ValidationError):
        FormatTemplate.model_validate({"name": "错误字段", "unexpected": True})


def test_wrong_field_type_is_rejected() -> None:
    """Strict validation should reject incorrect field value types."""
    with pytest.raises(ValidationError):
        FormatTemplate.model_validate(
            {
                "name": "错误类型",
                "text": {
                    "font_size_pt": {
                        "mode": "modify",
                        "value": "12",
                    }
                },
            }
        )
