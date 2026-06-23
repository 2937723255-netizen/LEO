"""Tests for Streamlit app helper functions."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

import pytest
from app import (
    PROJECT_ROOT,
    _apply_common_format_updates,
    _dedupe_paths,
    _font_label_from_name,
    _font_name_from_label,
    _font_size_label_from_pt,
    _font_size_pt_from_label,
    _friendly_error,
    _human_file_size,
    _parse_page_ranges,
    _resolve_user_folder,
    _save_uploaded_files,
    _zip_outputs,
)

from document_formatter.models import Alignment, FormatTemplate, RuleMode, VerticalAlignment
from document_formatter.report_generator import BatchSummaryReport, SingleFileReport


def test_human_file_size() -> None:
    assert _human_file_size(512) == "512 B"
    assert _human_file_size(2048) == "2.0 KB"


def test_font_size_label_mapping() -> None:
    assert _font_size_label_from_pt(14.0) == "四号"
    assert _font_size_label_from_pt(12.0) == "小四"
    assert _font_size_label_from_pt(10.5) == "五号"
    assert _font_size_label_from_pt(13.0) == "自定义 13 pt"
    assert _font_size_pt_from_label("四号") == 14.0
    assert _font_size_pt_from_label("小四") == 12.0
    assert _font_size_pt_from_label("自定义 13 pt") == 13.0


def test_font_label_mapping() -> None:
    options = ["宋体", "黑体"]

    assert _font_label_from_name("宋体", options) == "宋体"
    assert _font_label_from_name("自有字体", options) == "自定义：自有字体"
    assert _font_name_from_label("黑体") == "黑体"
    assert _font_name_from_label("自定义：自有字体") == "自有字体"


def test_parse_page_ranges() -> None:
    assert _parse_page_ranges("") == []
    assert _parse_page_ranges("1,3,5-7") == [1, 3, 5, 6, 7]
    assert _parse_page_ranges("3,1,3") == [1, 3]


@pytest.mark.parametrize("value", ["0", "2-1", "abc", "1,,2", "1-a"])
def test_parse_page_ranges_rejects_invalid_values(value: str) -> None:
    with pytest.raises(ValueError):
        _parse_page_ranges(value)


def test_friendly_error_messages() -> None:
    assert "DOCX" in _friendly_error("bad zip file")
    assert "不存在" in _friendly_error("file does not exist")


def test_resolve_user_folder_relative() -> None:
    assert _resolve_user_folder("output", PROJECT_ROOT / "output") == PROJECT_ROOT / "output"


def test_resolve_user_folder_allows_project_absolute_path() -> None:
    output = PROJECT_ROOT / "output" / "custom"

    assert _resolve_user_folder(output, PROJECT_ROOT / "output") == output


def test_resolve_user_folder_rejects_project_escape(tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="project directory"):
        _resolve_user_folder(tmp_path, PROJECT_ROOT / "output")


def test_save_uploaded_files_uses_unique_names(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    class Upload:
        def __init__(self, name: str, data: bytes) -> None:
            self.name = name
            self.size = len(data)
            self._data = data

        def getbuffer(self) -> bytes:
            return self._data

    monkeypatch.setattr("app.UPLOAD_DIR", tmp_path)
    monkeypatch.setattr("app._assert_project_child", lambda path: path.resolve(strict=False))

    saved = _save_uploaded_files([Upload("same.docx", b"one"), Upload("same.docx", b"two")])

    assert [path.name for path in saved] == ["same.docx", "same(1).docx"]
    assert saved[0].read_bytes() == b"one"
    assert saved[1].read_bytes() == b"two"


def test_save_uploaded_files_reuses_same_uploaded_content(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    class Upload:
        name = "same.docx"
        size = 3

        def getbuffer(self) -> bytes:
            return b"one"

    monkeypatch.setattr("app.UPLOAD_DIR", tmp_path)
    monkeypatch.setattr("app._assert_project_child", lambda path: path.resolve(strict=False))

    first = _save_uploaded_files([Upload()])
    second = _save_uploaded_files([Upload()])

    assert first == second
    assert [path.name for path in tmp_path.glob("*.docx")] == ["same.docx"]


def test_dedupe_paths_uses_resolved_case_insensitive_key(tmp_path: Path) -> None:
    path = tmp_path / "file.docx"

    assert _dedupe_paths([path, tmp_path / "." / "file.docx"]) == [path]


def test_save_uploaded_files_rejects_oversized_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    class Upload:
        name = "large.docx"
        size = 2

        def getbuffer(self) -> Any:
            return b"large"

    monkeypatch.setattr("app.UPLOAD_DIR", tmp_path)
    monkeypatch.setattr("app.MAX_UPLOAD_FILE_SIZE", 1)

    with pytest.raises(ValueError, match="safety size"):
        _save_uploaded_files([Upload()])


def test_apply_common_format_updates_changes_only_supported_fields() -> None:
    template = FormatTemplate(name="ui")
    protect_images_before = template.protection.protect_images

    _apply_common_format_updates(
        template,
        {
            "text.chinese_font": "仿宋",
            "text.english_font": "Arial",
            "text.font_size_pt": 11.0,
            "text.bold": True,
            "text.italic": True,
            "text.complex_font": "Arial Unicode MS",
            "text.character_scale_percent": 90.0,
            "text.character_spacing_type": "加宽",
            "paragraph.alignment": Alignment.CENTER,
            "paragraph.outline_level": "1级",
            "paragraph.widow_control": False,
            "paragraph.auto_space_chinese_number": False,
            "protection.protect_selected_pages_enabled": True,
            "protection.protected_page_ranges": "1,3,5-7",
            "protection.protected_pages_note": "封面和目录",
            "paragraph.first_line_indent_chars": 2.0,
            "paragraph.line_spacing": 1.5,
            "heading.enabled": True,
            "heading.font": "黑体",
            "heading.font_size_pt": 15.0,
            "heading.bold": True,
            "heading.alignment": Alignment.CENTER,
            "table.font": "宋体",
            "table.skip_all_table_formatting": True,
            "table.font_size_pt": 10.5,
            "table.horizontal_alignment": Alignment.CENTER,
            "table.vertical_alignment": VerticalAlignment.CENTER,
            "table_tail.enabled": True,
            "table_tail.rows_to_check": 4,
            "table_tail.skip_keywords": ["签字", "日期"],
        },
        sync_state=False,
    )

    assert template.text.chinese_font.value == "仿宋"
    assert template.text.chinese_font.mode is RuleMode.MODIFY
    assert template.text.english_font.value == "Arial"
    assert template.text.font_size_pt.value == 11.0
    assert template.text.bold.value is True
    assert template.text.italic.value is True
    assert template.text.complex_font.value == "Arial Unicode MS"
    assert template.text.character_scale_percent.value == 90.0
    assert template.text.character_spacing_type.value == "加宽"
    assert template.paragraph.alignment.value is Alignment.CENTER
    assert template.paragraph.outline_level.value == "1级"
    assert template.paragraph.widow_control.value is False
    assert template.paragraph.auto_space_chinese_number.value is False
    assert template.protection.protect_selected_pages_enabled.value is True
    assert template.protection.protected_page_ranges.value == "1,3,5-7"
    assert template.protection.protected_pages_note.value == "封面和目录"
    assert template.heading.font.value == "黑体"
    assert template.heading.font_size_pt.value == 15.0
    assert template.table.horizontal_alignment.value is Alignment.CENTER
    assert template.table.vertical_alignment.value is VerticalAlignment.CENTER
    assert template.table.skip_all_table_formatting.value is True
    assert template.table_tail.skip_keywords.value == ["签字", "日期"]
    assert template.protection.protect_images == protect_images_before


def test_zip_outputs(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    output = tmp_path / "result.docx"
    output.write_text("content", encoding="utf-8")
    monkeypatch.setattr("app.RUNTIME_DIR", tmp_path)
    item = SingleFileReport(
        original_file_name="source.docx",
        output_file_name="result.docx",
        start_time=datetime.now(),
        finish_time=datetime.now(),
        template_name="template",
        status="success",
        output_path=str(output),
    )
    report = BatchSummaryReport(
        batch_id="test",
        template_name="template",
        start_time=datetime.now(),
        finish_time=datetime.now(),
        files=[item],
    )

    zip_path = _zip_outputs(report)

    assert zip_path is not None
    assert zip_path.exists()


def test_ui_status_and_boolean_labels_are_chinese() -> None:
    from app import _zh_bool, _zh_status

    assert _zh_status("success") == "成功"
    assert _zh_status("failed") == "失败"
    assert _zh_bool(True) == "是"
    assert _zh_bool(False) == "否"
