"""Tests for Streamlit app helper functions."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pytest
from app import PROJECT_ROOT, _friendly_error, _human_file_size, _resolve_user_folder, _zip_outputs

from document_formatter.report_generator import BatchSummaryReport, SingleFileReport


def test_human_file_size() -> None:
    assert _human_file_size(512) == "512 B"
    assert _human_file_size(2048) == "2.0 KB"


def test_friendly_error_messages() -> None:
    assert "DOCX" in _friendly_error("bad zip file")
    assert "不存在" in _friendly_error("file does not exist")


def test_resolve_user_folder_relative() -> None:
    assert _resolve_user_folder("output", PROJECT_ROOT / "output") == PROJECT_ROOT / "output"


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
