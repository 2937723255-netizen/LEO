"""Integration tests for the full batch processing flow."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest
from docx import Document

from document_formatter.batch_processor import process_batch, retry_failed_files
from document_formatter.models import FormatTemplate
from document_formatter.scanner import DocumentScanResult


def _dirs(tmp_path: Path) -> tuple[Path, Path, Path]:
    backup_dir = tmp_path / "backup"
    output_dir = tmp_path / "output"
    reports_dir = tmp_path / "reports"
    return backup_dir, output_dir, reports_dir


def _docx(path: Path, text: str = "正文内容") -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    document = Document()
    document.add_paragraph(text)
    document.save(str(path))
    return path


def _bad_docx(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(b"bad zip")
    return path


def test_batch_all_success_generates_reports(tmp_path: Path) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    sources = [_docx(tmp_path / "a.docx"), _docx(tmp_path / "b.docx")]
    progress: list[str] = []

    report = process_batch(
        sources,
        FormatTemplate(name="批量模板"),
        backup_dir,
        output_dir,
        reports_dir,
        progress_callback=lambda item: progress.append(item.status),
    )

    assert report.success_count == 2
    assert report.failure_count == 0
    assert progress == ["success", "success"]
    assert Path(report.json_report_path).exists()
    assert Path(report.csv_report_path).exists()
    assert Path(report.markdown_report_path).exists()
    assert all(Path(item.output_path).exists() for item in report.files)
    assert len(list(backup_dir.glob("*.docx"))) == 2


def test_batch_partial_failure_continues(tmp_path: Path) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    good = _docx(tmp_path / "good.docx")
    bad = _bad_docx(tmp_path / "bad.docx")

    report = process_batch([bad, good], FormatTemplate(), backup_dir, output_dir, reports_dir)

    assert report.success_count == 1
    assert report.failure_count == 1
    assert [item.status for item in report.files] == ["failed", "success"]


def test_batch_all_failed(tmp_path: Path) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    sources = [_bad_docx(tmp_path / "a.docx"), tmp_path / "missing.docx"]

    report = process_batch(sources, FormatTemplate(), backup_dir, output_dir, reports_dir)

    assert report.success_count == 0
    assert report.failure_count == 2


def test_high_risk_document_is_scan_only(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    source = _docx(tmp_path / "commented.docx")
    scan = DocumentScanResult(
        file_name=source.name,
        file_size=source.stat().st_size,
        high_risk_for_processing=True,
        complex_object_types=["comments"],
    )
    monkeypatch.setattr("document_formatter.batch_processor.scan_document", lambda _path: scan)

    report = process_batch([source], FormatTemplate(), backup_dir, output_dir, reports_dir)

    assert report.skipped_count == 1
    assert report.files[0].status == "skipped"
    assert "scan-only" in report.files[0].failure_reason
    assert not backup_dir.exists() or not list(backup_dir.glob("*.docx"))
    assert not output_dir.exists() or not list(output_dir.glob("*.docx"))


def test_batch_duplicate_output_names_are_numbered(tmp_path: Path) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    first = _docx(tmp_path / "one" / "same.docx")
    second = _docx(tmp_path / "two" / "same.docx")

    report = process_batch([first, second], FormatTemplate(), backup_dir, output_dir, reports_dir)

    output_names = [Path(item.output_path).name for item in report.files]
    assert len(set(output_names)) == 2
    assert any("(1)" in name for name in output_names)


def test_batch_skips_word_temporary_file(tmp_path: Path) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    temp_file = _docx(tmp_path / "~$temp.docx")

    report = process_batch([temp_file], FormatTemplate(), backup_dir, output_dir, reports_dir)

    assert report.skipped_count == 1
    assert report.files[0].status == "skipped"


def test_batch_file_occupied_failure_continues(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    occupied = _docx(tmp_path / "occupied.docx")
    good = _docx(tmp_path / "good.docx")
    original_document = Document

    def locked_document(path: Any | None = None) -> Any:
        if path is not None and str(path).endswith("occupied.docx"):
            raise PermissionError("file is occupied")
        return original_document(path)

    monkeypatch.setattr("document_formatter.batch_processor.Document", locked_document)

    report = process_batch([occupied, good], FormatTemplate(), backup_dir, output_dir, reports_dir)

    assert report.failure_count == 1
    assert report.success_count == 1
    assert "occupied" in report.files[0].failure_reason


def test_batch_output_permission_failure(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    source = _docx(tmp_path / "source.docx")

    def fail_replace(_src: Path, _dst: Path) -> None:
        raise PermissionError("output denied")

    monkeypatch.setattr("document_formatter.batch_processor.os.replace", fail_replace)

    report = process_batch([source], FormatTemplate(), backup_dir, output_dir, reports_dir)

    assert report.failure_count == 1
    assert "output denied" in report.files[0].failure_reason
    temp_dir = output_dir / f".tmp_{report.batch_id}"
    assert not temp_dir.exists() or not list(temp_dir.glob("*.docx"))


def test_batch_id_is_sanitized_before_temp_cleanup(tmp_path: Path) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    source = _docx(tmp_path / "source.docx")

    report = process_batch(
        [source],
        FormatTemplate(),
        backup_dir,
        output_dir,
        reports_dir,
        batch_id="../unsafe/id",
    )

    assert report.success_count == 1
    assert ".." not in report.batch_id
    assert "/" not in report.batch_id
    assert "\\" not in report.batch_id
    assert not list(output_dir.glob(".tmp_*"))


def test_batch_midway_exception_isolated(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    bad = _docx(tmp_path / "bad.docx")
    good = _docx(tmp_path / "good.docx")
    calls = {"count": 0}
    from document_formatter.processor import format_body_headings as real_format_headings

    def fail_once(*args: Any, **kwargs: Any) -> object:
        calls["count"] += 1
        if calls["count"] == 1:
            raise RuntimeError("midway failure")
        return real_format_headings(*args, **kwargs)

    monkeypatch.setattr("document_formatter.batch_processor.format_body_headings", fail_once)

    report = process_batch([bad, good], FormatTemplate(), backup_dir, output_dir, reports_dir)

    assert report.failure_count == 1
    assert report.success_count == 1


def test_batch_repeated_execution_creates_new_outputs(tmp_path: Path) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    source = _docx(tmp_path / "repeat.docx")

    first = process_batch([source], FormatTemplate(), backup_dir, output_dir, reports_dir)
    second = process_batch([source], FormatTemplate(), backup_dir, output_dir, reports_dir)

    assert first.success_count == 1
    assert second.success_count == 1
    assert first.files[0].output_path != second.files[0].output_path


def test_retry_failed_files(tmp_path: Path) -> None:
    backup_dir, output_dir, reports_dir = _dirs(tmp_path)
    source = _bad_docx(tmp_path / "retry.docx")
    first = process_batch([source], FormatTemplate(), backup_dir, output_dir, reports_dir)
    _docx(source, "修复后")

    retry = retry_failed_files(first, FormatTemplate(), backup_dir, output_dir, reports_dir)

    assert first.failure_count == 1
    assert retry.success_count == 1
