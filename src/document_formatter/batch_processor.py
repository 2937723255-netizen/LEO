"""End-to-end batch processing orchestration."""

from __future__ import annotations

import json
import os
import re
import shutil
from collections.abc import Callable, Iterable
from datetime import datetime
from pathlib import Path
from uuid import uuid4

from docx import Document

from document_formatter.exceptions import DocumentFormatterError
from document_formatter.file_manager import (
    create_backup,
    generate_output_path,
    safe_filename,
    validate_docx_file,
)
from document_formatter.models import FormatTemplate
from document_formatter.processor import (
    DocumentFormatReport,
    format_body_headings,
    format_body_text_and_paragraphs,
)
from document_formatter.protection import compare_fingerprints, create_document_fingerprint
from document_formatter.report_generator import (
    BatchSummaryReport,
    SingleFileReport,
    write_batch_reports,
)
from document_formatter.scanner import DocumentScanFailure, scan_document
from document_formatter.table_formatter import TableFormatReport, format_document_tables

ProgressCallback = Callable[[SingleFileReport], None]
_BATCH_ID_PATTERN = re.compile(r"^[A-Za-z0-9_.-]+$")


def process_batch(
    source_paths: Iterable[Path],
    template: FormatTemplate,
    backup_dir: Path,
    output_dir: Path,
    reports_dir: Path,
    progress_callback: ProgressCallback | None = None,
    batch_id: str | None = None,
) -> BatchSummaryReport:
    """Process a list of files and continue after individual failures."""
    started = datetime.now()
    paths = list(source_paths)
    batch = BatchSummaryReport(
        batch_id=batch_id or datetime.now().strftime("%Y%m%d%H%M%S") + "_" + uuid4().hex[:8],
        template_name=template.name,
        start_time=started,
        total_count=len(paths),
    )
    batch.batch_id = _safe_batch_id(batch.batch_id)
    temp_dir = _temp_dir_for_batch(output_dir, batch.batch_id)
    _acquire_batch_lock(temp_dir)

    try:
        for source_path in paths:
            report = _process_one_file(source_path, template, backup_dir, output_dir, temp_dir)
            batch.files.append(report)
            if report.status == "success":
                batch.success_count += 1
            elif report.status == "skipped":
                batch.skipped_count += 1
            else:
                batch.failure_count += 1
            _write_batch_state(temp_dir, batch)
            if progress_callback is not None:
                progress_callback(report)
        batch.finish_time = datetime.now()
        return write_batch_reports(batch, reports_dir)
    finally:
        _release_batch_lock(temp_dir)
        _cleanup_temp_dir(temp_dir, output_dir)


def retry_failed_files(
    previous_report: BatchSummaryReport,
    template: FormatTemplate,
    backup_dir: Path,
    output_dir: Path,
    reports_dir: Path,
    progress_callback: ProgressCallback | None = None,
) -> BatchSummaryReport:
    """Retry files that failed in a previous batch report."""
    failed_paths = [
        Path(item.source_path)
        for item in previous_report.files
        if item.status == "failed" and item.source_path
    ]
    return process_batch(
        failed_paths,
        template,
        backup_dir,
        output_dir,
        reports_dir,
        progress_callback=progress_callback,
    )


def _process_one_file(
    source_path: Path,
    template: FormatTemplate,
    backup_dir: Path,
    output_dir: Path,
    temp_dir: Path,
) -> SingleFileReport:
    report = SingleFileReport(
        original_file_name=source_path.name,
        start_time=datetime.now(),
        template_name=template.name,
        source_path=str(source_path),
    )
    temp_path: Path | None = None
    try:
        source = validate_docx_file(source_path)
        if source.name.startswith("~$"):
            report.status = "skipped"
            report.failure_reason = "Word temporary file skipped"
            return _finish(report)

        scan_result = scan_document(source)
        if isinstance(scan_result, DocumentScanFailure):
            raise DocumentFormatterError(scan_result.error.message)
        report.risk_warnings = scan_result.risk_warnings
        report.scan_summary = scan_result.model_dump(mode="json")
        if scan_result.high_risk_for_processing:
            report.status = "skipped"
            report.failure_reason = (
                "high-risk document is scan-only in the first version: "
                + ", ".join(scan_result.complex_object_types)
            )
            return _finish(report)

        backup_path = create_backup(source, backup_dir)
        report.backup_path = str(backup_path)
        final_path = generate_output_path(source, output_dir)
        temp_path = temp_dir / final_path.name
        temp_dir.mkdir(parents=True, exist_ok=True)

        document = Document(str(source))
        text_report = format_body_text_and_paragraphs(document, template)
        heading_report = format_body_headings(document, template)
        table_report = format_document_tables(document, template)
        _populate_change_counts(report, text_report, heading_report, table_report)
        document.save(str(temp_path))

        # Reopen once to ensure the saved output is readable before integrity comparison.
        Document(str(temp_path))
        integrity = compare_fingerprints(
            create_document_fingerprint(source),
            create_document_fingerprint(temp_path),
        )
        report.integrity_passed = integrity.passed
        report.integrity_differences = [difference.message for difference in integrity.differences]
        if not integrity.passed:
            raise DocumentFormatterError("; ".join(report.integrity_differences))

        final_path.parent.mkdir(parents=True, exist_ok=True)
        os.replace(temp_path, final_path)
        temp_path = None
        report.status = "success"
        report.output_path = str(final_path)
        report.output_file_name = final_path.name
    except Exception as exc:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)
        report.status = "skipped" if source_path.name.startswith("~$") else "failed"
        report.failure_reason = str(exc)
    return _finish(report)


def _populate_change_counts(
    report: SingleFileReport,
    text_report: DocumentFormatReport,
    heading_report: DocumentFormatReport,
    table_report: TableFormatReport,
) -> None:
    paragraph_text_report = text_report.paragraph_report.text
    formatted_runs = (
        paragraph_text_report.formatted_runs if paragraph_text_report is not None else 0
    )
    report.modified_font_count = formatted_runs
    report.modified_font_size_count = formatted_runs
    report.modified_paragraph_count = text_report.paragraph_report.formatted_paragraphs
    report.modified_heading_count = heading_report.heading_report.formatted_headings
    report.modified_table_count = table_report.formatted_tables
    report.modified_cell_count = table_report.formatted_cells
    report.cleaned_line_break_count = table_report.cleaned_paragraphs
    report.skipped_special_tail_count = len(table_report.skipped_rows)


def _finish(report: SingleFileReport) -> SingleFileReport:
    report.finish_time = datetime.now()
    return report


def _safe_batch_id(batch_id: str) -> str:
    """Return a filesystem-safe batch id without path separators."""
    safe = safe_filename(batch_id, fallback="batch")
    if not _BATCH_ID_PATTERN.fullmatch(safe):
        safe = safe_filename("".join(char if char.isascii() else "_" for char in safe))
    return safe


def _temp_dir_for_batch(output_dir: Path, batch_id: str) -> Path:
    """Build a temp directory path that must remain below the output directory."""
    output_root = output_dir.resolve(strict=False)
    temp_dir = (output_root / f".tmp_{batch_id}").resolve(strict=False)
    try:
        temp_dir.relative_to(output_root)
    except ValueError as exc:
        msg = "batch temporary directory must stay inside output directory"
        raise DocumentFormatterError(msg) from exc
    return temp_dir


def _cleanup_temp_dir(temp_dir: Path, output_dir: Path) -> None:
    """Remove only the controlled batch temp directory."""
    output_root = output_dir.resolve(strict=False)
    resolved_temp = temp_dir.resolve(strict=False)
    try:
        resolved_temp.relative_to(output_root)
    except ValueError as exc:
        msg = "refusing to clean temporary directory outside output directory"
        raise DocumentFormatterError(msg) from exc
    if resolved_temp.exists():
        shutil.rmtree(resolved_temp)


def _acquire_batch_lock(temp_dir: Path) -> None:
    """Create an exclusive lock in the controlled batch workspace."""
    temp_dir.mkdir(parents=True, exist_ok=True)
    lock_path = temp_dir / ".batch.lock"
    try:
        with lock_path.open("x", encoding="utf-8") as file:
            file.write(str(os.getpid()))
    except FileExistsError as exc:
        msg = "batch workspace is already locked"
        raise DocumentFormatterError(msg) from exc


def _release_batch_lock(temp_dir: Path) -> None:
    (temp_dir / ".batch.lock").unlink(missing_ok=True)


def _write_batch_state(temp_dir: Path, batch: BatchSummaryReport) -> None:
    """Persist recoverable progress only inside the controlled workspace."""
    (temp_dir / "state.json").write_text(
        json.dumps(batch.model_dump(mode="json"), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
