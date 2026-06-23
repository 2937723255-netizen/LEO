"""Processing report data collection and report file generation."""

from __future__ import annotations

import csv
import json
import os
from datetime import datetime
from pathlib import Path

from pydantic import BaseModel, ConfigDict, Field

from document_formatter.file_manager import safe_filename, unique_path


class SingleFileReport(BaseModel):
    """Report for one processed or failed input document."""

    model_config = ConfigDict(extra="forbid")

    original_file_name: str
    output_file_name: str = ""
    start_time: datetime
    finish_time: datetime | None = None
    template_name: str
    status: str = "pending"
    modified_font_count: int = 0
    modified_font_size_count: int = 0
    modified_paragraph_count: int = 0
    modified_heading_count: int = 0
    modified_table_count: int = 0
    modified_cell_count: int = 0
    cleaned_line_break_count: int = 0
    skipped_special_tail_count: int = 0
    risk_warnings: list[str] = Field(default_factory=list)
    integrity_passed: bool = False
    integrity_differences: list[str] = Field(default_factory=list)
    failure_reason: str = ""
    source_path: str = ""
    backup_path: str = ""
    output_path: str = ""
    scan_summary: dict[str, object] = Field(default_factory=dict)
    skip_details: list[str] = Field(default_factory=list)


class BatchSummaryReport(BaseModel):
    """Summary report for a batch run."""

    model_config = ConfigDict(extra="forbid")

    batch_id: str
    template_name: str
    start_time: datetime
    finish_time: datetime | None = None
    total_count: int = 0
    success_count: int = 0
    failure_count: int = 0
    skipped_count: int = 0
    files: list[SingleFileReport] = Field(default_factory=list)
    json_report_path: str = ""
    csv_report_path: str = ""
    markdown_report_path: str = ""


def write_batch_reports(report: BatchSummaryReport, reports_dir: Path) -> BatchSummaryReport:
    """Write JSON, CSV, and Markdown reports for a batch."""
    reports_dir.mkdir(parents=True, exist_ok=True)
    safe_stem = safe_filename(f"batch_{report.batch_id}")
    json_path = unique_path(reports_dir / f"{safe_stem}.json")
    csv_path = unique_path(reports_dir / f"{safe_stem}.csv")
    markdown_path = unique_path(reports_dir / f"{safe_stem}.md")

    json_path.write_text(
        json.dumps(report.model_dump(mode="json"), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    _write_csv(report, csv_path)
    _write_markdown(report, markdown_path)
    report.json_report_path = str(json_path)
    report.csv_report_path = str(csv_path)
    report.markdown_report_path = str(markdown_path)
    json_path.write_text(
        json.dumps(report.model_dump(mode="json"), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return report


def _write_csv(report: BatchSummaryReport, csv_path: Path) -> None:
    fieldnames = [
        "original_file_name",
        "output_file_name",
        "status",
        "template_name",
        "modified_font_count",
        "modified_font_size_count",
        "modified_paragraph_count",
        "modified_heading_count",
        "modified_table_count",
        "modified_cell_count",
        "cleaned_line_break_count",
        "skipped_special_tail_count",
        "integrity_passed",
        "failure_reason",
        "output_path",
    ]
    with csv_path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=fieldnames)
        writer.writeheader()
        for item in report.files:
            row = item.model_dump(mode="json")
            writer.writerow({field: _safe_csv_value(row.get(field, "")) for field in fieldnames})


def _write_markdown(report: BatchSummaryReport, markdown_path: Path) -> None:
    lines = [
        f"# 批量处理报告 {report.batch_id}",
        "",
        f"- 模板：{report.template_name}",
        f"- 总数：{report.total_count}",
        f"- 成功：{report.success_count}",
        f"- 失败：{report.failure_count}",
        f"- 跳过：{report.skipped_count}",
        "",
        "| 文件 | 状态 | 输出 | 失败原因 |",
        "| --- | --- | --- | --- |",
    ]
    for item in report.files:
        lines.append(
            f"| {item.original_file_name} | {_zh_status(item.status)} | "
            f"{_display_path(item.output_path)} | {item.failure_reason} |"
        )
    markdown_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _safe_csv_value(value: object) -> object:
    """Prevent spreadsheet applications from treating report text as formulas."""
    if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + value
    if isinstance(value, str) and ("\\" in value or "/" in value):
        return _display_path(value)
    return value


def _display_path(value: str) -> str:
    project_root = os.environ.get("DOCUMENT_FORMATTER_PROJECT_ROOT", "")
    if project_root and value.startswith(project_root):
        return "<项目目录>" + value[len(project_root) :]
    return Path(value).name if value else value


def _zh_status(value: str) -> str:
    return {"pending": "待处理", "success": "成功", "failed": "失败", "skipped": "已跳过"}.get(
        value, "未知状态"
    )
