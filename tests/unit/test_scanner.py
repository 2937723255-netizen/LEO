"""Tests for read-only Word document scanning."""

from __future__ import annotations

import hashlib
import zipfile
from pathlib import Path

from docx import Document

from document_formatter.scanner import DocumentScanFailure, DocumentScanResult, scan_document


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _create_scan_sample(path: Path) -> Path:
    document = Document()
    document.add_heading("标题一", level=1)
    document.add_paragraph("正文内容")
    table = document.add_table(rows=3, cols=2)
    table.cell(0, 0).text = "单元格"
    table.cell(0, 0).merge(table.cell(0, 1))
    table.cell(1, 0).text = "嵌套"
    nested = table.cell(1, 0).add_table(rows=1, cols=1)
    nested.cell(0, 0).text = "内表"
    table.cell(2, 0).text = "签字"
    table.cell(2, 1).text = "日期"
    section = document.sections[0]
    section.header.paragraphs[0].text = "页眉"
    section.footer.paragraphs[0].text = "页脚"
    document.save(str(path))
    return path


def _inject_document_xml(path: Path, marker_xml: str) -> None:
    with zipfile.ZipFile(path, "r") as source:
        members = {name: source.read(name) for name in source.namelist()}
    document_xml = members["word/document.xml"].decode("utf-8")
    document_xml = document_xml.replace("</w:body>", marker_xml + "</w:body>")
    members["word/document.xml"] = document_xml.encode("utf-8")
    with zipfile.ZipFile(path, "w") as target:
        for name, content in members.items():
            target.writestr(name, content)


def test_scan_document_counts_structure_without_modifying_source(tmp_path: Path) -> None:
    source = _create_scan_sample(tmp_path / "scan.docx")
    before_hash = _sha256(source)

    result = scan_document(source)
    after_hash = _sha256(source)

    assert isinstance(result, DocumentScanResult)
    assert before_hash == after_hash
    assert result.file_name == "scan.docx"
    assert result.paragraph_count >= 2
    assert result.non_empty_paragraph_count >= 2
    assert result.heading_style_paragraph_count == 1
    assert result.table_count == 1
    assert result.table_row_count >= 4
    assert result.table_cell_count >= 5
    assert result.merged_cell_count >= 1
    assert result.merged_cell_details
    assert result.nested_table_count == 1
    assert result.header_count == 1
    assert result.footer_count == 1
    assert result.section_count == 1
    assert result.special_area_skip_estimate >= 1
    assert result.modifiable_text_count_estimate > 0
    assert result.modifiable_table_cell_count_estimate > 0
    json_result = result.model_dump(mode="json")
    assert json_result["file_name"] == "scan.docx"
    assert json_result["merged_cell_details"]


def test_scan_document_detects_ooxml_risks(tmp_path: Path) -> None:
    source = _create_scan_sample(tmp_path / "risks.docx")
    marker_xml = (
        '<w:p><w:r><w:instrText>TOC \\o "1-3"</w:instrText></w:r></w:p>'
        "<w:ins><w:r><w:t>修订</w:t></w:r></w:ins>"
        "<w:p><w:r><w:txbxContent><w:p><w:r><w:t>文本框</w:t></w:r></w:p></w:txbxContent></w:r></w:p>"
    )
    _inject_document_xml(source, marker_xml)
    before_hash = _sha256(source)

    result = scan_document(source)

    assert isinstance(result, DocumentScanResult)
    assert _sha256(source) == before_hash
    assert result.contains_revisions is True
    assert result.contains_table_of_contents is True
    assert result.contains_text_boxes is True
    assert len(result.risk_warnings) >= 3


def test_scan_failure_is_structured(tmp_path: Path) -> None:
    source = tmp_path / "bad.docx"
    source.write_bytes(b"bad")

    result = scan_document(source)

    assert isinstance(result, DocumentScanFailure)
    assert result.error.file_name == "bad.docx"
    assert "zip" in result.error.message
