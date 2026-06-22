"""Read-only Word document structure scanner."""

from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENTATION
from docx.table import Table
from lxml import etree
from pydantic import BaseModel, ConfigDict, Field

from document_formatter.exceptions import DocumentScanError, FileValidationError
from document_formatter.file_manager import validate_docx_file
from document_formatter.heading import HeadingRecognitionResult, identify_headings
from document_formatter.models import FormatTemplate

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_V_NS = "urn:schemas-microsoft-com:vml"
_NS = {"w": _W_NS, "a": _A_NS, "v": _V_NS}


class ScanError(BaseModel):
    """Structured scan failure information."""

    model_config = ConfigDict(extra="forbid")

    file_name: str
    error_type: str
    message: str


class DocumentScanResult(BaseModel):
    """JSON-friendly read-only scan summary for one Word document."""

    model_config = ConfigDict(extra="forbid")

    file_name: str
    file_size: int
    paragraph_count: int = 0
    non_empty_paragraph_count: int = 0
    heading_style_paragraph_count: int = 0
    heading_recognition_results: list[HeadingRecognitionResult] = Field(default_factory=list)
    table_count: int = 0
    table_row_count: int = 0
    table_cell_count: int = 0
    merged_cell_count: int = 0
    merged_cell_details: list[str] = Field(default_factory=list)
    nested_table_count: int = 0
    image_count: int = 0
    header_count: int = 0
    footer_count: int = 0
    section_count: int = 0
    page_orientations: list[str] = Field(default_factory=list)
    contains_comments: bool = False
    contains_revisions: bool = False
    contains_table_of_contents: bool = False
    contains_text_boxes: bool = False
    has_abnormal_structure: bool = False
    complex_object_types: list[str] = Field(default_factory=list)
    high_risk_for_processing: bool = False
    modifiable_text_count_estimate: int = 0
    modifiable_table_cell_count_estimate: int = 0
    special_area_skip_estimate: int = 0
    risk_warnings: list[str] = Field(default_factory=list)


class DocumentScanFailure(BaseModel):
    """Structured scan response for a document that failed to scan."""

    model_config = ConfigDict(extra="forbid")

    file_name: str
    error: ScanError


def scan_document(path: Path) -> DocumentScanResult | DocumentScanFailure:
    """Scan a Word document without saving or modifying it."""
    try:
        return _scan_document_or_raise(path)
    except (DocumentScanError, FileValidationError, OSError, zipfile.BadZipFile) as exc:
        return DocumentScanFailure(
            file_name=Path(path).name,
            error=ScanError(
                file_name=Path(path).name,
                error_type=type(exc).__name__,
                message=str(exc),
            ),
        )


def _scan_document_or_raise(path: Path) -> DocumentScanResult:
    source = validate_docx_file(path)
    try:
        document = Document(str(source))
    except Exception as exc:
        msg = f"failed to open document with python-docx: {source}"
        raise DocumentScanError(msg) from exc

    all_tables = _collect_tables(document.tables)
    ooxml = _inspect_ooxml(source)
    paragraphs = list(document.paragraphs)
    non_empty_paragraphs = [paragraph for paragraph in paragraphs if paragraph.text.strip()]
    heading_paragraphs = [
        paragraph
        for paragraph in paragraphs
        if paragraph.style is not None and paragraph.style.name.lower().startswith("heading")
    ]
    special_area_count = _estimate_special_areas(document.tables)
    risk_warnings = _build_risk_warnings(ooxml, special_area_count)
    complex_types = _complex_object_types(ooxml)

    return DocumentScanResult(
        file_name=source.name,
        file_size=source.stat().st_size,
        paragraph_count=len(paragraphs),
        non_empty_paragraph_count=len(non_empty_paragraphs),
        heading_style_paragraph_count=len(heading_paragraphs),
        heading_recognition_results=identify_headings(paragraphs, FormatTemplate().heading),
        table_count=len(document.tables),
        table_row_count=sum(len(table.rows) for table in all_tables),
        table_cell_count=sum(len(row.cells) for table in all_tables for row in table.rows),
        merged_cell_count=ooxml.merged_cell_count,
        merged_cell_details=ooxml.merged_cell_details,
        nested_table_count=ooxml.nested_table_count,
        image_count=ooxml.image_count,
        header_count=ooxml.header_count,
        footer_count=ooxml.footer_count,
        section_count=len(document.sections),
        page_orientations=[
            "landscape" if section.orientation == WD_ORIENTATION.LANDSCAPE else "portrait"
            for section in document.sections
        ],
        contains_comments=ooxml.contains_comments,
        contains_revisions=ooxml.contains_revisions,
        contains_table_of_contents=ooxml.contains_table_of_contents,
        contains_text_boxes=ooxml.contains_text_boxes,
        has_abnormal_structure=ooxml.has_abnormal_structure,
        complex_object_types=complex_types,
        high_risk_for_processing=bool(complex_types),
        modifiable_text_count_estimate=sum(
            len(paragraph.text) for paragraph in non_empty_paragraphs
        ),
        modifiable_table_cell_count_estimate=sum(
            1
            for table in all_tables
            for row in table.rows
            for cell in row.cells
            if cell.text.strip()
        ),
        special_area_skip_estimate=special_area_count,
        risk_warnings=risk_warnings,
    )


class _OoxmlInspection(BaseModel):
    """Internal OOXML scan details."""

    model_config = ConfigDict(extra="forbid")

    merged_cell_count: int = 0
    merged_cell_details: list[str] = Field(default_factory=list)
    nested_table_count: int = 0
    image_count: int = 0
    header_count: int = 0
    footer_count: int = 0
    contains_comments: bool = False
    contains_revisions: bool = False
    contains_table_of_contents: bool = False
    contains_text_boxes: bool = False
    has_abnormal_structure: bool = False
    contains_embedded_objects: bool = False
    contains_macros: bool = False


def _inspect_ooxml(path: Path) -> _OoxmlInspection:
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        document_xml = _read_xml_member(archive, "word/document.xml")
        header_count = len(
            [name for name in names if name.startswith("word/header") and name.endswith(".xml")]
        )
        footer_count = len(
            [name for name in names if name.startswith("word/footer") and name.endswith(".xml")]
        )
        xml_members = [
            name
            for name in names
            if name.startswith("word/")
            and name.endswith(".xml")
            and not name.startswith("word/_rels/")
        ]
        xml_roots = [_read_xml_member(archive, name) for name in xml_members]
        media_count = len([name for name in names if name.startswith("word/media/")])
    merged_cell_details = _describe_merged_cells(document_xml)

    return _OoxmlInspection(
        merged_cell_count=len(merged_cell_details),
        merged_cell_details=merged_cell_details,
        nested_table_count=_count_nested_tables(document_xml),
        image_count=max(media_count, _count_image_references(xml_roots)),
        header_count=header_count,
        footer_count=footer_count,
        contains_comments=any(name.startswith("word/comments") for name in names),
        contains_revisions=_contains_revisions(xml_roots),
        contains_table_of_contents=_contains_table_of_contents(xml_roots),
        contains_text_boxes=_contains_text_boxes(xml_roots),
        has_abnormal_structure=document_xml.tag == "missing",
        contains_embedded_objects=any(name.startswith("word/embeddings/") for name in names),
        contains_macros=any(name.endswith("vbaProject.bin") for name in names),
    )


def _read_xml_member(archive: zipfile.ZipFile, name: str) -> etree._Element:
    try:
        return etree.fromstring(archive.read(name))
    except KeyError:
        return etree.Element("missing")
    except etree.XMLSyntaxError:
        return etree.Element("invalid")


def _collect_tables(tables: list[Table]) -> list[Table]:
    collected: list[Table] = []
    for table in tables:
        collected.append(table)
        for row in table.rows:
            for cell in row.cells:
                collected.extend(_collect_tables(cell.tables))
    return collected


def _describe_merged_cells(root: etree._Element) -> list[str]:
    details: list[str] = []
    grid_spans = root.xpath(".//w:gridSpan", namespaces=_NS)
    vertical_merges = root.xpath(".//w:vMerge", namespaces=_NS)
    for grid_span in grid_spans:
        span_value = grid_span.get(f"{{{_W_NS}}}val", "unknown")
        details.append(f"horizontal merge span={span_value}")
    for vertical_merge in vertical_merges:
        merge_value = vertical_merge.get(f"{{{_W_NS}}}val", "continue")
        details.append(f"vertical merge {merge_value}")
    return details


def _count_nested_tables(root: etree._Element) -> int:
    nested_tables = root.xpath(".//w:tbl//w:tc//w:tbl", namespaces=_NS)
    return len(nested_tables)


def _count_image_references(roots: list[etree._Element]) -> int:
    count = 0
    for root in roots:
        count += len(root.xpath(".//a:blip", namespaces=_NS))
        count += len(root.xpath(".//v:imagedata", namespaces=_NS))
    return count


def _contains_revisions(roots: list[etree._Element]) -> bool:
    revision_tags = {"ins", "del", "moveFrom", "moveTo"}
    return any(
        root.xpath(f".//w:{tag}", namespaces=_NS)
        for root in roots
        for tag in revision_tags
    )


def _contains_table_of_contents(roots: list[etree._Element]) -> bool:
    for root in roots:
        field_nodes = root.xpath(".//w:fldSimple | .//w:instrText", namespaces=_NS)
        for node in field_nodes:
            text = " ".join([node.get(f"{{{_W_NS}}}instr", ""), node.text or ""])
            if "TOC" in text:
                return True
    return False


def _contains_text_boxes(roots: list[etree._Element]) -> bool:
    return any(
        root.xpath(".//w:txbxContent | .//v:textbox", namespaces=_NS)
        for root in roots
    )


def _estimate_special_areas(tables: list[Table]) -> int:
    keywords = ("签字", "审核", "审批", "日期", "监理", "施工", "建设单位")
    count = 0
    for table in tables:
        rows_to_check = list(table.rows)[-4:]
        for row in rows_to_check:
            text = " ".join(cell.text for cell in row.cells)
            if len(row.cells) <= 2 or any(keyword in text for keyword in keywords):
                count += 1
    return count


def _build_risk_warnings(ooxml: _OoxmlInspection, special_area_count: int) -> list[str]:
    warnings: list[str] = []
    if ooxml.merged_cell_count:
        warnings.append("检测到合并单元格，表格处理需保留结构。")
    if ooxml.nested_table_count:
        warnings.append("检测到嵌套表格，第一版建议谨慎处理。")
    if ooxml.contains_comments:
        warnings.append("检测到批注，应保持保护。")
    if ooxml.contains_revisions:
        warnings.append("检测到修订，应保持保护。")
    if ooxml.contains_table_of_contents:
        warnings.append("检测到目录，应避免直接改写域代码。")
    if ooxml.contains_text_boxes:
        warnings.append("检测到文本框，python-docx 可能无法安全处理其中内容。")
    if special_area_count:
        warnings.append("检测到疑似特殊表尾区域，处理时应跳过并写入报告。")
    if ooxml.has_abnormal_structure:
        warnings.append("检测到异常 OOXML 结构。")
    return warnings


def _complex_object_types(ooxml: _OoxmlInspection) -> list[str]:
    """Return objects that the first version must scan but not rewrite."""
    types: list[str] = []
    if ooxml.contains_comments:
        types.append("comments")
    if ooxml.contains_revisions:
        types.append("revisions")
    if ooxml.contains_table_of_contents:
        types.append("table_of_contents")
    if ooxml.contains_text_boxes:
        types.append("text_boxes")
    if ooxml.contains_embedded_objects:
        types.append("embedded_objects")
    if ooxml.contains_macros:
        types.append("macros")
    if ooxml.has_abnormal_structure:
        types.append("abnormal_ooxml")
    return types
