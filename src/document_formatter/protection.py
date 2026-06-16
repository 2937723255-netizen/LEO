"""Document protection fingerprints and integrity verification."""

from __future__ import annotations

import hashlib
import json
import shutil
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from lxml import etree
from pydantic import BaseModel, ConfigDict, Field

from document_formatter.exceptions import IntegrityCheckError
from document_formatter.file_manager import validate_docx_file

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_V_NS = "urn:schemas-microsoft-com:vml"
_NS = {"w": _W_NS, "a": _A_NS, "v": _V_NS}


class IntegrityDifference(BaseModel):
    """One dangerous difference between source and output fingerprints."""

    model_config = ConfigDict(extra="forbid")

    field: str
    before: object
    after: object
    message: str


class DocumentFingerprint(BaseModel):
    """Structure and content fingerprint used before and after processing."""

    model_config = ConfigDict(extra="forbid")

    file_name: str
    page_sizes: list[str] = Field(default_factory=list)
    page_orientations: list[str] = Field(default_factory=list)
    page_margins: list[str] = Field(default_factory=list)
    section_count: int = 0
    header_count: int = 0
    footer_count: int = 0
    header_texts: list[str] = Field(default_factory=list)
    footer_texts: list[str] = Field(default_factory=list)
    image_count: int = 0
    table_count: int = 0
    table_row_structure: list[int] = Field(default_factory=list)
    table_cell_structure: list[list[int]] = Field(default_factory=list)
    merged_cell_structure: list[str] = Field(default_factory=list)
    paragraph_count: int = 0
    body_character_count: int = 0
    hyperlink_count: int = 0
    comment_count: int = 0
    revision_marker_count: int = 0
    table_of_contents_count: int = 0
    page_break_count: int = 0
    text_box_count: int = 0
    relationship_files: list[str] = Field(default_factory=list)
    relationship_file_hashes: dict[str, str] = Field(default_factory=dict)
    media_files: list[str] = Field(default_factory=list)
    media_file_hashes: dict[str, str] = Field(default_factory=dict)
    media_file_count: int = 0


class IntegrityReport(BaseModel):
    """Comparison report for source and output fingerprints."""

    model_config = ConfigDict(extra="forbid")

    passed: bool
    before: DocumentFingerprint
    after: DocumentFingerprint
    differences: list[IntegrityDifference] = Field(default_factory=list)


def create_document_fingerprint(path: Path) -> DocumentFingerprint:
    """Create a read-only document integrity fingerprint."""
    source = validate_docx_file(path)
    document = Document(str(source))
    with zipfile.ZipFile(source) as archive:
        names = archive.namelist()
        document_xml = _read_xml_member(archive, "word/document.xml")
        xml_roots = [
            _read_xml_member(archive, name)
            for name in names
            if name.startswith("word/") and name.endswith(".xml")
        ]
        relationship_files = sorted(name for name in names if name.endswith(".rels"))
        media_files = sorted(
            name for name in names if name.startswith("word/media/") and not name.endswith("/")
        )
        relationship_file_hashes = _relationship_hashes(archive, relationship_files)
        media_file_hashes = _member_hashes(archive, media_files)

    return DocumentFingerprint(
        file_name=source.name,
        page_sizes=_page_sizes(document),
        page_orientations=_page_orientations(document),
        page_margins=_page_margins(document),
        section_count=len(document.sections),
        header_count=len([name for name in names if name.startswith("word/header")]),
        footer_count=len([name for name in names if name.startswith("word/footer")]),
        header_texts=[
            paragraph.text
            for section in document.sections
            for paragraph in section.header.paragraphs
        ],
        footer_texts=[
            paragraph.text
            for section in document.sections
            for paragraph in section.footer.paragraphs
        ],
        image_count=_count_xpath(xml_roots, ".//a:blip | .//v:imagedata"),
        table_count=len(document.tables),
        table_row_structure=[len(table.rows) for table in document.tables],
        table_cell_structure=[
            [len(_unique_cells(row)) for row in table.rows] for table in document.tables
        ],
        merged_cell_structure=_merged_cell_structure(document_xml),
        paragraph_count=len(document.paragraphs),
        body_character_count=sum(len(paragraph.text) for paragraph in document.paragraphs),
        hyperlink_count=_count_xpath(xml_roots, ".//w:hyperlink"),
        comment_count=_count_xpath(xml_roots, ".//w:commentRangeStart")
        + _count_comment_parts(names),
        revision_marker_count=_count_revisions(xml_roots),
        table_of_contents_count=_count_toc_fields(xml_roots),
        page_break_count=_count_xpath(xml_roots, './/w:br[@w:type="page"]'),
        text_box_count=_count_xpath(xml_roots, ".//w:txbxContent | .//v:textbox"),
        relationship_files=relationship_files,
        relationship_file_hashes=relationship_file_hashes,
        media_files=media_files,
        media_file_hashes=media_file_hashes,
        media_file_count=len(media_files),
    )


def compare_fingerprints(
    before: DocumentFingerprint,
    after: DocumentFingerprint,
    allowed_changed_fields: set[str] | None = None,
) -> IntegrityReport:
    """Compare fingerprints while allowing explicitly approved fields."""
    allowed = allowed_changed_fields or set()
    differences: list[IntegrityDifference] = []
    for field_name in DocumentFingerprint.model_fields:
        if field_name == "file_name" or field_name in allowed:
            continue
        before_value = getattr(before, field_name)
        after_value = getattr(after, field_name)
        if before_value != after_value:
            differences.append(
                IntegrityDifference(
                    field=field_name,
                    before=before_value,
                    after=after_value,
                    message=f"dangerous document difference detected: {field_name}",
                )
            )
    return IntegrityReport(
        passed=not differences,
        before=before,
        after=after,
        differences=differences,
    )


def verify_output_integrity(
    source_path: Path,
    output_path: Path,
    failure_dir: Path | None = None,
    delete_failed_output: bool = False,
    allowed_output_dir: Path | None = None,
) -> IntegrityReport:
    """Verify output against source and remove or move unsafe output on failure."""
    before = create_document_fingerprint(source_path)
    after = create_document_fingerprint(output_path)
    report = compare_fingerprints(before, after)
    if report.passed:
        return report
    if delete_failed_output:
        _assert_safe_failed_output(source_path, output_path, allowed_output_dir)
        output_path.unlink(missing_ok=True)
    elif failure_dir is not None:
        _assert_safe_failed_output(source_path, output_path, allowed_output_dir)
        failure_dir.mkdir(parents=True, exist_ok=True)
        shutil.move(str(output_path), str(failure_dir / output_path.name))
    msg = "; ".join(d.message for d in report.differences)
    raise IntegrityCheckError(msg)


def _read_xml_member(archive: zipfile.ZipFile, name: str) -> etree._Element:
    try:
        return etree.fromstring(archive.read(name))
    except (KeyError, etree.XMLSyntaxError):
        return etree.Element("missing")


def _member_hashes(archive: zipfile.ZipFile, names: list[str]) -> dict[str, str]:
    hashes: dict[str, str] = {}
    for name in names:
        hashes[name] = hashlib.sha256(archive.read(name)).hexdigest()
    return hashes


def _relationship_hashes(archive: zipfile.ZipFile, names: list[str]) -> dict[str, str]:
    hashes: dict[str, str] = {}
    for name in names:
        root = _read_xml_member(archive, name)
        relationships = []
        for child in root:
            if etree.QName(child).localname != "Relationship":
                continue
            relationships.append(
                {
                    "Id": child.get("Id", ""),
                    "Target": child.get("Target", ""),
                    "TargetMode": child.get("TargetMode", ""),
                    "Type": child.get("Type", ""),
                }
            )
        payload = json.dumps(
            sorted(relationships, key=lambda item: (item["Id"], item["Type"], item["Target"])),
            ensure_ascii=False,
            sort_keys=True,
            separators=(",", ":"),
        )
        hashes[name] = hashlib.sha256(payload.encode("utf-8")).hexdigest()
    return hashes


def _assert_safe_failed_output(
    source_path: Path,
    output_path: Path,
    allowed_output_dir: Path | None,
) -> None:
    source = source_path.resolve(strict=False)
    output = output_path.resolve(strict=False)
    if output == source:
        msg = "refusing to remove or move the original document"
        raise IntegrityCheckError(msg)
    if allowed_output_dir is None:
        msg = "failed output cleanup requires an explicit allowed output directory"
        raise IntegrityCheckError(msg)
    allowed = allowed_output_dir.resolve(strict=False)
    try:
        output.relative_to(allowed)
    except ValueError as exc:
        msg = "failed output path is outside the allowed output directory"
        raise IntegrityCheckError(msg) from exc


def _page_sizes(document: Any) -> list[str]:
    return [f"{section.page_width}:{section.page_height}" for section in document.sections]


def _page_orientations(document: Any) -> list[str]:
    return [str(section.orientation) for section in document.sections]


def _page_margins(document: Any) -> list[str]:
    return [
        ":".join(
            str(value)
            for value in (
                section.top_margin,
                section.right_margin,
                section.bottom_margin,
                section.left_margin,
            )
        )
        for section in document.sections
    ]


def _unique_cells(row: Any) -> list[Any]:
    cells: list[Any] = []
    seen: set[int] = set()
    for cell in row.cells:
        marker = id(cell._tc)
        if marker in seen:
            continue
        seen.add(marker)
        cells.append(cell)
    return cells


def _merged_cell_structure(root: etree._Element) -> list[str]:
    details: list[str] = []
    for node in root.xpath(".//w:gridSpan", namespaces=_NS):
        details.append(f"gridSpan:{node.get(f'{{{_W_NS}}}val', '')}")
    for node in root.xpath(".//w:vMerge", namespaces=_NS):
        details.append(f"vMerge:{node.get(f'{{{_W_NS}}}val', 'continue')}")
    return details


def _count_xpath(roots: list[etree._Element], expression: str) -> int:
    return sum(len(root.xpath(expression, namespaces=_NS)) for root in roots)


def _count_comment_parts(names: list[str]) -> int:
    return len([name for name in names if name.startswith("word/comments")])


def _count_revisions(roots: list[etree._Element]) -> int:
    return _count_xpath(roots, ".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo")


def _count_toc_fields(roots: list[etree._Element]) -> int:
    count = 0
    for root in roots:
        for node in root.xpath(".//w:fldSimple | .//w:instrText", namespaces=_NS):
            text = " ".join([node.get(f"{{{_W_NS}}}instr", ""), node.text or ""])
            if "TOC" in text:
                count += 1
    return count
