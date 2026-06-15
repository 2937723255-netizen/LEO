"""Integration tests for real DOCX integrity checks."""

from __future__ import annotations

import base64
import shutil
from collections.abc import Callable
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_ORIENTATION
from docx.shared import Pt

from document_formatter.protection import compare_fingerprints, create_document_fingerprint

_ONE_PIXEL_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII="
)


def _image(path: Path) -> Path:
    path.write_bytes(base64.b64decode(_ONE_PIXEL_PNG))
    return path


def _base_doc(path: Path, image_path: Path) -> Path:
    doc = Document()
    doc.add_paragraph("正文内容")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "合并"
    table.cell(1, 0).text = "A"
    table.cell(1, 1).text = "B"
    doc.add_picture(str(image_path))
    doc.sections[0].header.paragraphs[0].text = "页眉"
    doc.sections[0].footer.paragraphs[0].text = "页脚"
    doc.save(str(path))
    return path


def _copy_and_mutate(source: Path, target: Path, mutate: Callable[[Any], None]) -> Path:
    shutil.copy2(source, target)
    doc = Document(str(target))
    mutate(doc)
    doc.save(str(target))
    return target


def _assert_field_failed(source: Path, output: Path, field: str) -> None:
    report = compare_fingerprints(
        create_document_fingerprint(source),
        create_document_fingerprint(output),
    )
    assert report.passed is False
    assert field in {difference.field for difference in report.differences}


def test_font_change_passes_integrity(tmp_path: Path) -> None:
    source = _base_doc(tmp_path / "source.docx", _image(tmp_path / "pixel.png"))

    def mutate(doc: Any) -> None:
        doc.paragraphs[0].runs[0].font.name = "Arial"

    output = _copy_and_mutate(source, tmp_path / "font.docx", mutate)
    report = compare_fingerprints(
        create_document_fingerprint(source),
        create_document_fingerprint(output),
    )

    assert report.passed is True


def test_font_size_change_passes_integrity(tmp_path: Path) -> None:
    source = _base_doc(tmp_path / "source.docx", _image(tmp_path / "pixel.png"))

    def mutate(doc: Any) -> None:
        doc.paragraphs[0].runs[0].font.size = Pt(16)

    output = _copy_and_mutate(source, tmp_path / "size.docx", mutate)
    report = compare_fingerprints(
        create_document_fingerprint(source),
        create_document_fingerprint(output),
    )

    assert report.passed is True


def test_page_orientation_change_fails(tmp_path: Path) -> None:
    source = _base_doc(tmp_path / "source.docx", _image(tmp_path / "pixel.png"))

    def mutate(doc: Any) -> None:
        doc.sections[0].orientation = WD_ORIENTATION.LANDSCAPE
        doc.sections[0].page_width, doc.sections[0].page_height = (
            doc.sections[0].page_height,
            doc.sections[0].page_width,
        )

    output = _copy_and_mutate(source, tmp_path / "orientation.docx", mutate)

    _assert_field_failed(source, output, "page_sizes")
    _assert_field_failed(source, output, "page_orientations")


def test_image_reduction_fails(tmp_path: Path) -> None:
    source = _base_doc(tmp_path / "source.docx", _image(tmp_path / "pixel.png"))

    def mutate(doc: Any) -> None:
        picture_paragraph = doc.paragraphs[-1]
        picture_paragraph._element.getparent().remove(picture_paragraph._element)

    output = _copy_and_mutate(source, tmp_path / "no-image.docx", mutate)

    _assert_field_failed(source, output, "image_count")


def test_table_reduction_fails(tmp_path: Path) -> None:
    source = _base_doc(tmp_path / "source.docx", _image(tmp_path / "pixel.png"))

    def mutate(doc: Any) -> None:
        table = doc.tables[0]
        table._element.getparent().remove(table._element)

    output = _copy_and_mutate(source, tmp_path / "no-table.docx", mutate)

    _assert_field_failed(source, output, "table_count")


def test_character_reduction_fails(tmp_path: Path) -> None:
    source = _base_doc(tmp_path / "source.docx", _image(tmp_path / "pixel.png"))

    def mutate(doc: Any) -> None:
        doc.paragraphs[0].runs[0].text = "正"

    output = _copy_and_mutate(source, tmp_path / "short.docx", mutate)

    _assert_field_failed(source, output, "body_character_count")


def test_section_change_fails(tmp_path: Path) -> None:
    source = _base_doc(tmp_path / "source.docx", _image(tmp_path / "pixel.png"))

    def mutate(doc: Any) -> None:
        doc.add_section()

    output = _copy_and_mutate(source, tmp_path / "section.docx", mutate)

    _assert_field_failed(source, output, "section_count")


def test_header_footer_change_fails(tmp_path: Path) -> None:
    source = _base_doc(tmp_path / "source.docx", _image(tmp_path / "pixel.png"))

    def mutate(doc: Any) -> None:
        doc.sections[0].header.paragraphs[0].text = ""
        doc.sections[0].footer.paragraphs[0].text = ""

    output = _copy_and_mutate(source, tmp_path / "header-footer.docx", mutate)
    report = compare_fingerprints(
        create_document_fingerprint(source),
        create_document_fingerprint(output),
    )

    assert report.passed is False
    changed_fields = {difference.field for difference in report.differences}
    assert {"header_texts", "footer_texts"} & changed_fields


def test_merge_relationship_change_fails(tmp_path: Path) -> None:
    source = _base_doc(tmp_path / "source.docx", _image(tmp_path / "pixel.png"))

    def mutate(doc: Any) -> None:
        doc.tables[0].cell(1, 0).merge(doc.tables[0].cell(1, 1))

    output = _copy_and_mutate(source, tmp_path / "merge.docx", mutate)

    _assert_field_failed(source, output, "merged_cell_structure")
