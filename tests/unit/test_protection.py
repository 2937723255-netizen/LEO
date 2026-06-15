"""Unit tests for document integrity fingerprint comparison."""

from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document

from document_formatter.exceptions import IntegrityCheckError
from document_formatter.protection import (
    DocumentFingerprint,
    compare_fingerprints,
    create_document_fingerprint,
    verify_output_integrity,
)


def _fingerprint(**overrides: object) -> DocumentFingerprint:
    data = {
        "file_name": "a.docx",
        "page_sizes": ["1:2"],
        "page_orientations": ["PORTRAIT"],
        "page_margins": ["1:1:1:1"],
        "section_count": 1,
        "header_count": 0,
        "footer_count": 0,
        "header_texts": [],
        "footer_texts": [],
        "image_count": 0,
        "table_count": 1,
        "table_row_structure": [1],
        "table_cell_structure": [[3]],
        "merged_cell_structure": [],
        "paragraph_count": 1,
        "body_character_count": 2,
        "hyperlink_count": 0,
        "comment_count": 0,
        "revision_marker_count": 0,
        "table_of_contents_count": 0,
        "page_break_count": 0,
        "text_box_count": 0,
        "relationship_files": ["word/_rels/document.xml.rels"],
        "media_files": [],
        "media_file_count": 0,
    }
    data.update(overrides)
    return DocumentFingerprint.model_validate(data)


def test_equal_fingerprints_pass() -> None:
    before = _fingerprint()
    after = _fingerprint(file_name="b.docx")

    report = compare_fingerprints(before, after)

    assert report.passed is True
    assert report.differences == []


def test_dangerous_difference_fails_with_clear_field() -> None:
    before = _fingerprint()
    after = _fingerprint(table_count=0)

    report = compare_fingerprints(before, after)

    assert report.passed is False
    assert report.differences[0].field == "table_count"


def test_explicitly_allowed_field_can_change() -> None:
    before = _fingerprint(page_margins=["1:1:1:1"])
    after = _fingerprint(page_margins=["2:2:2:2"])

    report = compare_fingerprints(before, after, allowed_changed_fields={"page_margins"})

    assert report.passed is True


def test_failed_output_is_deleted(tmp_path: Path) -> None:
    source = tmp_path / "source.docx"
    output = tmp_path / "output.docx"
    doc = Document()
    doc.add_paragraph("原文")
    doc.save(str(source))
    changed = Document()
    changed.add_paragraph("原文")
    changed.add_paragraph("多一段")
    changed.save(str(output))

    with pytest.raises(IntegrityCheckError):
        verify_output_integrity(source, output)

    assert not output.exists()


def test_create_fingerprint_from_docx(tmp_path: Path) -> None:
    path = tmp_path / "doc.docx"
    doc = Document()
    doc.add_paragraph("正文")
    doc.add_table(rows=1, cols=2)
    doc.save(str(path))

    fingerprint = create_document_fingerprint(path)

    assert fingerprint.file_name == "doc.docx"
    assert fingerprint.paragraph_count == 1
    assert fingerprint.table_count == 1
    assert fingerprint.table_cell_structure == [[2]]
