"""Unit tests for document integrity fingerprint comparison."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from docx import Document

from document_formatter.exceptions import IntegrityCheckError
from document_formatter.protection import (
    DocumentFingerprint,
    _assert_safe_failed_output,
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
        "relationship_file_hashes": {"word/_rels/document.xml.rels": "abc"},
        "media_files": [],
        "media_file_hashes": {},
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


def test_failed_output_is_not_deleted_without_allowed_directory(tmp_path: Path) -> None:
    source = tmp_path / "source.docx"
    output = tmp_path / "output.docx"
    doc = Document()
    doc.add_paragraph("source")
    doc.save(str(source))
    changed = Document()
    changed.add_paragraph("source")
    changed.add_paragraph("extra")
    changed.save(str(output))

    with pytest.raises(IntegrityCheckError):
        verify_output_integrity(source, output)

    assert output.exists()


def test_failed_output_is_deleted_inside_allowed_directory(tmp_path: Path) -> None:
    source = tmp_path / "source.docx"
    output_dir = tmp_path / "output"
    output_dir.mkdir()
    output = output_dir / "output.docx"
    doc = Document()
    doc.add_paragraph("source")
    doc.save(str(source))
    changed = Document()
    changed.add_paragraph("source")
    changed.add_paragraph("extra")
    changed.save(str(output))

    with pytest.raises(IntegrityCheckError):
        verify_output_integrity(
            source,
            output,
            delete_failed_output=True,
            allowed_output_dir=output_dir,
        )

    assert not output.exists()


def test_failed_output_cleanup_rejects_source_path(tmp_path: Path) -> None:
    source = tmp_path / "source.docx"
    doc = Document()
    doc.add_paragraph("source")
    doc.save(str(source))

    with pytest.raises(IntegrityCheckError, match="original"):
        _assert_safe_failed_output(source, source, tmp_path)

    assert source.exists()


def test_create_fingerprint_from_docx(tmp_path: Path) -> None:
    path = tmp_path / "doc.docx"
    doc = Document()
    doc.add_paragraph("body")
    doc.add_table(rows=1, cols=2)
    doc.save(str(path))

    fingerprint = create_document_fingerprint(path)

    assert fingerprint.file_name == "doc.docx"
    assert fingerprint.paragraph_count == 1
    assert fingerprint.table_count == 1
    assert fingerprint.table_cell_structure == [[2]]
    assert fingerprint.relationship_file_hashes


def test_relationship_content_change_is_detected_by_hash(tmp_path: Path) -> None:
    source = tmp_path / "source.docx"
    output = tmp_path / "output.docx"
    doc = Document()
    doc.add_paragraph("source")
    doc.save(str(source))

    with zipfile.ZipFile(source, "r") as original, zipfile.ZipFile(output, "w") as changed:
        styles_content = original.read("word/styles.xml")
        for info in original.infolist():
            content = original.read(info.filename)
            if info.filename == "word/_rels/document.xml.rels":
                content = content.replace(
                    b"Target=\"styles.xml\"",
                    b"Target=\"changed-styles.xml\"",
                    )
            changed.writestr(info, content)
        changed.writestr("word/changed-styles.xml", styles_content)

    report = compare_fingerprints(
        create_document_fingerprint(source),
        create_document_fingerprint(output),
    )

    assert report.passed is False
    assert any(diff.field == "relationship_file_hashes" for diff in report.differences)


def test_media_directory_zip_entry_is_not_counted_as_media_file(tmp_path: Path) -> None:
    source = tmp_path / "source.docx"
    with_directory = tmp_path / "with-directory.docx"
    doc = Document()
    doc.add_paragraph("source")
    doc.save(str(source))

    with zipfile.ZipFile(source, "r") as original, zipfile.ZipFile(
        with_directory,
        "w",
    ) as changed:
        for info in original.infolist():
            changed.writestr(info, original.read(info.filename))
        changed.writestr("word/media/", b"")

    source_fingerprint = create_document_fingerprint(source)
    directory_fingerprint = create_document_fingerprint(with_directory)

    assert directory_fingerprint.media_files == source_fingerprint.media_files
    assert directory_fingerprint.media_file_count == source_fingerprint.media_file_count
