"""Tests for safe file validation, backup, and output management."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from docx import Document

from document_formatter.exceptions import BackupError, FileValidationError, OutputPathError
from document_formatter.file_manager import (
    FileStatus,
    create_backup,
    generate_output_path,
    prepare_batch_files,
    safe_filename,
    unique_path,
    validate_docx_file,
    write_output_atomically,
)


def _create_docx(path: Path, text: str = "hello") -> Path:
    document = Document()
    document.add_paragraph(text)
    document.save(str(path))
    return path


def test_validate_normal_docx(tmp_path: Path) -> None:
    source = _create_docx(tmp_path / "normal.docx")

    assert validate_docx_file(source) == source.resolve()


def test_validate_skips_word_temporary_file(tmp_path: Path) -> None:
    source = _create_docx(tmp_path / "~$temp.docx")

    with pytest.raises(FileValidationError, match="temporary"):
        validate_docx_file(source)


def test_validate_rejects_non_docx_file(tmp_path: Path) -> None:
    source = tmp_path / "note.txt"
    source.write_text("text", encoding="utf-8")

    with pytest.raises(FileValidationError, match=".docx"):
        validate_docx_file(source)


def test_validate_rejects_missing_file(tmp_path: Path) -> None:
    with pytest.raises(FileValidationError, match="does not exist"):
        validate_docx_file(tmp_path / "missing.docx")


def test_validate_rejects_path_traversal() -> None:
    with pytest.raises(FileValidationError, match="traversal"):
        validate_docx_file(Path("..") / "escape.docx")


def test_validate_rejects_damaged_docx(tmp_path: Path) -> None:
    source = tmp_path / "bad.docx"
    source.write_bytes(b"not a zip")

    with pytest.raises(FileValidationError, match="zip structure"):
        validate_docx_file(source)


def test_validate_rejects_docx_with_unsafe_package_member(tmp_path: Path) -> None:
    source = tmp_path / "unsafe.docx"
    with zipfile.ZipFile(source, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
        archive.writestr("_rels/.rels", "<Relationships/>")
        archive.writestr("word/document.xml", "<document/>")
        archive.writestr("../escape.xml", "unsafe")

    with pytest.raises(FileValidationError, match="unsafe"):
        validate_docx_file(source)


def test_validate_reports_suspected_encrypted_docx(tmp_path: Path) -> None:
    source = tmp_path / "encrypted.docx"
    source.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"rest")

    with pytest.raises(FileValidationError, match="encrypted"):
        validate_docx_file(source)


def test_safe_filename_removes_unsafe_characters() -> None:
    assert safe_filename("../坏:name?.docx") == "坏_name_.docx"


def test_unique_output_path_adds_number_for_duplicates(tmp_path: Path) -> None:
    source = _create_docx(tmp_path / "sample.docx")
    output_dir = tmp_path / "output"
    output_dir.mkdir()
    existing = output_dir / "sample_已调整.docx"
    existing.write_text("occupied", encoding="utf-8")

    output_path = generate_output_path(source, output_dir)

    assert output_path.name == "sample_已调整(1).docx"


def test_unique_path_adds_number(tmp_path: Path) -> None:
    existing = tmp_path / "file.docx"
    existing.write_text("occupied", encoding="utf-8")

    assert unique_path(existing).name == "file(1).docx"


def test_create_backup_copies_file(tmp_path: Path) -> None:
    source = _create_docx(tmp_path / "source.docx")
    backup_path = create_backup(source, tmp_path / "backup")

    assert backup_path.exists()
    assert backup_path.name == "source.docx"


def test_create_backup_wraps_copy_failure(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    source = _create_docx(tmp_path / "source.docx")

    def fail_copy(_source: Path, _target: Path) -> None:
        raise OSError("copy failed")

    monkeypatch.setattr("document_formatter.file_manager.shutil.copy2", fail_copy)

    with pytest.raises(BackupError):
        create_backup(source, tmp_path / "backup")


def test_atomic_write_cleans_temp_file_on_failure(tmp_path: Path) -> None:
    target = tmp_path / "output.docx"

    def fail_writer(temp_path: Path) -> None:
        temp_path.write_text("partial", encoding="utf-8")
        raise RuntimeError("write failed")

    with pytest.raises(RuntimeError, match="write failed"):
        write_output_atomically(target, fail_writer)

    assert not target.exists()
    assert list(tmp_path.glob(".*.tmp")) == []


def test_output_directory_without_permission_fails(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    output_dir = tmp_path / "output"
    output_dir.mkdir()
    monkeypatch.setattr("document_formatter.file_manager.os.access", lambda *_args: False)

    def write_ok(path: Path) -> None:
        path.write_text("ok", encoding="utf-8")

    with pytest.raises(OutputPathError, match="not writable"):
        write_output_atomically(output_dir / "result.docx", write_ok)


def test_batch_continues_after_single_file_failure(tmp_path: Path) -> None:
    good = _create_docx(tmp_path / "good.docx")
    bad = tmp_path / "bad.txt"
    bad.write_text("bad", encoding="utf-8")

    result = prepare_batch_files([bad, good], tmp_path / "backup", tmp_path / "output")

    assert [item.status for item in result.files] == [FileStatus.FAILED, FileStatus.READY]
    assert result.files[1].backup_path is not None
    assert result.files[1].output_path is not None
