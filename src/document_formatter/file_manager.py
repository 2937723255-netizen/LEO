"""Safe local file, backup, output, and batch-status utilities."""

from __future__ import annotations

import os
import re
import shutil
import tempfile
import zipfile
from collections.abc import Callable, Iterable
from enum import StrEnum
from pathlib import Path

from pydantic import BaseModel, ConfigDict, Field

from document_formatter.exceptions import BackupError, FileValidationError, OutputPathError

DOCX_SUFFIX = ".docx"
DEFAULT_OUTPUT_SUFFIX = "_已调整"
MAX_DOCX_COMPRESSED_BYTES = 50 * 1024 * 1024
MAX_DOCX_UNCOMPRESSED_BYTES = 250 * 1024 * 1024
MAX_DOCX_MEMBERS = 10_000
MAX_DOCX_COMPRESSION_RATIO = 100
_OLE_COMPOUND_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_SAFE_FILENAME_PATTERN = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')


class FileStatus(StrEnum):
    """Per-file batch processing status."""

    PENDING = "pending"
    SKIPPED = "skipped"
    READY = "ready"
    FAILED = "failed"


class BatchFileStatus(BaseModel):
    """Structured state for one file in a batch operation."""

    model_config = ConfigDict(extra="forbid")

    source_path: str
    status: FileStatus
    message: str = ""
    backup_path: str | None = None
    output_path: str | None = None


class BatchFileResult(BaseModel):
    """Structured state for a full batch preparation operation."""

    model_config = ConfigDict(extra="forbid")

    files: list[BatchFileStatus] = Field(default_factory=list)


def safe_filename(filename: str, fallback: str = "document") -> str:
    """Return a Windows-safe filename without path separators."""
    name = Path(filename).name.strip()
    name = _SAFE_FILENAME_PATTERN.sub("_", name).strip(" ._")
    return name or fallback


def validate_docx_file(path: Path) -> Path:
    """Validate that a path points to a readable, non-temporary, healthy `.docx` file."""
    _reject_path_traversal(path)
    resolved = path.resolve(strict=False)
    if resolved.name.startswith("~$"):
        msg = "Word temporary files starting with ~$ are skipped"
        raise FileValidationError(msg)
    if not resolved.exists():
        msg = f"file does not exist: {resolved}"
        raise FileValidationError(msg)
    if not resolved.is_file():
        msg = f"path is not a file: {resolved}"
        raise FileValidationError(msg)
    if resolved.suffix.lower() != DOCX_SUFFIX:
        msg = "only .docx files are supported"
        raise FileValidationError(msg)
    if not os.access(resolved, os.R_OK):
        msg = f"file is not readable: {resolved}"
        raise FileValidationError(msg)
    _validate_zip_structure(resolved)
    return resolved


def create_backup(source_path: Path, backup_dir: Path) -> Path:
    """Copy a source document into the backup directory without overwriting existing backups."""
    source = validate_docx_file(source_path)
    backup_root = _ensure_directory(backup_dir, BackupError)
    backup_path = unique_path(backup_root / source.name)
    try:
        shutil.copy2(source, backup_path)
    except OSError as exc:
        msg = f"failed to create backup for {source}"
        raise BackupError(msg) from exc
    return backup_path


def generate_output_path(
    source_path: Path,
    output_dir: Path,
    suffix: str = DEFAULT_OUTPUT_SUFFIX,
) -> Path:
    """Create a safe, unique output path that can never equal the source path."""
    source = validate_docx_file(source_path)
    output_root = _ensure_directory(output_dir, OutputPathError)
    stem = safe_filename(source.stem)
    candidate = output_root / f"{stem}{suffix}{source.suffix}"
    candidate = unique_path(candidate)
    if candidate.resolve(strict=False) == source.resolve(strict=False):
        msg = "output path must not be the original file path"
        raise OutputPathError(msg)
    return candidate


def unique_path(path: Path) -> Path:
    """Return `path` or an automatically numbered sibling if it already exists."""
    _reject_path_traversal(path)
    candidate = path.resolve(strict=False)
    if not candidate.exists():
        return candidate
    parent = candidate.parent
    stem = candidate.stem
    suffix = candidate.suffix
    index = 1
    while True:
        numbered = parent / f"{stem}({index}){suffix}"
        if not numbered.exists():
            return numbered.resolve(strict=False)
        index += 1


def write_output_atomically(output_path: Path, writer: Callable[[Path], None]) -> Path:
    """Write an output file through a temporary sibling and atomically replace the target."""
    _reject_path_traversal(output_path)
    target = output_path.resolve(strict=False)
    _ensure_directory(target.parent, OutputPathError)
    temp_name = ""
    try:
        with tempfile.NamedTemporaryFile(
            prefix=f".{target.stem}.",
            suffix=".tmp",
            dir=target.parent,
            delete=False,
        ) as temp_file:
            temp_name = temp_file.name
        temp_path = Path(temp_name)
        writer(temp_path)
        os.replace(temp_path, target)
    except OSError as exc:
        if temp_name:
            Path(temp_name).unlink(missing_ok=True)
        msg = f"failed to write output file: {target}"
        raise OutputPathError(msg) from exc
    except Exception:
        if temp_name:
            Path(temp_name).unlink(missing_ok=True)
        raise
    return target


def prepare_batch_files(
    source_paths: Iterable[Path],
    backup_dir: Path,
    output_dir: Path,
) -> BatchFileResult:
    """Validate, back up, and allocate output paths while isolating per-file failures."""
    statuses: list[BatchFileStatus] = []
    for source_path in source_paths:
        try:
            resolved = validate_docx_file(source_path)
            backup_path = create_backup(resolved, backup_dir)
            output_path = generate_output_path(resolved, output_dir)
            statuses.append(
                BatchFileStatus(
                    source_path=str(resolved),
                    status=FileStatus.READY,
                    message="ready",
                    backup_path=str(backup_path),
                    output_path=str(output_path),
                )
            )
        except FileValidationError as exc:
            status = (
                FileStatus.SKIPPED
                if Path(source_path).name.startswith("~$")
                else FileStatus.FAILED
            )
            statuses.append(
                BatchFileStatus(source_path=str(source_path), status=status, message=str(exc))
            )
        except (BackupError, OutputPathError) as exc:
            statuses.append(
                BatchFileStatus(
                    source_path=str(source_path),
                    status=FileStatus.FAILED,
                    message=str(exc),
                )
            )
    return BatchFileResult(files=statuses)


def report_path_for_batch(reports_dir: Path, report_stem: str = "处理报告") -> Path:
    """Return a unique JSON report path inside the reports directory."""
    reports_root = _ensure_directory(reports_dir, OutputPathError)
    return unique_path(reports_root / f"{safe_filename(report_stem)}.json")


def _validate_zip_structure(path: Path) -> None:
    try:
        with path.open("rb") as file:
            signature = file.read(len(_OLE_COMPOUND_SIGNATURE))
        if signature == _OLE_COMPOUND_SIGNATURE:
            msg = "file appears to be an encrypted Office document and cannot be processed"
            raise FileValidationError(msg)
        with zipfile.ZipFile(path) as archive:
            if path.stat().st_size > MAX_DOCX_COMPRESSED_BYTES:
                msg = "docx package exceeds the local upload size limit"
                raise FileValidationError(msg)
            members = archive.infolist()
            if len(members) > MAX_DOCX_MEMBERS:
                msg = "docx package contains too many parts"
                raise FileValidationError(msg)
            total_size = 0
            names: set[str] = set()
            for member in members:
                unsafe_name = member.filename.startswith(("/", "\\")) or ".." in Path(
                    member.filename
                ).parts
                if member.filename in names or unsafe_name:
                    msg = "docx package contains an unsafe or duplicate part name"
                    raise FileValidationError(msg)
                names.add(member.filename)
                total_size += member.file_size
                if total_size > MAX_DOCX_UNCOMPRESSED_BYTES:
                    msg = "docx package expands beyond the local safety limit"
                    raise FileValidationError(msg)
                if (
                    member.compress_size
                    and member.file_size / member.compress_size > MAX_DOCX_COMPRESSION_RATIO
                ):
                    msg = "docx package has an unsafe compression ratio"
                    raise FileValidationError(msg)
            broken_member = archive.testzip()
            if broken_member is not None:
                msg = f"docx zip structure is damaged at member: {broken_member}"
                raise FileValidationError(msg)
            if "[Content_Types].xml" not in archive.namelist():
                msg = "docx package is missing [Content_Types].xml"
                raise FileValidationError(msg)
            if (
                "word/document.xml" not in archive.namelist()
                or "_rels/.rels" not in archive.namelist()
            ):
                msg = "docx package is missing required OOXML structure"
                raise FileValidationError(msg)
    except zipfile.BadZipFile as exc:
        msg = "docx zip structure is damaged or unsupported"
        raise FileValidationError(msg) from exc
    except OSError as exc:
        msg = f"file is not readable: {path}"
        raise FileValidationError(msg) from exc


def _ensure_directory(path: Path, error_type: type[BackupError] | type[OutputPathError]) -> Path:
    _reject_path_traversal(path)
    resolved = path.resolve(strict=False)
    try:
        resolved.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        msg = f"failed to prepare directory: {resolved}"
        raise error_type(msg) from exc
    if not resolved.is_dir():
        msg = f"path is not a directory: {resolved}"
        raise error_type(msg)
    if not os.access(resolved, os.W_OK):
        msg = f"directory is not writable: {resolved}"
        raise error_type(msg)
    return resolved


def _reject_path_traversal(path: Path) -> None:
    if any(part == ".." for part in path.parts):
        msg = "path traversal is not allowed"
        raise FileValidationError(msg)
