"""Tests for local batch metadata storage."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pytest

from document_formatter.job_models import (
    BackupRecord,
    BatchJob,
    DocumentAsset,
    IntegrityProfile,
    JobStatus,
    TemplateVersion,
)
from document_formatter.metadata_store import MetadataStore


def test_batch_job_round_trips_through_sqlite(tmp_path: Path) -> None:
    store = MetadataStore(tmp_path / "metadata.sqlite3")
    job = BatchJob(batch_id="batch-1", status=JobStatus.PENDING, created_at=datetime.now())

    store.save_job(job)

    assert store.get_job("batch-1") == job


def test_schema_and_related_metadata_are_saved(tmp_path: Path) -> None:
    store = MetadataStore(tmp_path / "runtime" / "metadata.sqlite3", project_root=tmp_path)

    store.save_asset(DocumentAsset(asset_id="asset", relative_path="input/a.docx", sha256="a" * 64))
    store.save_backup(
        BackupRecord(
            backup_id="backup",
            batch_id="batch",
            source_asset_id="asset",
            relative_path="backup/a.docx",
        )
    )
    store.save_template_version(
        TemplateVersion(
            version_id="template",
            template_name="test",
            relative_path="templates/test.json",
            created_at=datetime.now(),
        )
    )
    store.save_integrity_profile(IntegrityProfile(profile_id="strict", name="strict"))

    assert store.schema_version() == 1


@pytest.mark.parametrize("path", ["../escape.docx", "/absolute.docx", ""])
def test_metadata_paths_must_stay_relative(tmp_path: Path, path: str) -> None:
    store = MetadataStore(tmp_path / "metadata.sqlite3")

    with pytest.raises(ValueError, match="project-relative"):
        store.save_asset(DocumentAsset(asset_id="asset", relative_path=path, sha256="a" * 64))
