"""SQLite repository for local-only batch metadata."""

from __future__ import annotations

import sqlite3
from pathlib import Path

from document_formatter.job_models import (
    BackupRecord,
    BatchJob,
    DocumentAsset,
    IntegrityProfile,
    JobStatus,
    TemplateVersion,
)

SCHEMA_VERSION = 1


class MetadataStore:
    """Persist batch summaries without storing absolute user paths."""

    def __init__(self, database_path: Path, project_root: Path | None = None) -> None:
        self.database_path = database_path.resolve()
        self.project_root = (project_root or self.database_path.parent).resolve()
        self.database_path.relative_to(self.project_root)
        self.database_path.parent.mkdir(parents=True, exist_ok=True)
        with self._connect() as connection:
            connection.execute(
                "CREATE TABLE IF NOT EXISTS schema_version (version INTEGER NOT NULL)"
            )
            if connection.execute("SELECT COUNT(*) FROM schema_version").fetchone()[0] == 0:
                connection.execute("INSERT INTO schema_version VALUES (?)", (SCHEMA_VERSION,))
            connection.execute(
                """CREATE TABLE IF NOT EXISTS batch_jobs (
                batch_id TEXT PRIMARY KEY, status TEXT NOT NULL, created_at TEXT NOT NULL,
                template_version_id TEXT)"""
            )
            connection.execute(
                "CREATE TABLE IF NOT EXISTS document_assets "
                "(asset_id TEXT PRIMARY KEY, relative_path TEXT NOT NULL, sha256 TEXT NOT NULL)"
            )
            connection.execute(
                "CREATE TABLE IF NOT EXISTS backup_records "
                "(backup_id TEXT PRIMARY KEY, batch_id TEXT NOT NULL, "
                "source_asset_id TEXT NOT NULL, "
                "relative_path TEXT NOT NULL)"
            )
            connection.execute(
                "CREATE TABLE IF NOT EXISTS template_versions "
                "(version_id TEXT PRIMARY KEY, template_name TEXT NOT NULL, "
                "relative_path TEXT NOT NULL, "
                "created_at TEXT NOT NULL)"
            )
            connection.execute(
                "CREATE TABLE IF NOT EXISTS integrity_profiles "
                "(profile_id TEXT PRIMARY KEY, name TEXT NOT NULL, strict INTEGER NOT NULL)"
            )

    def save_job(self, job: BatchJob) -> None:
        with self._connect() as connection:
            connection.execute(
                "INSERT OR REPLACE INTO batch_jobs VALUES (?, ?, ?, ?)",
                (
                    job.batch_id,
                    job.status.value,
                    job.created_at.isoformat(),
                    job.template_version_id,
                ),
            )

    def get_job(self, batch_id: str) -> BatchJob | None:
        with self._connect() as connection:
            row = connection.execute(
                "SELECT batch_id, status, created_at, template_version_id "
                "FROM batch_jobs WHERE batch_id = ?",
                (batch_id,),
            ).fetchone()
        if row is None:
            return None
        return BatchJob(
            batch_id=row[0],
            status=JobStatus(row[1]),
            created_at=row[2],
            template_version_id=row[3],
        )

    def save_asset(self, asset: DocumentAsset) -> None:
        self._validate_relative_path(asset.relative_path)
        self._save_record(
            "INSERT OR REPLACE INTO document_assets VALUES (?, ?, ?)",
            (asset.asset_id, asset.relative_path, asset.sha256),
        )

    def save_backup(self, backup: BackupRecord) -> None:
        self._validate_relative_path(backup.relative_path)
        self._save_record(
            "INSERT OR REPLACE INTO backup_records VALUES (?, ?, ?, ?)",
            (backup.backup_id, backup.batch_id, backup.source_asset_id, backup.relative_path),
        )

    def save_template_version(self, version: TemplateVersion) -> None:
        self._validate_relative_path(version.relative_path)
        self._save_record(
            "INSERT OR REPLACE INTO template_versions VALUES (?, ?, ?, ?)",
            (
                version.version_id,
                version.template_name,
                version.relative_path,
                version.created_at.isoformat(),
            ),
        )

    def save_integrity_profile(self, profile: IntegrityProfile) -> None:
        self._save_record(
            "INSERT OR REPLACE INTO integrity_profiles VALUES (?, ?, ?)",
            (profile.profile_id, profile.name, int(profile.strict)),
        )

    def schema_version(self) -> int:
        with self._connect() as connection:
            return int(connection.execute("SELECT version FROM schema_version").fetchone()[0])

    def _save_record(self, statement: str, values: tuple[object, ...]) -> None:
        with self._connect() as connection:
            connection.execute(statement, values)

    def _validate_relative_path(self, value: str) -> None:
        path = Path(value)
        if path.is_absolute() or path.anchor or ".." in path.parts or not value:
            raise ValueError("metadata paths must be non-empty project-relative paths")

    def _connect(self) -> sqlite3.Connection:
        return sqlite3.connect(self.database_path)
