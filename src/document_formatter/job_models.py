"""Local metadata models for offline batch history and recovery."""

from __future__ import annotations

from datetime import datetime
from enum import StrEnum

from pydantic import BaseModel, ConfigDict


class JobStatus(StrEnum):
    """Persisted batch lifecycle states."""

    PENDING = "pending"
    RUNNING = "running"
    COMPLETED = "completed"
    FAILED = "failed"


class DocumentAsset(BaseModel):
    """A locally controlled input or output document record."""

    model_config = ConfigDict(extra="forbid")
    asset_id: str
    relative_path: str
    sha256: str


class BatchJob(BaseModel):
    """A recoverable local batch job summary."""

    model_config = ConfigDict(extra="forbid")
    batch_id: str
    status: JobStatus
    created_at: datetime
    template_version_id: str | None = None


class BackupRecord(BaseModel):
    """An immutable backup associated with one input asset."""

    model_config = ConfigDict(extra="forbid")
    backup_id: str
    batch_id: str
    source_asset_id: str
    relative_path: str


class TemplateVersion(BaseModel):
    """One saved version of a personal formatting template."""

    model_config = ConfigDict(extra="forbid")
    version_id: str
    template_name: str
    relative_path: str
    created_at: datetime


class IntegrityProfile(BaseModel):
    """Named integrity profile selected for an offline batch."""

    model_config = ConfigDict(extra="forbid")
    profile_id: str
    name: str
    strict: bool = True
