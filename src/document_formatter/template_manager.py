"""Loading, saving, and validating personal formatting templates."""

from __future__ import annotations

import json
import re
import shutil
from pathlib import Path

from pydantic import ValidationError

from document_formatter.exceptions import TemplateError
from document_formatter.models import FormatTemplate

_SAFE_FILENAME_PATTERN = re.compile(r"[^A-Za-z0-9._\-\u4e00-\u9fff]+")


class TemplateManager:
    """Manage JSON template files inside one trusted template directory."""

    def __init__(self, template_dir: Path) -> None:
        self.template_dir = template_dir.resolve()
        self.template_dir.mkdir(parents=True, exist_ok=True)

    def save(self, template: FormatTemplate) -> Path:
        """Save a template as UTF-8 JSON and return the resolved path."""
        file_path = self._path_for_template_name(template.name)
        payload = template.model_dump(mode="json")
        file_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        return file_path

    def load(self, filename: str) -> FormatTemplate:
        """Load and validate a template JSON file by safe filename."""
        file_path = self._safe_child_path(filename)
        try:
            raw_data = json.loads(file_path.read_text(encoding="utf-8"))
            return FormatTemplate.model_validate(raw_data)
        except FileNotFoundError as exc:
            msg = f"template file does not exist: {filename}"
            raise TemplateError(msg) from exc
        except json.JSONDecodeError as exc:
            msg = f"template file is not valid JSON: {filename}"
            raise TemplateError(msg) from exc
        except ValidationError as exc:
            msg = f"template file failed validation: {filename}"
            raise TemplateError(msg) from exc

    def delete(self, filename: str) -> Path:
        """Back up a template before deleting it from the trusted directory."""
        file_path = self._safe_child_path(filename)
        if not file_path.exists():
            msg = f"template file does not exist: {filename}"
            raise TemplateError(msg)
        history_dir = self.template_dir / ".history"
        history_dir.mkdir(exist_ok=True)
        backup = history_dir / f"{file_path.stem}.deleted.json"
        index = 1
        while backup.exists():
            backup = history_dir / f"{file_path.stem}.deleted({index}).json"
            index += 1
        shutil.copy2(file_path, backup)
        file_path.unlink()
        return backup

    def _path_for_template_name(self, template_name: str) -> Path:
        template = FormatTemplate(name=template_name)
        filename = self._filename_from_template_name(template.name)
        return self._safe_child_path(filename)

    def _filename_from_template_name(self, template_name: str) -> str:
        safe_stem = _SAFE_FILENAME_PATTERN.sub("_", template_name.strip()).strip("._ ")
        if not safe_stem:
            msg = "template name cannot be converted to a safe filename"
            raise TemplateError(msg)
        return f"{safe_stem}.json"

    def _safe_child_path(self, filename: str) -> Path:
        candidate = Path(filename)
        if candidate.is_absolute() or any(part == ".." for part in candidate.parts):
            msg = "template path must stay inside the template directory"
            raise TemplateError(msg)
        if candidate.name != filename:
            msg = "template filename cannot contain directory separators"
            raise TemplateError(msg)
        resolved = (self.template_dir / candidate).resolve()
        try:
            resolved.relative_to(self.template_dir)
        except ValueError as exc:
            msg = "template path escapes the template directory"
            raise TemplateError(msg) from exc
        return resolved
