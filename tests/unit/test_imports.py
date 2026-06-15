"""Import smoke tests for the initialized project package."""

from __future__ import annotations

from document_formatter import __version__
from document_formatter.models import FormatTemplate


def test_package_imports() -> None:
    """The package and baseline model should be importable."""
    template = FormatTemplate()

    assert __version__ == "0.1.0"
    assert template.name == "默认模板"
