"""Tests for safe local report output."""

from __future__ import annotations

from document_formatter.report_generator import _safe_csv_value


def test_csv_formula_values_are_escaped() -> None:
    assert _safe_csv_value("=SUM(A1:A2)") == "'=SUM(A1:A2)"
    assert _safe_csv_value("@danger") == "'@danger"
