"""Pydantic models for formatting templates, processing options, and reports."""

from __future__ import annotations

from pydantic import BaseModel, Field


class FormatTemplate(BaseModel):
    """Basic user format template definition used by the first project skeleton."""

    name: str = Field(default="默认模板", min_length=1)
    body_font: str = "宋体"
    body_font_size_pt: float = 12.0
    table_font: str = "宋体"
    table_font_size_pt: float = 10.5
