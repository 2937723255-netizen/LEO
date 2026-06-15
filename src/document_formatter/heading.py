"""Heading recognition and safe heading formatting."""

from __future__ import annotations

import re
from enum import StrEnum
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from pydantic import BaseModel, ConfigDict, Field

from document_formatter.models import Alignment, HeadingRule, RuleMode

_ALIGNMENT_MAP = {
    Alignment.LEFT: WD_ALIGN_PARAGRAPH.LEFT,
    Alignment.CENTER: WD_ALIGN_PARAGRAPH.CENTER,
    Alignment.RIGHT: WD_ALIGN_PARAGRAPH.RIGHT,
    Alignment.JUSTIFY: WD_ALIGN_PARAGRAPH.JUSTIFY,
}
_BUILT_IN_NUMBER_PATTERNS = (
    re.compile(r"^[一二三四五六七八九十百千万]+、\s*\S+"),
    re.compile(r"^（[一二三四五六七八九十百千万]+）\s*\S+"),
    re.compile(r"^\d+[.、]\s*\S+"),
    re.compile(r"^\d+(?:\.\d+){1,}\s*\S+"),
)
_TOC_STYLE_PREFIXES = ("toc", "目录")


class HeadingBasis(StrEnum):
    """Reason a paragraph was identified as a heading."""

    WORD_STYLE = "word_style"
    CUSTOM_STYLE = "custom_style"
    NUMBERING = "numbering"
    CUSTOM_REGEX = "custom_regex"
    KEYWORD = "keyword"


class HeadingRecognitionResult(BaseModel):
    """JSON-friendly heading recognition result for display before formatting."""

    model_config = ConfigDict(extra="forbid")

    paragraph_index: int
    text: str
    style_name: str
    basis: HeadingBasis
    evidence: str
    confidence: str = "high"
    skipped: bool = False
    skip_reason: str = ""


class HeadingFormatReport(BaseModel):
    """Summary of heading formatting work."""

    model_config = ConfigDict(extra="forbid")

    formatted_headings: int = 0
    skipped_headings: int = 0
    skipped_reasons: list[str] = Field(default_factory=list)


def identify_headings(
    paragraphs: list[Paragraph],
    rule: HeadingRule,
) -> list[HeadingRecognitionResult]:
    """Identify headings without modifying paragraphs."""
    if rule.enabled.mode is RuleMode.MODIFY and not rule.enabled.value:
        return []
    results: list[HeadingRecognitionResult] = []
    for index, paragraph in enumerate(paragraphs):
        result = identify_heading(paragraph, index, rule)
        if result is not None and not result.skipped:
            results.append(result)
    return results


def identify_heading(
    paragraph: Paragraph,
    paragraph_index: int,
    rule: HeadingRule,
) -> HeadingRecognitionResult | None:
    """Return a heading recognition result for one paragraph, or None."""
    text = paragraph.text.strip()
    style_name = paragraph.style.name if paragraph.style is not None else ""
    if not text or len(text) > rule.max_heading_length.value:
        return None
    if _is_toc_paragraph(paragraph, style_name):
        return HeadingRecognitionResult(
            paragraph_index=paragraph_index,
            text=text,
            style_name=style_name,
            basis=HeadingBasis.WORD_STYLE,
            evidence="table of contents paragraph",
            skipped=True,
            skip_reason="目录段落默认不作为正文标题处理",
        )
    if rule.detect_by_word_style.value and _is_builtin_heading_style(style_name):
        return _result(paragraph_index, text, style_name, HeadingBasis.WORD_STYLE, style_name)
    if style_name in rule.custom_style_names.value:
        return _result(paragraph_index, text, style_name, HeadingBasis.CUSTOM_STYLE, style_name)
    if rule.detect_by_numbering.value:
        numbering_evidence = _match_numbering(text)
        if numbering_evidence is not None:
            return _result(
                paragraph_index,
                text,
                style_name,
                HeadingBasis.NUMBERING,
                numbering_evidence,
            )
    for pattern in rule.custom_regex_patterns.value:
        if re.search(pattern, text):
            return _result(paragraph_index, text, style_name, HeadingBasis.CUSTOM_REGEX, pattern)
    for keyword in rule.keywords.value:
        if text == keyword or text.startswith(f"{keyword}：") or text.startswith(f"{keyword}:"):
            return _result(paragraph_index, text, style_name, HeadingBasis.KEYWORD, keyword)
    return None


def format_heading(
    paragraph: Paragraph,
    rule: HeadingRule,
    recognition: HeadingRecognitionResult,
    report: HeadingFormatReport | None = None,
) -> bool:
    """Apply heading format to an existing paragraph without changing heading text."""
    active_report = report or HeadingFormatReport()
    if recognition.skipped or _is_toc_paragraph(paragraph, recognition.style_name):
        active_report.skipped_headings += 1
        active_report.skipped_reasons.append("skipped protected heading paragraph")
        return False

    changed = False
    if rule.font.mode is RuleMode.MODIFY:
        for run in paragraph.runs:
            if run.text:
                _set_heading_run_font(run, rule.font.value)
                changed = True
    if rule.font_size_pt.mode is RuleMode.MODIFY:
        for run in paragraph.runs:
            if run.text:
                run.font.size = Pt(rule.font_size_pt.value)
                changed = True
    if rule.bold.mode is RuleMode.MODIFY:
        for run in paragraph.runs:
            if run.text:
                run.bold = rule.bold.value
                changed = True
    if rule.alignment.mode is RuleMode.MODIFY and rule.alignment.value is not Alignment.AUTO:
        paragraph.alignment = _ALIGNMENT_MAP[rule.alignment.value]
        changed = True
    if rule.space_before_pt.mode is RuleMode.MODIFY:
        paragraph.paragraph_format.space_before = Pt(rule.space_before_pt.value)
        changed = True
    if rule.space_after_pt.mode is RuleMode.MODIFY:
        paragraph.paragraph_format.space_after = Pt(rule.space_after_pt.value)
        changed = True
    if changed:
        active_report.formatted_headings += 1
    return changed


def _result(
    paragraph_index: int,
    text: str,
    style_name: str,
    basis: HeadingBasis,
    evidence: str,
) -> HeadingRecognitionResult:
    return HeadingRecognitionResult(
        paragraph_index=paragraph_index,
        text=text,
        style_name=style_name,
        basis=basis,
        evidence=evidence,
    )


def _is_builtin_heading_style(style_name: str) -> bool:
    normalized = style_name.strip().lower()
    return normalized.startswith("heading ") or normalized.startswith("标题 ")


def _is_toc_paragraph(paragraph: Paragraph, style_name: str) -> bool:
    normalized_style = style_name.strip().lower()
    if normalized_style.startswith(_TOC_STYLE_PREFIXES):
        return True
    xml = paragraph._p.xml
    return " TOC " in xml or "<w:instrText>TOC" in xml or 'w:instr="TOC' in xml


def _match_numbering(text: str) -> str | None:
    for pattern in _BUILT_IN_NUMBER_PATTERNS:
        if pattern.match(text):
            return pattern.pattern
    return None


def _set_heading_run_font(run: Any, font_name: str) -> None:
    run.font.name = font_name
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = r_pr._add_rFonts()
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)
    r_fonts.set(qn("w:eastAsia"), font_name)
    r_fonts.set(qn("w:cs"), font_name)
