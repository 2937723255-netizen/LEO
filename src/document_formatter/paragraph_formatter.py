"""Paragraph-level formatting helpers for body text."""

from __future__ import annotations

from dataclasses import dataclass

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.text.paragraph import Paragraph

from document_formatter.models import Alignment, ParagraphRule, RuleMode, TextRule
from document_formatter.text_formatter import TextFormatReport, format_run

_ALIGNMENT_MAP = {
    Alignment.LEFT: WD_ALIGN_PARAGRAPH.LEFT,
    Alignment.CENTER: WD_ALIGN_PARAGRAPH.CENTER,
    Alignment.RIGHT: WD_ALIGN_PARAGRAPH.RIGHT,
    Alignment.JUSTIFY: WD_ALIGN_PARAGRAPH.JUSTIFY,
}
_POINTS_PER_CHINESE_CHARACTER = 12


@dataclass
class ParagraphFormatReport:
    """Summary of paragraph and run formatting."""

    formatted_paragraphs: int = 0
    text: TextFormatReport | None = None


def format_paragraph(
    paragraph: Paragraph,
    text_rule: TextRule,
    paragraph_rule: ParagraphRule,
    report: ParagraphFormatReport | None = None,
) -> bool:
    """Apply safe formatting to an existing paragraph and its existing runs."""
    active_report = report or ParagraphFormatReport(text=TextFormatReport())
    if active_report.text is None:
        active_report.text = TextFormatReport()

    changed = False
    for run in paragraph.runs:
        changed = format_run(run, text_rule, active_report.text) or changed

    if _format_paragraph_properties(paragraph, paragraph_rule):
        active_report.formatted_paragraphs += 1
        changed = True
    return changed


def _format_paragraph_properties(paragraph: Paragraph, rule: ParagraphRule) -> bool:
    changed = False
    fmt = paragraph.paragraph_format

    if rule.alignment.mode is RuleMode.MODIFY and rule.alignment.value is not Alignment.AUTO:
        paragraph.alignment = _ALIGNMENT_MAP[rule.alignment.value]
        changed = True
    if rule.first_line_indent_chars.mode is RuleMode.MODIFY:
        indent_points = rule.first_line_indent_chars.value * _POINTS_PER_CHINESE_CHARACTER
        fmt.first_line_indent = Pt(indent_points)
        changed = True
    if rule.line_spacing.mode is RuleMode.MODIFY:
        fmt.line_spacing = rule.line_spacing.value
        changed = True
    if rule.space_before_pt.mode is RuleMode.MODIFY:
        fmt.space_before = Pt(rule.space_before_pt.value)
        changed = True
    if rule.space_after_pt.mode is RuleMode.MODIFY:
        fmt.space_after = Pt(rule.space_after_pt.value)
        changed = True
    return changed
