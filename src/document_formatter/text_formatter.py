"""Run-level text formatting helpers for Word content."""

from __future__ import annotations

from dataclasses import dataclass, field

from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.run import Run

from document_formatter.models import RuleMode, TextRule


@dataclass
class TextFormatReport:
    """Summary of text formatting changes and skipped unsafe runs."""

    formatted_runs: int = 0
    skipped_runs: int = 0
    skipped_reasons: list[str] = field(default_factory=list)

    def record_skip(self, reason: str) -> None:
        """Record a skipped run with a short reason."""
        self.skipped_runs += 1
        self.skipped_reasons.append(reason)


def format_run(run: Run, rule: TextRule, report: TextFormatReport | None = None) -> bool:
    """Apply safe text formatting to one existing run without changing its text or XML children."""
    active_report = report or TextFormatReport()
    if _should_skip_run(run, rule, active_report):
        return False

    changed = False
    if rule.chinese_font.mode is RuleMode.MODIFY or rule.english_font.mode is RuleMode.MODIFY:
        chinese_font = (
            rule.chinese_font.value if rule.chinese_font.mode is RuleMode.MODIFY else None
        )
        english_font = (
            rule.english_font.value if rule.english_font.mode is RuleMode.MODIFY else None
        )
        _set_run_fonts(
            run,
            chinese_font=chinese_font,
            english_font=english_font,
        )
        changed = True
    if rule.font_size_pt.mode is RuleMode.MODIFY:
        run.font.size = Pt(rule.font_size_pt.value)
        changed = True
    if rule.font_color.mode is RuleMode.MODIFY:
        run.font.color.rgb = _parse_hex_color(rule.font_color.value)
        changed = True
    should_set_bold = not (
        rule.preserve_existing_bold.value and run.bold is True and rule.bold.value is False
    )
    if rule.bold.mode is RuleMode.MODIFY and should_set_bold:
        run.bold = rule.bold.value
        changed = True
    should_set_underline = not (
        rule.preserve_existing_underline.value
        and run.underline is True
        and rule.underline.value is False
    )
    if rule.underline.mode is RuleMode.MODIFY and should_set_underline:
        run.underline = rule.underline.value
        changed = True

    if changed:
        active_report.formatted_runs += 1
    return changed


def _should_skip_run(run: Run, rule: TextRule, report: TextFormatReport) -> bool:
    if rule.skip_blank_content.value and not run.text.strip():
        report.record_skip("blank run")
        return True
    if _has_unsafe_child(run):
        report.record_skip("run contains field, drawing, object, or other protected XML")
        return True
    return False


def _has_unsafe_child(run: Run) -> bool:
    unsafe_tags = {
        qn("w:fldChar"),
        qn("w:instrText"),
        qn("w:drawing"),
        qn("w:pict"),
        qn("w:object"),
        qn("w:footnoteReference"),
        qn("w:endnoteReference"),
    }
    return any(child.tag in unsafe_tags for child in run._r.iterchildren())


def _set_run_fonts(run: Run, chinese_font: str | None, english_font: str | None) -> None:
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = r_pr._add_rFonts()
    if english_font is not None:
        run.font.name = english_font
        r_fonts.set(qn("w:ascii"), english_font)
        r_fonts.set(qn("w:hAnsi"), english_font)
    if chinese_font is not None:
        r_fonts.set(qn("w:eastAsia"), chinese_font)
        r_fonts.set(qn("w:cs"), chinese_font)


def _parse_hex_color(value: str) -> RGBColor:
    normalized = value.strip().removeprefix("#")
    if len(normalized) != 6:
        msg = "font color must be a 6-digit hex value"
        raise ValueError(msg)
    return RGBColor.from_string(normalized.upper())
