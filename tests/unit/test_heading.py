"""Tests for heading recognition and heading formatting."""

from __future__ import annotations

from typing import Any

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from document_formatter.heading import (
    HeadingBasis,
    format_heading,
    identify_heading,
    identify_headings,
)
from document_formatter.models import Alignment, FormatTemplate, RuleMode, RuleValue
from document_formatter.processor import DocumentStructureSnapshot, format_body_headings


def _template() -> FormatTemplate:
    template = FormatTemplate(name="标题测试")
    template.heading.font = RuleValue(value="黑体")
    template.heading.font_size_pt = RuleValue(value=16.0)
    template.heading.bold = RuleValue(value=True)
    template.heading.alignment = RuleValue(value=Alignment.CENTER)
    template.heading.space_before_pt = RuleValue(value=12.0)
    template.heading.space_after_pt = RuleValue(value=6.0)
    return template


def _add_toc_field(paragraph: Any) -> None:
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.text = ' TOC \\o "1-3" '
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instruction)
    run._r.append(end)


def test_identifies_builtin_word_heading_style() -> None:
    document = Document()
    paragraph = document.add_heading("内置标题", level=1)

    result = identify_heading(paragraph, 0, _template().heading)

    assert result is not None
    assert result.basis is HeadingBasis.WORD_STYLE
    assert result.evidence.lower().startswith("heading")


def test_identifies_custom_style_name() -> None:
    document = Document()
    styles = document.styles
    styles.add_style("我的标题样式", WD_STYLE_TYPE.PARAGRAPH)
    paragraph = document.add_paragraph("自定义样式标题", style="我的标题样式")
    template = _template()
    template.heading.detect_by_word_style = RuleValue(value=False)
    template.heading.detect_by_numbering = RuleValue(value=False)
    template.heading.custom_style_names = RuleValue(value=["我的标题样式"])

    result = identify_heading(paragraph, 0, template.heading)

    assert result is not None
    assert result.basis is HeadingBasis.CUSTOM_STYLE


def test_identifies_supported_numbering_formats() -> None:
    document = Document()
    texts = [
        "一、 总则",
        "二、 范围",
        "（一）工程概况",
        "（二）质量要求",
        "1. 总体要求",
        "1、资料",
        "1.1 子标题",
        "1.1.1 细目",
    ]
    paragraphs = [document.add_paragraph(text) for text in texts]

    results = identify_headings(paragraphs, _template().heading)

    assert [result.text for result in results] == texts
    assert all(result.basis is HeadingBasis.NUMBERING for result in results)


def test_does_not_identify_uncertain_body_text_empty_or_too_long_heading() -> None:
    document = Document()
    body = document.add_paragraph("正文中提到1.1公里，不是标题。")
    empty = document.add_paragraph("")
    long_heading = document.add_paragraph("一、" + "很长" * 80)

    assert identify_heading(body, 0, _template().heading) is None
    assert identify_heading(empty, 1, _template().heading) is None
    assert identify_heading(long_heading, 2, _template().heading) is None


def test_identifies_custom_regex_and_keyword_rules() -> None:
    document = Document()
    regex_paragraph = document.add_paragraph("第十二章 工程验收")
    keyword_paragraph = document.add_paragraph("监理结论：合格")
    template = _template()
    template.heading.detect_by_word_style = RuleValue(value=False)
    template.heading.detect_by_numbering = RuleValue(value=False)
    template.heading.custom_regex_patterns = RuleValue(
        value=[r"^第[一二三四五六七八九十百千万]+章"]
    )
    template.heading.keywords = RuleValue(value=["监理结论"])

    regex_result = identify_heading(regex_paragraph, 0, template.heading)
    keyword_result = identify_heading(keyword_paragraph, 1, template.heading)

    assert regex_result is not None
    assert regex_result.basis is HeadingBasis.CUSTOM_REGEX
    assert keyword_result is not None
    assert keyword_result.basis is HeadingBasis.KEYWORD


def test_toc_content_is_not_returned_as_heading_by_default() -> None:
    document = Document()
    paragraph = document.add_paragraph("目录标题")
    _add_toc_field(paragraph)

    result = identify_heading(paragraph, 0, _template().heading)
    results = identify_headings([paragraph], _template().heading)

    assert result is not None
    assert result.skipped is True
    assert results == []


def test_heading_format_changes_only_requested_properties_and_keeps_numbering() -> None:
    document = Document()
    paragraph = document.add_paragraph()
    run = paragraph.add_run("1.1 原编号标题")
    before_text = paragraph.text
    template = _template()
    template.heading.bold.mode = RuleMode.KEEP
    result = identify_heading(paragraph, 0, template.heading)
    assert result is not None

    changed = format_heading(paragraph, template.heading, result)

    assert changed is True
    assert paragraph.text == before_text
    assert run.bold is None
    assert run.font.size == Pt(16)
    assert paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER


def test_format_body_headings_preserves_document_structure() -> None:
    document = Document()
    document.add_paragraph("一、 标题")
    document.add_paragraph("普通正文")
    document.add_table(rows=1, cols=1)
    before = DocumentStructureSnapshot.from_document(document)

    report = format_body_headings(document, _template())

    assert DocumentStructureSnapshot.from_document(document) == before
    assert report.heading_report.formatted_headings == 1
