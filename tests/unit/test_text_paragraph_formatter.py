"""Tests for safe text and paragraph formatting."""

from __future__ import annotations

import base64
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_UNDERLINE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from document_formatter.models import Alignment, FormatTemplate, RuleMode, RuleValue
from document_formatter.processor import (
    DocumentStructureSnapshot,
    format_body_text_and_paragraphs,
)

_ONE_PIXEL_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII="
)


def _template() -> FormatTemplate:
    template = FormatTemplate(name="格式测试")
    template.text.chinese_font = RuleValue(value="黑体")
    template.text.english_font = RuleValue(value="Arial")
    template.text.font_size_pt = RuleValue(value=14.0)
    template.text.font_color = RuleValue(value="#112233")
    template.text.bold = RuleValue(value=False)
    template.text.preserve_existing_bold = RuleValue(value=True)
    template.text.underline = RuleValue(value=False)
    template.text.preserve_existing_underline = RuleValue(value=True)
    template.paragraph.alignment = RuleValue(value=Alignment.CENTER)
    template.paragraph.first_line_indent_chars = RuleValue(value=2.0)
    template.paragraph.line_spacing = RuleValue(value=1.5)
    template.paragraph.space_before_pt = RuleValue(value=6.0)
    template.paragraph.space_after_pt = RuleValue(value=8.0)
    return template


def _add_hyperlink(paragraph: Any, url: str, text: str) -> str:
    part = paragraph.part
    rel_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rel_id)
    run = OxmlElement("w:r")
    text_node = OxmlElement("w:t")
    text_node.text = text
    run.append(text_node)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)
    return str(rel_id)


def _add_simple_field(paragraph: Any) -> None:
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.text = " PAGE "
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instruction)
    run._r.append(end)


def _create_image(path: Path) -> Path:
    path.write_bytes(base64.b64decode(_ONE_PIXEL_PNG))
    return path


def test_formats_multirun_mixed_language_and_paragraph_properties() -> None:
    document = Document()
    paragraph = document.add_paragraph()
    run_one = paragraph.add_run("中文 English")
    run_two = paragraph.add_run(" 第二段")
    run_two.font.size = Pt(9)
    run_two.font.name = "Courier New"

    before = DocumentStructureSnapshot.from_document(document)
    report = format_body_text_and_paragraphs(document, _template())
    after = DocumentStructureSnapshot.from_document(document)

    assert before == after
    assert paragraph.text == "中文 English 第二段"
    assert paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert paragraph.paragraph_format.line_spacing == 1.5
    assert paragraph.paragraph_format.space_before == Pt(6)
    assert paragraph.paragraph_format.space_after == Pt(8)
    assert run_one.font.size == Pt(14)
    assert run_two.font.size == Pt(14)
    assert run_one.font.color.rgb is not None
    assert str(run_one.font.color.rgb) == "112233"
    r_pr = run_one._r.rPr
    assert r_pr is not None
    r_fonts = r_pr.rFonts
    assert r_fonts is not None
    assert r_fonts.get(qn("w:eastAsia")) == "黑体"
    assert r_fonts.get(qn("w:ascii")) == "Arial"
    assert report.paragraph_report.formatted_paragraphs == 1


def test_preserves_existing_bold_and_underline_when_requested() -> None:
    document = Document()
    paragraph = document.add_paragraph()
    bold_run = paragraph.add_run("加粗")
    bold_run.bold = True
    underline_run = paragraph.add_run("下划线")
    underline_run.underline = True

    format_body_text_and_paragraphs(document, _template())

    assert bold_run.bold is True
    assert underline_run.underline is True


def test_keep_mode_does_not_change_text_attributes_or_paragraph_alignment() -> None:
    document = Document()
    paragraph = document.add_paragraph()
    run = paragraph.add_run("keep")
    run.bold = True
    run.underline = WD_UNDERLINE.SINGLE
    run.font.size = Pt(10)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    template = _template()
    template.text.font_size_pt.mode = RuleMode.KEEP
    template.text.bold.mode = RuleMode.KEEP
    template.text.underline.mode = RuleMode.KEEP
    template.paragraph.alignment.mode = RuleMode.KEEP

    format_body_text_and_paragraphs(document, template)

    assert run.font.size == Pt(10)
    assert run.bold is True
    assert run.underline == WD_UNDERLINE.SINGLE
    assert paragraph.alignment == WD_ALIGN_PARAGRAPH.RIGHT


def test_preserves_hyperlink_target_and_field_code() -> None:
    document = Document()
    paragraph = document.add_paragraph("正文")
    rel_id = _add_hyperlink(paragraph, "https://example.com/original", "链接")
    _add_simple_field(paragraph)
    before_xml = paragraph._p.xml
    before_target = paragraph.part.rels[rel_id].target_ref

    format_body_text_and_paragraphs(document, _template())

    assert paragraph.part.rels[rel_id].target_ref == before_target
    assert "PAGE" in paragraph._p.xml
    assert "https://example.com/original" not in paragraph._p.xml
    assert paragraph.text == "正文链接"
    assert "w:hyperlink" in paragraph._p.xml
    assert "w:fldChar" in paragraph._p.xml
    assert before_xml.count("w:hyperlink") == paragraph._p.xml.count("w:hyperlink")


def test_preserves_blank_paragraph_line_break_page_break_and_image(tmp_path: Path) -> None:
    document = Document()
    blank = document.add_paragraph()
    line_break = document.add_paragraph()
    run = line_break.add_run("第一行")
    run.add_break()
    run.add_text("第二行")
    page_break = document.add_paragraph()
    page_break.add_run().add_break(WD_BREAK.PAGE)
    image_paragraph = document.add_paragraph()
    image_paragraph.add_run().add_picture(str(_create_image(tmp_path / "pixel.png")))
    before = DocumentStructureSnapshot.from_document(document)
    before_image_xml = image_paragraph._p.xml

    report = format_body_text_and_paragraphs(document, _template())

    assert DocumentStructureSnapshot.from_document(document) == before
    assert blank.text == ""
    assert line_break.text == "第一行\n第二行"
    assert "w:br" in line_break._p.xml
    assert 'w:type="page"' in page_break._p.xml
    assert image_paragraph._p.xml == before_image_xml
    assert report.skipped_objects == ["paragraph contains image or protected object"]


def test_does_not_touch_headers_footers_tables_or_sections() -> None:
    document = Document()
    document.add_paragraph("正文")
    document.sections[0].header.paragraphs[0].text = "页眉"
    document.sections[0].footer.paragraphs[0].text = "页脚"
    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "表格"
    before = DocumentStructureSnapshot.from_document(document)

    format_body_text_and_paragraphs(document, _template())

    assert DocumentStructureSnapshot.from_document(document) == before
    assert document.sections[0].header.paragraphs[0].text == "页眉"
    assert document.sections[0].footer.paragraphs[0].text == "页脚"
    assert table.cell(0, 0).text == "表格"
