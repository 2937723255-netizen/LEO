"""Tests for table formatting and safe table cell cleanup."""

from __future__ import annotations

import base64
from pathlib import Path
from typing import Any

import pytest
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from document_formatter.exceptions import FormattingSafetyError
from document_formatter.models import (
    Alignment,
    FormatTemplate,
    RuleMode,
    RuleValue,
    VerticalAlignment,
)
from document_formatter.table_formatter import TableStructureSnapshot, format_document_tables

_ONE_PIXEL_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII="
)


def _template(*, tail_enabled: bool = False) -> FormatTemplate:
    template = FormatTemplate(name="表格测试")
    template.table.font = RuleValue(value="黑体")
    template.table.font_size_pt = RuleValue(value=11.0)
    template.table.horizontal_alignment = RuleValue(value=Alignment.CENTER)
    template.table.vertical_alignment = RuleValue(value=VerticalAlignment.CENTER)
    template.table.process_nested_tables = RuleValue(value=True)
    template.table_tail.enabled = RuleValue(value=tail_enabled)
    return template


def _add_hyperlink(paragraph: Any, url: str, text: str) -> str:
    rel_id = paragraph.part.relate_to(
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


def _create_image(path: Path) -> Path:
    path.write_bytes(base64.b64decode(_ONE_PIXEL_PNG))
    return path


def test_formats_plain_table_text_alignment_and_vertical_alignment() -> None:
    document = Document()
    table = document.add_table(rows=1, cols=3)
    for index, cell in enumerate(table.rows[0].cells):
        cell.text = f"内容{index}"
    before = TableStructureSnapshot.from_document(document)

    report = format_document_tables(document, _template(tail_enabled=True))

    assert TableStructureSnapshot.from_document(document) == before
    assert report.formatted_tables == 1
    for cell in table.rows[0].cells:
        paragraph = cell.paragraphs[0]
        run = paragraph.runs[0]
        assert paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER
        assert run.font.size == Pt(11)
        assert run._r.rPr.rFonts.get(qn("w:eastAsia")) == "黑体"
        assert cell._tc.tcPr.vAlign.val == WD_CELL_VERTICAL_ALIGNMENT.CENTER


def test_skip_all_table_formatting_leaves_tables_unchanged() -> None:
    document = Document()
    table = document.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    cell.text = ""
    cell.add_paragraph("")
    cell.add_paragraph("内容")
    before = TableStructureSnapshot.from_document(document)
    template = _template(tail_enabled=True)
    template.table.skip_all_table_formatting = RuleValue(value=True)

    report = format_document_tables(document, template)

    assert TableStructureSnapshot.from_document(document) == before
    assert report.formatted_tables == 0
    assert report.formatted_cells == 0
    assert report.cleaned_paragraphs == 0
    assert report.skipped_tables == [
        "table 0 skipped because all table formatting is disabled"
    ]
    assert cell.paragraphs[0].alignment is None
    assert cell.paragraphs[-1].runs[0].font.size is None


def test_cleans_leading_trailing_and_repeated_blank_paragraphs_but_keeps_content() -> None:
    document = Document()
    table = document.add_table(rows=1, cols=3)
    cell = table.cell(0, 0)
    cell.text = ""
    cell.add_paragraph("")
    cell.add_paragraph("第一段")
    cell.add_paragraph("第二段")
    cell.add_paragraph("")
    cell.add_paragraph("")
    cell.add_paragraph("第三段")
    cell.add_paragraph("")
    before_text = "".join(cell.text.split())

    report = format_document_tables(document, _template())

    assert report.cleaned_paragraphs >= 3
    assert "".join(cell.text.split()) == before_text
    assert [paragraph.text for paragraph in cell.paragraphs] == ["第一段", "第二段", "", "第三段"]


def test_preserves_merged_cells_table_dimensions_and_merge_signature() -> None:
    document = Document()
    table = document.add_table(rows=2, cols=3)
    merged = table.cell(0, 0).merge(table.cell(0, 1))
    merged.text = "合并"
    table.cell(0, 2).text = "普通"
    before = TableStructureSnapshot.from_document(document)

    format_document_tables(document, _template())

    assert TableStructureSnapshot.from_document(document) == before
    assert table.cell(0, 0).text == "合并"


def test_processes_nested_tables_when_enabled() -> None:
    document = Document()
    table = document.add_table(rows=1, cols=3)
    nested = table.cell(0, 0).add_table(rows=1, cols=1)
    nested.cell(0, 0).text = "内表"

    report = format_document_tables(document, _template())

    nested_run = nested.cell(0, 0).paragraphs[0].runs[0]
    assert nested_run.font.size == Pt(11)
    assert report.formatted_tables == 2


def test_keep_mode_prevents_nested_table_processing_even_when_value_true() -> None:
    document = Document()
    table = document.add_table(rows=1, cols=3)
    nested = table.cell(0, 0).add_table(rows=1, cols=1)
    nested.cell(0, 0).text = "nested"
    template = _template()
    template.table.process_nested_tables = RuleValue(mode=RuleMode.KEEP, value=True)

    report = format_document_tables(document, template)

    nested_run = nested.cell(0, 0).paragraphs[0].runs[0]
    assert nested_run.font.size is None
    assert report.formatted_tables == 1


def test_skips_user_specified_table_and_records_report() -> None:
    document = Document()
    first = document.add_table(rows=1, cols=3)
    second = document.add_table(rows=1, cols=3)
    first.cell(0, 0).text = "跳过"
    second.cell(0, 0).text = "处理"

    report = format_document_tables(document, _template(), skip_table_indexes={0})

    assert report.skipped_tables == ["table 0 skipped by user rule"]
    assert first.cell(0, 0).paragraphs[0].runs[0].font.size is None
    assert second.cell(0, 0).paragraphs[0].runs[0].font.size == Pt(11)


@pytest.mark.parametrize("cols", [1, 2])
def test_skips_tail_rows_with_one_or_two_effective_cells(cols: int) -> None:
    document = Document()
    table = document.add_table(rows=5, cols=cols)
    for row_index, row in enumerate(table.rows):
        row.cells[0].text = f"内容{row_index}" if row_index < 4 else "保留签字区"

    report = format_document_tables(document, _template(tail_enabled=True))

    assert report.skipped_rows
    assert table.rows[-1].cells[0].paragraphs[0].runs[0].font.size is None


def test_keep_mode_prevents_tail_row_skipping_even_when_enabled() -> None:
    document = Document()
    table = document.add_table(rows=2, cols=1)
    table.cell(0, 0).text = "body"
    table.cell(1, 0).text = "signature"
    template = _template(tail_enabled=True)
    template.table_tail.enabled = RuleValue(mode=RuleMode.KEEP, value=True)

    report = format_document_tables(document, template)

    assert report.skipped_rows == []
    assert table.rows[-1].cells[0].paragraphs[0].runs[0].font.size == Pt(11)


def test_keep_mode_prevents_blank_paragraph_cleanup_even_when_value_true() -> None:
    document = Document()
    table = document.add_table(rows=1, cols=3)
    cell = table.cell(0, 0)
    cell.text = ""
    cell.add_paragraph("body")
    cell.add_paragraph("")
    template = _template()
    template.table.remove_leading_trailing_blank_lines = RuleValue(
        mode=RuleMode.KEEP,
        value=True,
    )
    template.table.remove_repeated_extra_line_breaks = RuleValue(
        mode=RuleMode.KEEP,
        value=True,
    )

    report = format_document_tables(document, template)

    assert report.cleaned_paragraphs == 0
    assert [paragraph.text for paragraph in cell.paragraphs] == ["", "body", ""]


def test_does_not_skip_three_cell_tail_without_keyword() -> None:
    document = Document()
    table = document.add_table(rows=5, cols=3)
    for row_index, row in enumerate(table.rows):
        for cell_index, cell in enumerate(row.cells):
            cell.text = f"{row_index}-{cell_index}"

    report = format_document_tables(document, _template(tail_enabled=True))

    assert report.skipped_rows == []
    assert table.rows[-1].cells[0].paragraphs[0].runs[0].font.size == Pt(11)


def test_skips_tail_row_with_signature_keyword_even_when_three_cells() -> None:
    document = Document()
    table = document.add_table(rows=5, cols=3)
    for row in table.rows:
        for cell in row.cells:
            cell.text = "内容"
    table.rows[-1].cells[1].text = "总监理工程师签字"

    report = format_document_tables(document, _template(tail_enabled=True))

    assert any("keyword" in row for row in report.skipped_rows)
    assert table.rows[-1].cells[1].paragraphs[0].runs[0].font.size is None


def test_preserves_cell_image_and_hyperlink(tmp_path: Path) -> None:
    document = Document()
    table = document.add_table(rows=1, cols=3)
    image_cell = table.cell(0, 0)
    image_cell.paragraphs[0].add_run().add_picture(str(_create_image(tmp_path / "pixel.png")))
    link_cell = table.cell(0, 1)
    link_cell.text = "前"
    rel_id = _add_hyperlink(link_cell.paragraphs[0], "https://example.com/table", "链接")
    table.cell(0, 2).text = "普通"
    before = TableStructureSnapshot.from_document(document)
    before_target = link_cell.paragraphs[0].part.rels[rel_id].target_ref

    report = format_document_tables(document, _template())

    assert TableStructureSnapshot.from_document(document) == before
    assert link_cell.paragraphs[0].part.rels[rel_id].target_ref == before_target
    assert report.skipped_runs


def test_multiple_tables_and_wps_like_missing_tblgrid_are_preserved() -> None:
    document = Document()
    first = document.add_table(rows=1, cols=3)
    second = document.add_table(rows=1, cols=3)
    first.cell(0, 0).text = "A"
    second.cell(0, 0).text = "B"
    tbl_grid = second._tbl.tblGrid
    if tbl_grid is not None:
        second._tbl.remove(tbl_grid)
    before = TableStructureSnapshot.from_document(document)

    report = format_document_tables(document, _template())

    assert TableStructureSnapshot.from_document(document) == before
    assert report.formatted_tables == 2


def test_structure_change_is_detected_and_fails(monkeypatch: pytest.MonkeyPatch) -> None:
    document = Document()
    table = document.add_table(rows=1, cols=3)
    table.cell(0, 0).text = "内容"

    def break_structure(*_args: object, **_kwargs: object) -> None:
        table._tbl.remove(table.rows[0]._tr)

    monkeypatch.setattr("document_formatter.table_formatter._format_table", break_structure)

    with pytest.raises(FormattingSafetyError):
        format_document_tables(document, _template())
